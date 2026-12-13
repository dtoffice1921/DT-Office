"""Compare two PDF exports of the same document word by word.

    python3 pdf-compare.py [--json out.json] NAME=reference.pdf,candidate.pdf ...

For each pair: page count and size, how many words line up, whether every page
starts with the same word, and how far matched words moved (median and 95th
percentile, in millimetres), plus the body font size of each PDF. Words are
paired by aligning the two word sequences (difflib), so a reflowed line moves
its words instead of breaking the comparison. Needs PyMuPDF.
"""

import collections
import difflib
import json
import statistics
import sys

import pymupdf

MM_PER_PT = 25.4 / 72


def words(path):
    doc = pymupdf.open(path)
    out = []
    starts = []
    sizes = []
    per_page = []
    for index, page in enumerate(doc):
        page_words = page.get_text("words")
        per_page.append(len(page_words))
        page_words.sort(key=lambda w: (w[5], w[6], w[7]))  # block, line, word order
        starts.append(len(out))
        for x0, y0, x1, y1, text, *_ in page_words:
            out.append((text, index, x0, y0))
        sizes.append((page.rect.width, page.rect.height))
    body = collections.Counter()
    for page in doc:
        for block in page.get_text("dict")["blocks"]:
            for line in block.get("lines", []):
                for span in line["spans"]:
                    text = span["text"].strip()
                    if text:
                        body[round(span["size"], 1)] += len(text)
    return {
        "words": out,
        "per_page": per_page,
        "starts": starts,
        "sizes": sizes,
        "body": body.most_common(1)[0][0] if body else None,
    }


def percentile(values, q):
    if not values:
        return None
    ordered = sorted(values)
    return ordered[min(len(ordered) - 1, int(round(q * (len(ordered) - 1))))]


def compare(reference, candidate):
    ref = words(reference)
    cand = words(candidate)
    ref_text = [w[0] for w in ref["words"]]
    cand_text = [w[0] for w in cand["words"]]
    matcher = difflib.SequenceMatcher(None, ref_text, cand_text, autojunk=False)
    pairs = []
    for block in matcher.get_matching_blocks():
        for k in range(block.size):
            pairs.append((block.a + k, block.b + k))
    dx = []
    dy = []
    # signed vertical shift of the first matched word of each page: a constant
    # value is a different top margin, a growing one a different line height
    page_top_dy = {}
    same_page = 0
    mapping = {}
    for a, b in pairs:
        mapping[a] = b
        ra = ref["words"][a]
        cb = cand["words"][b]
        if ra[1] == cb[1]:
            same_page += 1
            dx.append(abs(ra[2] - cb[2]) * MM_PER_PT)
            dy.append(abs(ra[3] - cb[3]) * MM_PER_PT)
            page_top_dy.setdefault(ra[1], (cb[3] - ra[3]) * MM_PER_PT)
    # a page break matches when the first word of a reference page is matched to
    # the first word of the candidate page with the same number
    breaks_total = len(ref["starts"])
    breaks_same = 0
    for page, start in enumerate(ref["starts"]):
        if start >= len(ref_text):
            continue
        b = mapping.get(start)
        if b is not None and page < len(cand["starts"]) and cand["starts"][page] == b:
            breaks_same += 1
    sizes_same = len(ref["sizes"]) == len(cand["sizes"]) and all(
        abs(a[0] - b[0]) < 1 and abs(a[1] - b[1]) < 1 for a, b in zip(ref["sizes"], cand["sizes"])
    )
    return {
        "pages": [len(ref["sizes"]), len(cand["sizes"])],
        "page_mm": [
            [round(v * MM_PER_PT) for v in ref["sizes"][0]] if ref["sizes"] else None,
            [round(v * MM_PER_PT) for v in cand["sizes"][0]] if cand["sizes"] else None,
        ],
        "page_sizes_same": sizes_same,
        "words": [len(ref_text), len(cand_text)],
        "matched": len(pairs),
        "matched_same_page": same_page,
        "breaks_same": breaks_same,
        "breaks_total": breaks_total,
        "dx_median": statistics.median(dx) if dx else None,
        "dy_median": statistics.median(dy) if dy else None,
        "dx_p95": percentile(dx, 0.95),
        "dy_p95": percentile(dy, 0.95),
        "body_pt": [ref["body"], cand["body"]],
        "words_per_page": [ref["per_page"], cand["per_page"]],
        "page_top_dy": [round(page_top_dy[k], 2) for k in sorted(page_top_dy)],
    }


def fmt(value, digits=1):
    return "-" if value is None else f"{value:.{digits}f}"


def main(argv):
    json_out = None
    if len(argv) >= 2 and argv[0] == "--json":
        json_out = argv[1]
        argv = argv[2:]
    print(
        "| Document | Pages (ref / new) | Page mm | Words matched | Same page | "
        "Page starts same | Shift x median / p95 (mm) | Shift y median / p95 (mm) | Body pt (ref / new) |"
    )
    print("| --- | --- | --- | --- | --- | --- | --- | --- | --- |")
    results = {}
    for arg in argv:
        name, _, paths = arg.partition("=")
        reference, _, candidate = paths.partition(",")
        try:
            r = compare(reference, candidate)
        except Exception as error:  # noqa: BLE001 - report and keep going
            print(f"| {name} | error: {error} | | | | | | | |")
            results[name] = {"error": str(error)}
            continue
        results[name] = r
        total = max(r["words"][0], 1)
        page_mm = "same" if r["page_sizes_same"] else f"{r['page_mm'][0]} vs {r['page_mm'][1]}"
        print(
            f"| {name} | {r['pages'][0]} / {r['pages'][1]} "
            f"| {page_mm} "
            f"| {r['matched']}/{r['words'][0]} ({100 * r['matched'] / total:.0f}%) "
            f"| {100 * r['matched_same_page'] / total:.0f}% "
            f"| {r['breaks_same']}/{r['breaks_total']} "
            f"| {fmt(r['dx_median'])} / {fmt(r['dx_p95'])} "
            f"| {fmt(r['dy_median'])} / {fmt(r['dy_p95'])} "
            f"| {r['body_pt'][0]} / {r['body_pt'][1]} |"
        )
    print()
    print("Words per page (reference / new) and the vertical shift (mm) of the first matched word of each page:")
    print()
    for name, r in results.items():
        if "error" in r:
            continue
        print(f"- {name}: {r['words_per_page'][0]} / {r['words_per_page'][1]}; shift {r['page_top_dy']}")
    if json_out:
        with open(json_out, "w", encoding="utf-8") as handle:
            json.dump(results, handle, indent=2)


if __name__ == "__main__":
    main(sys.argv[1:])
