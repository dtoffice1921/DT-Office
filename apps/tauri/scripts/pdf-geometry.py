"""Print page size, text margins and body font size of PDFs, to compare exports.

    python3 pdf-geometry.py LABEL=file.pdf [LABEL=file.pdf ...]

Needs PyMuPDF (`pip install pymupdf`). Margins are measured from the page edge
to the outermost text on page 1, in millimetres; the body size is the most
common font size on that page weighted by character count, in points
(engines split text into spans differently, so counting spans is unreliable).
"""

import collections
import sys

import pymupdf

MM_PER_PT = 25.4 / 72


def geometry(path):
    doc = pymupdf.open(path)
    page = doc[0]
    spans = [
        span
        for block in page.get_text("dict")["blocks"]
        for line in block.get("lines", [])
        for span in line["spans"]
        if span["text"].strip()
    ]
    if not spans:
        return None
    x0 = min(s["bbox"][0] for s in spans)
    y0 = min(s["bbox"][1] for s in spans)
    x1 = max(s["bbox"][2] for s in spans)
    sizes = collections.Counter()
    for s in spans:
        sizes[round(s["size"], 1)] += len(s["text"].strip())
    return {
        "pages": doc.page_count,
        "page": (page.rect.width * MM_PER_PT, page.rect.height * MM_PER_PT),
        "left": x0 * MM_PER_PT,
        "top": y0 * MM_PER_PT,
        "right": (page.rect.width - x1) * MM_PER_PT,
        "body": sizes.most_common(1)[0][0],
    }


def main(args):
    print("| PDF | Pages | Page (mm) | Left (mm) | Top (mm) | Right (mm) | Body text (pt) |")
    print("| --- | --- | --- | --- | --- | --- | --- |")
    for arg in args:
        label, _, path = arg.partition("=")
        try:
            g = geometry(path)
        except Exception as error:  # noqa: BLE001 - report and keep going
            print(f"| {label} | error: {error} | | | | | |")
            continue
        if g is None:
            print(f"| {label} | no text | | | | | |")
            continue
        print(
            f"| {label} | {g['pages']} | {g['page'][0]:.0f} x {g['page'][1]:.0f} "
            f"| {g['left']:.1f} | {g['top']:.1f} | {g['right']:.1f} | {g['body']} |"
        )


if __name__ == "__main__":
    main(sys.argv[1:])
