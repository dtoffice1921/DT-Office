#!/bin/bash
# Export the same Word documents to PDF with the Lite build (WebKit) and with
# Electron built from this checkout (Chromium), then compare the PDFs word by
# word (layout/pdf-compare.py).
#
#   docx-pdf-compare.sh <DT Office Lite.app> <out-dir> <python with pymupdf>
#
# Needs `npm run build -w @genoffice/docs -w @genoffice/shell` for the Electron
# side. Writes <out-dir>/{lite,electron}/<name>.pdf, page-1 renders and
# <out-dir>/pdf-compare.md. With REUSE_ELECTRON=<dir> the Electron PDFs come
# from an earlier run's <dir>/electron instead (Lite-only variants such as
# DTO_LAYOUT_SCALE).
set -uo pipefail

app="$1"
out="$2"
python="$3"
here="$(cd "$(dirname "$0")" && pwd)"
root="$(cd "$here/../../../.." && pwd)"
corpus="$root/apps/docs/tests/pagination-corpus/docx"
name="$(/usr/libexec/PlistBuddy -c 'Print :CFBundleExecutable' "$app/Contents/Info.plist")"
lite="$app/Contents/MacOS/$name"
electron="$(cd "$root/apps/shell" && node -p "require('electron')")"
mkdir -p "$out/lite" "$out/electron"

docs=(
  "$root/apps/tauri/tests/fixtures/sample-vatli.docx"
  "$corpus/01-simple-english.docx"
  "$corpus/03-mixed-lang.docx"
  "$corpus/05-long-table.docx"
  "$corpus/06-with-footnotes.docx"
  "$corpus/07-page-breaks.docx"
  "$corpus/08-multi-section-paper.docx"
  "$corpus/13-english-report.docx"
  "$corpus/15-mixed-content.docx"
  "$corpus/22-two-columns.docx"
  "$corpus/24-header-footer-strips.docx"
  "$corpus/kitchen-sink.docx"
)

pairs=()
for doc in "${docs[@]}"; do
  stem="$(basename "$doc" .docx)"
  echo "== $stem"
  tmp="$(mktemp -d)"
  DTO_SMOKE_EXPORT=1 DTO_EXPORT_DIR="$tmp" perl -e 'alarm shift; exec @ARGV' 120 "$lite" "$doc" \
    >"$out/lite/$stem.log" 2>&1 || echo "Lite export of $stem did not finish"
  found="$(find "$tmp" -name '*.pdf' | head -1)"
  [ -n "$found" ] && mv "$found" "$out/lite/$stem.pdf"
  rm -rf "$tmp"

  if [ -n "${REUSE_ELECTRON:-}" ]; then
    cp "$REUSE_ELECTRON/electron/$stem.pdf" "$out/electron/" 2>/dev/null || true
  else
    data="$(mktemp -d)"
    echo '{"onboardingSeen":true}' >"$data/app-settings.json"
    GENOFFICE_USER_DATA="$data" GENOFFICE_SKIP_EXTERNAL_CACHE=1 GENOFFICE_NO_SPARE_VIEW=1 GENOFFICE_LANG=en \
      perl -e 'alarm shift; exec @ARGV' 120 "$electron" "$root/apps/shell" \
      --headless-export "$doc" --to pdf --out "$out/electron/$stem.pdf" \
      >"$out/electron/$stem.log" 2>&1 || echo "Electron export of $stem did not finish"
    rm -rf "$data"
  fi

  for side in lite electron; do
    [ -f "$out/$side/$stem.pdf" ] &&
      sips -s format png "$out/$side/$stem.pdf" --out "$out/$side/$stem-page-1.png" >/dev/null 2>&1
  done
  # a missing PDF shows as an error row in the table
  pairs+=("$stem=$out/electron/$stem.pdf,$out/lite/$stem.pdf")
done

"$python" "$root/apps/tauri/scripts/layout/pdf-compare.py" --json "$out/pdf-compare.json" "${pairs[@]}" |
  tee "$out/pdf-compare.md"
