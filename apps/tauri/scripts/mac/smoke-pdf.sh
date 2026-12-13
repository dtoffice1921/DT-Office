#!/bin/bash
# Unattended PDF export check: open each fixture in the built app, let it
# export itself (DTO_SMOKE_EXPORT), and verify a paginated PDF came out.
#
#   smoke-pdf.sh <DT Office Lite.app> <out-dir>
set -euo pipefail

app="$1"
out="$2"
here="$(cd "$(dirname "$0")" && pwd)"
fixtures="$here/../../tests/fixtures"
name="$(/usr/libexec/PlistBuddy -c 'Print :CFBundleExecutable' "$app/Contents/Info.plist")"
exe="$app/Contents/MacOS/$name"
mkdir -p "$out"
status=0

for doc in sample.md sample.html sample-vatli.docx; do
  dir="$out/${doc//./-}"
  mkdir -p "$dir"
  echo "== $doc"
  # perl alarm: macOS has no coreutils timeout by default
  if ! DTO_SMOKE_EXPORT=1 DTO_EXPORT_DIR="$dir" DTO_REPORT_READY=1 DTO_DEBUG=1 \
    perl -e 'alarm shift; exec @ARGV' 120 "$exe" "$fixtures/$doc" 2>&1 | tee "$dir/run.log"; then
    echo "::error::$doc: the app did not finish the export"
    status=1
    continue
  fi
  pdf="$(find "$dir" -name '*.pdf' | head -1)"
  if [ -z "$pdf" ] || [ "$(head -c 4 "$pdf")" != "%PDF" ]; then
    echo "::error::$doc: no PDF written"
    status=1
    continue
  fi
  pages="$(grep -a -c '/Type */Page[^s]' "$pdf" || true)"
  bytes="$(stat -f %z "$pdf")"
  sips -s format png "$pdf" --out "$dir/page-1.png" >/dev/null 2>&1 || true
  echo "$doc: $bytes bytes, ~$pages page(s) -> $pdf"
  printf '| %s | %s bytes | %s |\n' "$doc" "$bytes" "$pages" >>"$out/summary.md"
done
exit "$status"
