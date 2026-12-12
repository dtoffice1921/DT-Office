#!/bin/bash
# Compare two macOS app bundles: installed size, time to first window, memory.
#
#   measure.sh <A.app> <B.app> [document] [runs]
#
# Quit both apps first (Electron keeps a single instance, and a running copy
# would answer instead of the one being measured). Memory is the resident size
# of the app's own process tree plus, for a WKWebView app (Tauri), the WebKit
# helper processes that appear during its launch: they are XPC services, not
# children of the app. Close Safari/Mail first so their WebKit helpers do not
# count.
set -euo pipefail

here="$(cd "$(dirname "$0")" && pwd)"
app_a="$1"
app_b="$2"
doc="${3:-$here/../../tests/fixtures/sample.md}"
runs="${4:-3}"
settle="${SETTLE_SECONDS:-10}"

work="$(mktemp -d)"
trap 'rm -rf "$work"' EXIT
swiftc -O -o "$work/first-window" "$here/first-window.swift"

exe_of() {
  local app="$1" name
  name="$(/usr/libexec/PlistBuddy -c 'Print :CFBundleExecutable' "$app/Contents/Info.plist")"
  echo "$app/Contents/MacOS/$name"
}

descendants() {
  local pid="$1" child
  echo "$pid"
  for child in $(pgrep -P "$pid" || true); do descendants "$child"; done
}

webkit_pids() {
  ps -axo pid=,comm= | awk '/com\.apple\.WebKit\./ {print $1}' | sort -n
}

rss_kb() {
  local total=0 pid kb
  for pid in "$@"; do
    kb="$(ps -o rss= -p "$pid" 2>/dev/null | tr -d ' ')"
    [ -n "$kb" ] && total=$((total + kb))
  done
  echo "$total"
}

median() { sort -n | awk '{a[NR]=$1} END {if (NR==0) print "n/a"; else print a[int((NR+1)/2)]}'; }

measure_app() {
  local app="$1" exe label size_mb times=() mems=() run line pid ms before after
  exe="$(exe_of "$app")"
  label="$(basename "$app" .app)"
  if pgrep -f "$exe" >/dev/null; then
    echo "error: $label is already running; quit it first" >&2
    exit 1
  fi
  size_mb="$(du -sk "$app" | awk '{printf "%.0f", $1/1024}')"
  for run in $(seq 1 "$runs"); do
    before="$(webkit_pids)"
    line="$("$work/first-window" "$exe" "$doc")"
    pid="${line%% *}"
    ms="${line##* }"
    sleep "$settle"
    after="$(webkit_pids)"
    local new_webkit
    new_webkit="$(comm -13 <(echo "$before") <(echo "$after") | tr '\n' ' ')"
    # shellcheck disable=SC2046
    mems+=("$(rss_kb $(descendants "$pid") $new_webkit)")
    times+=("$ms")
    kill "$pid" 2>/dev/null || true
    sleep 2
    pkill -9 -f "$exe" 2>/dev/null || true
    sleep 1
  done
  local t m
  t="$(printf '%s\n' "${times[@]}" | grep -v timeout | median)"
  m="$(printf '%s\n' "${mems[@]}" | median)"
  printf '| %s | %s MB | %s ms | %s MB |\n' "$label" "$size_mb" "$t" "$((m / 1024))"
}

echo "| App | Installed size | First window (median of $runs) | Memory after ${settle}s (median) |"
echo "| --- | --- | --- | --- |"
measure_app "$app_a"
measure_app "$app_b"
