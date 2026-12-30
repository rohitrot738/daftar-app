#!/bin/sh
# Get the converter that .github/workflows/build-converter.yml published.
# usage: converter/fetch.sh <output folder>     (needs gh with access to this repository, or the converter beside this file)
set -eu
here=$(cd "$(dirname "$0")" && pwd)
sums=$here/SHA256SUMS
mkdir -p "$1"
cd "$1"
if grep -v zip "$sums" | sha256sum --check --status 2>/dev/null; then exit 0; fi

if [ -f "$here/x2t.zip" ]; then # beside the source that everybody gets, see scripts/publish.sh
  cp "$here/x2t.zip" .
else
  release=repos/rohitrot738/daftar-app/releases/tags/converter-843bf8c7-3
  asset=$(gh api "$release" --jq '.assets[] | select(.name == "x2t.zip") | .url')
  gh api -H 'Accept: application/octet-stream' "$asset" > x2t.zip
fi
grep zip "$sums" | sha256sum --check --quiet
unzip -q -o x2t.zip x2t.js x2t.wasm
rm x2t.zip
grep -v zip "$sums" | sha256sum --check --quiet
