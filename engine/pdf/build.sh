#!/usr/bin/env bash
# Compiles the part of ONLYOFFICE that reads PDF files, with text.patch → build/pdf-reader/drawingfile.js and .wasm
# usage: engine/pdf/build.sh          does nothing when they are there already. Needs git, python, java, npm, perl, make and an hour of one processor
set -euo pipefail
cd "$(dirname "$0")/../.."
# https://github.com/ONLYOFFICE/core and build_tools (AGPL-3.0), v9.3.0.140 like the engine (engine/version.env)
CORE=269dd9b8bc9e869fc250f26cefbb908344a533c5
TOOLS=849d78fea08ff3bf1329e7a7f31def02f30d0918
ICU=2d029329c82c7792b985024b2bdab5fc7278fbc8 # https://github.com/unicode-org/icu release-74-2, as in build_tools
OPENSSL=36eadf1f84daa965041cce410b4ff32cbda4ef08 # https://github.com/openssl/openssl OpenSSL_1_1_1f, as in build_tools: how some passwords are checked
CLOSURE=20240317.0.0

ours=$PWD/engine/pdf out=$PWD/build/pdf-reader
stamp=$(cat "$ours/text.patch" "$ours/compile.py" "$ours/build.sh" | sha256sum)
if [ "$(cat "$out/stamp" 2> /dev/null)" = "$stamp" ]; then exit 0; fi
rm -rf "$out"
mkdir -p "$out/src"

cd "$out/src"
fetch() { git init -q "$1"; git -C "$1" fetch -q --depth 1 "$2" "$3"; git -C "$1" -c advice.detachedHead=false checkout -q FETCH_HEAD; }
fetch core https://github.com/ONLYOFFICE/core "$CORE"
fetch build_tools https://github.com/ONLYOFFICE/build_tools "$TOOLS"
fetch icu https://github.com/unicode-org/icu "$ICU"
mkdir -p core/Common/3dParty/icu
mv icu/icu4c core/Common/3dParty/icu/icu
fetch core/Common/3dParty/openssl/openssl https://github.com/openssl/openssl "$OPENSSL"
(cd core/Common/3dParty/openssl/openssl && ./config enable-md2 no-shared no-asm && make build_generated) > "$out/log" 2>&1 || { tail -n 20 "$out/log"; exit 1; }
npm install --silent --no-audit --no-fund --prefix sdkjs/build "google-closure-compiler-java@$CLOSURE"
git -C core apply "$ours/text.patch"

cd core/DesktopEditor/graphics/pro/js
jq '.asm = false' drawingfile.json > only.json # not the second one, for browsers without WebAssembly
mv only.json drawingfile.json
sed -i '/drawingfile_ie\.js/d' after.py
cd "$out/src/core/Common/js"
python "$ours/compile.py" ./../../DesktopEditor/graphics/pro/js/drawingfile.json > "$out/log" 2>&1 \
  || { grep -n -m 20 -A3 'error:\|Error' "$out/log" || true; tail -n 40 "$out/log"; exit 1; }
cd "$out/src/core/DesktopEditor/graphics/pro/js/deploy"
[ "$(stat -c %s drawingfile.wasm)" -gt 5000000 ]
mv drawingfile.js drawingfile.wasm "$out/"
rm -rf "$out/src"
echo "$stamp" > "$out/stamp"
