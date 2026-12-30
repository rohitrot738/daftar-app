#!/bin/sh
# Compile the three ONLYOFFICE editors together with our add-on → build/engine/sdkjs
# usage: engine/build.sh          does nothing when neither the version nor the add-on has changed
# SDKJS_SOURCE: another place to fetch from than github.com, for example a local clone
set -eu
cd "$(dirname "$0")/.."
. engine/version.env
export PRODUCT_VERSION BUILD_NUMBER

root=$PWD
out=$root/build/engine
source=$out/source
stamp=$(find engine -type f | LC_ALL=C sort | xargs sha256sum | sha256sum)
if [ "$(cat "$out/stamp" 2>/dev/null)" = "$stamp" ]; then exit 0; fi

mkdir -p "$source"
git -C "$source" init --quiet
if [ "$(git -C "$source" rev-parse --quiet --verify HEAD)" != "$ENGINE_COMMIT" ]; then
  git -C "$source" fetch --quiet --depth 1 "${SDKJS_SOURCE:-https://github.com/ONLYOFFICE/sdkjs}" tag "$ENGINE_TAG"
  git -C "$source" -c advice.detachedHead=false checkout --quiet --force "$ENGINE_COMMIT"
fi
if [ ! -d "$source/build/node_modules" ]; then (cd "$source/build" && npm ci --silent --no-audit --no-fund); fi

node engine/names.mjs "$source"

rm -f "$out/stamp"
rm -rf "$source/deploy" "$out/sdkjs"
engine/pdf/build.sh
cp build/pdf-reader/drawingfile.js build/pdf-reader/drawingfile.wasm "$source/pdf/src/engine/"
cd "$source/build"
npx grunt copy-other > "$out/copy.log" || { tail -n 30 "$out/copy.log"; exit 1; }
# Each compilation needs one core for a few minutes and about 3 GB.
jobs=$(($(nproc) / 2 + 1))
printf 'word\ncell\nslide\n' | xargs -P "$jobs" -I '{}' sh -c \
  'npx grunt "compile-{}" --map "--addon=$1/engine/addon" > "$1/build/engine/{}.log" || { tail -n 30 "$1/build/engine/{}.log"; exit 1; }' sh "$root"
rm "$source"/deploy/sdkjs/*/*.map
rm -rf "$out/names"
mkdir "$out/names" # what the compiler has called what, for the tests: tests/support/names.mjs
for type in word cell slide; do cp "maps/$type.props.js.map" "$out/names/$type.txt"; done
mv "$source/deploy/sdkjs" "$out/sdkjs"
cp -r "$source/vendor" "$source/LICENSE.txt" "$out/sdkjs/"
echo "$stamp" > "$out/stamp"
