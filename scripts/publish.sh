#!/usr/bin/env bash
# Gives a version of the app to everybody: https://github.com/rohitrot738/daftar-app gets the source that belongs to it, and in
# its folder app the APK with what the app has to know about it. Apps that are installed find it there, see Updates.kt.
# usage: scripts/publish.sh <the APK that has passed all tests> <the converter, x2t.zip> <a clone of daftar-app>
# The version is that of package.json. docs/releases/<version>.json has the text for the app: {"hi": …, "en": …}, one line for
# each thing that is new.
set -euo pipefail
apk=$(realpath "$1") converter=$(realpath "$2") to=$(realpath "$3")
cd "$(dirname "$0")/.."
version=$(jq -r .version package.json)
notes=docs/releases/$version.json
[ -f "$notes" ] || { echo "There is no text for $version in docs/releases."; exit 1; }
[ -z "$(git status --porcelain)" ] || { echo "The source must be the one that the APK was made of: there are changes."; exit 1; }
[ ! -e "$to/app/daftar-$version.apk" ] || { echo "$version is out already."; exit 1; }
sum() { sha256sum "$1" | cut -d' ' -f1; }

# The workflows lie elsewhere there, for GitHub would run them.
find "$to" -mindepth 1 -maxdepth 1 ! -name .git ! -name app -exec rm -r {} +
scripts/source.sh "$converter" "$to"
mv "$to/.github/workflows" "$to/scripts/workflows"
rmdir "$to/.github"

mkdir -p "$to/app"
cp "$apk" "$to/app/daftar-$version.apk"
jq -n --arg version "$version" --argjson size "$(stat -c %s "$apk")" --arg sum "$(sum "$apk")" --slurpfile notes "$notes" '
  {version: $version, code: ($version | split(".") | reduce .[] as $part (0; . * 100 + ($part | tonumber))), size: $size, sha256: $sum, oldestAndroid: 26, notes: $notes[0]}
' > "$to/app/update.json"

# All of it comes at once: no app can find a version whose APK is not there.
git -C "$to" add -A --force
git -C "$to" commit -q -m "दफ़्तर $version" ${TRAILERS:+-m "$TRAILERS"}
git -C "$to" push -q origin HEAD:main
