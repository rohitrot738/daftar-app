#!/usr/bin/env bash
# Puts the source that everybody may have into a folder: all that is needed to build the app, but not the key, for whoever has it
# can make what phones take for an update.
# usage: scripts/source.sh <the converter, x2t.zip> <folder>
set -euo pipefail
converter=$(realpath "$1") to=$(realpath "$2")
cd "$(dirname "$0")/.."
[ "$(sha256sum "$converter" | cut -d' ' -f1)" = "$(grep zip converter/SHA256SUMS | cut -d' ' -f1)" ] || { echo "This is not the converter of this version."; exit 1; }
git archive HEAD | tar -x -C "$to" --exclude=android/trial.keystore --exclude=docs/superpowers
grep -rlIZ 'rohitrot738/daftar-app' "$to" --exclude-dir=.git | xargs -0 -r sed -i 's,rohitrot738/daftar-app,rohitrot738/daftar-app,g'
[ ! -e "$to/android/trial.keystore" ]
cp "$converter" "$to/converter/x2t.zip"
