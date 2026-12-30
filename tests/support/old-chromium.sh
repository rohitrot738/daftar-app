#!/usr/bin/env bash
# Fetches a Chromium as old as the browser inside of some phones, and says how it is started. usage: old-chromium.sh <103|111> <new folder>
set -euo pipefail
case $1 in # out of packages of npm, whose files stay as they are
  103) expected=88f1af268022584ffd0e4b58a68c8bd63b55f247b7c84481c719f362fb2be43a ;;
  111) expected=8adb0fb20023e47fd7c82e07e91823760b2032d671f5c6cb9ea1e2c65ae87064 ;;
esac
mkdir "$2"
cd "$2"
curl -sSf -o chromium.tgz "https://registry.npmjs.org/@sparticuz/chromium/-/chromium-$1.0.0.tgz"
echo "$expected  chromium.tgz" | sha256sum --check --quiet
tar xzf chromium.tgz package/bin/chromium.br
node -e "fs.writeFileSync('chromium', zlib.brotliDecompressSync(fs.readFileSync('package/bin/chromium.br')), { mode: 0o755 })"
# Without the graphics part, which these builds do not have, a page would get no frames.
printf '#!/bin/sh\nexec "%s/chromium" --disable-gpu "$@"\n' "$PWD" > run
chmod +x run
./run --no-sandbox --version >&2 # as the tests start it
echo "$PWD/run"
