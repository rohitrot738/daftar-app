#!/usr/bin/env bash
# Has GitHub check the last commit in https://github.com/rohitrot738/daftar-app, on its branch "checks": there it costs nothing.
# Only the source goes there that everybody may have. What comes out of a check is published nowhere.
# usage: scripts/check.sh <the converter, x2t.zip> <a clone of daftar-app> [<input>=<value> …]   the inputs of build-apk.yml, like only="slide-show"
set -euo pipefail
converter=$(realpath "$1") clone=$(realpath "$2")
shift 2
cd "$(dirname "$0")/.."
version=$(git rev-parse --abbrev-ref HEAD) commit=$(git rev-parse --short HEAD)
from=$(mktemp -d)
trap 'rm -rf "$from"' EXIT
scripts/source.sh "$converter" "$from"

cd "$from/.github/workflows"
find . -type f ! -name build-apk.yml -delete
sed -i '/^  # The first green run of a version gives it to people/,$d' build-apk.yml
{
  printf 'name: Check\nrun-name: "%s %s %s"\non:\n  push:\n    branches: [checks]\npermissions:\n  contents: read\njobs:\n' "$version" "$commit" "$*"
  printf '  check:\n    uses: ./.github/workflows/build-apk.yml\n    with:\n      version: "%s"\n' "$version"
  for input in "$@"; do
    case ${input#*=} in true | false) printf '      %s: %s\n' "${input%%=*}" "${input#*=}" ;; *) printf '      %s: "%s"\n' "${input%%=*}" "${input#*=}" ;; esac
  done
} > check.yml

# The commit is made beside the files of the clone, which stay as they are.
export GIT_DIR=$clone/.git GIT_WORK_TREE=$from GIT_INDEX_FILE=$from/../$(basename "$from").index
trap 'rm -rf "$from" "$GIT_INDEX_FILE"' EXIT
cd "$from"
git add -A --force
git fetch -q origin main
if git fetch -q origin checks 2> /dev/null; then before=$(git rev-parse FETCH_HEAD); else before=$(git rev-parse origin/main); fi
made=$(printf 'Check %s %s %s\n\n%s\n' "$version" "$commit" "$*" "${TRAILERS:-}" | git commit-tree "$(git write-tree)" -p "$before")
git push -q origin "$made:refs/heads/checks"
echo "$made"
