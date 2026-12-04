#!/bin/sh
# Build dist/OfficeDiff-v<version>/ and its .zip from HEAD (override with RELEASES_DIR).
# Vendors the pure-Python runtime deps so target PCs need only Python 3.11+.
set -eu
cd "$(dirname "$0")/.."
V=$(sed -n 's/^version = "\(.*\)"/\1/p' pyproject.toml)
OUT=${RELEASES_DIR:-$PWD/dist}
R="$OUT/OfficeDiff-v$V"
[ -e "$R" ] && { echo "exists: $R" >&2; exit 1; }
TMP=$(mktemp -d)
trap 'rm -rf "$TMP"' EXIT
.venv/bin/pip download -q openpyxl==3.1.5 et_xmlfile==2.0.0 --no-deps -d "$TMP"
mkdir -p "$R/vendor"
git archive HEAD officediff LICENSE README.md docs | tar -x -C "$R"
for w in "$TMP"/*.whl; do python3 -m zipfile -e "$w" "$R/vendor"; done
cp packaging/run.py packaging/OfficeDiff.pyw packaging/OfficeDiff.bat packaging/unblock.py packaging/officediff.sh packaging/使用说明.md "$R/"
cat > "$R/release.json" <<JSON
{
  "name": "OfficeDiff",
  "version": "$V",
  "commit": "$(git rev-parse --short HEAD)",
  "built": "$(date -Iseconds)",
  "python": ">=3.11",
  "platforms": ["windows", "linux", "macos"],
  "vendored": {"openpyxl": "3.1.5", "et_xmlfile": "2.0.0"},
  "entry": ["OfficeDiff.pyw", "OfficeDiff.bat", "officediff.sh", "run.py"],
  "tools": ["unblock.py"],
  "repository": "AceNanako0721/OfficeDiff"
}
JSON
(cd "$R" && find . -type f ! -name SHA256SUMS -print0 | sort -z | xargs -0 sha256sum > SHA256SUMS)
(cd "$OUT" && python3 -m zipfile -c "OfficeDiff-v$V.zip" "OfficeDiff-v$V/")
echo "built $R(.zip)"
