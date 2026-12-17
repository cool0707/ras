#!/bin/sh
# Runs the formula tests of LibreOffice, ONLYOFFICE and ibisOffice on the workbook engine of
# RAS on web (web/pkg). See README.md.
#
#   sh tools/compat-tests/run.sh          # fetch, convert, run
#   sh tools/compat-tests/run.sh --web    # also open the LibreOffice files in the built page (Chromium)
set -eu
here=$(cd "$(dirname "$0")" && pwd)
root=$(cd "$here/../.." && pwd)
out="$here/out"
src="$out/src"
mkdir -p "$src" "$out/results"

# The versions the results in docs/compatibility-tests.md are of.
LO_COMMIT=a15d10e84f789df259e5ce5cae10dfa00ba09839
OO_TAG=v9.2.0.100 # the last tag of ONLYOFFICE/sdkjs that has tests/ (later ones dropped it)
IBIS_COMMIT=3eb7355f775abf32116d1f6ed84c59fd44a3fda6

fetch() { # <dir> <url> <ref> <path in the repository>
    if [ ! -d "$1" ]; then
        git init -q "$1"
        git -C "$1" remote add origin "$2"
        git -C "$1" sparse-checkout set "$4"
    fi
    git -C "$1" fetch -q --depth 1 --filter=blob:none origin "$3"
    git -C "$1" -c advice.detachedHead=false checkout -q FETCH_HEAD
}
fetch "$src/lo" https://github.com/LibreOffice/core "$LO_COMMIT" sc/qa/unit/data/functions
fetch "$src/oo" https://github.com/ONLYOFFICE/sdkjs "refs/tags/$OO_TAG" tests/cell/spreadsheet-calculation
fetch "$src/ibis" https://github.com/ibisjp/ibis-office "$IBIS_COMMIT" crates/ibis-calc/tests/data

[ -f "$root/web/pkg/ras_wasm_bg.wasm" ] || (cd "$root/web" && npm ci && npm run wasm)

# LibreOffice's .fods made .xlsx by LibreOffice, then the same without the formulas' values.
functions="$src/lo/sc/qa/unit/data/functions"
if [ ! -d "$out/lo-xlsx" ]; then
    (cd "$functions" && find . -name '*.fods' | sed 's|^\./||; s|/[^/]*$||' | sort -u) | while read -r d; do
        mkdir -p "$out/lo-xlsx/$d"
        soffice --headless --norestore --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$out/lo-xlsx/$d" "$functions/$d"/*.fods >/dev/null 2>&1
    done
fi
rm -rf "$out/lo-stripped"
(cd "$out/lo-xlsx" && find . -name '*.xlsx') | while read -r f; do
    mkdir -p "$out/lo-stripped/$(dirname "$f")"
    python3 -I "$here/strip_values.py" "$out/lo-xlsx/$f" "$out/lo-stripped/$f"
done

echo "== LibreOffice"
node "$here/lo-run.mjs" "$out/lo-xlsx" "$out/lo-stripped" "$out/results/lo.json"
node "$here/lo-analyze.mjs" "$out/results/lo.json"
echo "== ONLYOFFICE"
node "$here/oo-run.mjs" "$src/oo/tests/cell/spreadsheet-calculation/FormulaTests.js" "$out/results/oo.json"
node "$here/oo-analyze.mjs" "$out/results/oo.json"
echo "== ibisOffice"
node "$here/ibis-run.mjs" "$src/ibis/crates/ibis-calc/tests/data" "$out/results/ibis.json"

if [ "${1:-}" = "--web" ]; then
    echo "== RAS on web (the page)"
    (cd "$root/web" && npm run build >/dev/null)
    (cd "$root/web/dist" && exec python3 -m http.server 8765 >/dev/null 2>&1) &
    server=$!
    sleep 1
    NODE_PATH=$(npm root -g) node "$here/web-b3.cjs" "$out/lo-stripped" "$out/results/web-b3.json" || true
    kill "$server"
    node -e '
const web = require(process.argv[1]), lo = require(process.argv[2]);
let same = 0, differ = [];
for (const r of lo) { const shown = web[r.file]?.b3; if ((shown === "TRUE") === !!r.ok) same++; else differ.push(r.file + " page: " + shown + " engine: " + r.ok); }
console.log(`Sheet1!B3 as the page shows it, the same as the engine gives: ${same}/${lo.length}`); for (const d of differ) console.log("  " + d);
' "$out/results/web-b3.json" "$out/results/lo.json"
fi
