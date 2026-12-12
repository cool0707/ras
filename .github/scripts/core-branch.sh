#!/usr/bin/env bash
# CI: build against spreadsheet-core's branch of the same name as
# this branch, when there is one, without editing Cargo.toml (as xljs does,
# its tools/core-branch.sh).
#
# Cargo.toml patches umya-spreadsheet with spreadsheet-core (the fork of
# umya-spreadsheet), branch main, which xljs uses too, and takes the formula
# engine (gridcraft-*, spreadsheet-core's gridcraft/) and the workbook as the
# engine reads it (spreadsheet-calc, spreadsheet-core's calc/) from the same
# branch by git. A [patch] in .cargo/config.toml wins over the one in Cargo.toml, so this
# checks out the same-named branch and appends patches that point at it, and
# Cargo.lock is updated for them (the builds are --locked). Without such a
# branch, it warns when Cargo.lock is behind main (run
# `cargo update -p umya-spreadsheet -p gridcraft-core` after merging the
# branch).
#
# usage: .github/scripts/core-branch.sh <branch>
set -eu

url=https://github.com/cool0707/spreadsheet-core
main=main
branch=${1:?usage: core-branch.sh <branch>}
crates="gridcraft-core gridcraft-formula gridcraft-functions gridcraft-numfmt gridcraft-model gridcraft-calc gridcraft-xlsx-formulas"

if [ "$branch" != "$main" ] && git ls-remote --exit-code --heads "$url" "$branch" > /dev/null; then
  # Cargo does not patch a git source with another branch of the same
  # repository, so the branch is checked out and both are patched by path.
  # The path is relative (to the folder that holds .cargo), which TOML reads
  # the same on Windows.
  dir=.cargo/spreadsheet-core
  rm -rf "$dir"
  mkdir -p .cargo
  git clone --quiet --depth 1 --branch "$branch" "$url" "$dir"
  {
    echo
    echo "# Added by .github/scripts/core-branch.sh (CI only)."
    echo "[patch.crates-io]"
    echo "umya-spreadsheet = { path = \"$dir\" }"
    echo
    echo "[patch.\"$url\"]"
    for crate in $crates; do
      echo "$crate = { path = \"$dir/gridcraft/${crate#gridcraft-}\" }"
    done
    echo "spreadsheet-calc = { path = \"$dir/calc\" }"
  } >> .cargo/config.toml
  cargo update -p umya-spreadsheet -p gridcraft-core
  echo "::notice title=spreadsheet-core::using spreadsheet-core's branch $branch"
  exit 0
fi

# umya-spreadsheet and the formula engine: one commit, unless one was updated without the other.
locked=$(sed -n "s|^source = \"git+$url?branch=$main#\([0-9a-f]*\)\"|\1|p" Cargo.lock | sort -u | tr '\n' ' ')
locked=${locked% }
head=$(git ls-remote --heads "$url" "$main" | cut -f1)
if [ -z "$locked" ]; then
  echo "::warning title=spreadsheet-core::Cargo.lock does not lock spreadsheet-core's $main branch"
elif [ "$locked" != "$head" ]; then
  echo "::warning title=spreadsheet-core::Cargo.lock locks $main at ${locked:0:8}, but $main is at ${head:0:8}: run cargo update -p umya-spreadsheet -p gridcraft-core"
fi
