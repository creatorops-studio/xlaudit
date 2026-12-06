#!/bin/sh
# Demo: audit the sample workbooks end to end. Run from the repo root:
#   ./demo/demo.sh
# Requires a release build: cargo build --release (the GIF must show the
# release binary's size and timings, matching the README benchmark table).
BIN="${BIN:-./target/release/xlaudit}"
if [ ! -x "$BIN" ]; then
  echo "building first..."
  cargo build --release --quiet
fi
cd "$(dirname "$0")/.."
echo "\$ xlaudit audit examples/clean-model.xlsx"
"$BIN" audit examples/clean-model.xlsx
echo
echo "\$ xlaudit audit examples/dirty-model.xlsx"
"$BIN" audit examples/dirty-model.xlsx || true
echo
echo "\$ xlaudit diff examples/clean-model.xlsx examples/dirty-model.xlsx"
"$BIN" diff examples/clean-model.xlsx examples/dirty-model.xlsx || true
echo
echo "\$ xlaudit bench examples/large-model.xlsx"
"$BIN" bench examples/large-model.xlsx
