#!/bin/bash
# Builds web/macrorun.wasm, then the program (which holds the page and the wasm).
set -e; cd "$(dirname "$0")"
CARGO_PROFILE_RELEASE_OPT_LEVEL=s cargo rustc -q --release --lib --target wasm32-unknown-unknown --crate-type cdylib -- -C link-arg=-z -C link-arg=stack-size=4194304
cp target/wasm32-unknown-unknown/release/macrorun.wasm web/
cargo build -q --release
ls -la web/macrorun.wasm target/release/macrorun* | grep -E "wasm|exe$|macrorun$" | awk '{print $5, $NF}'
