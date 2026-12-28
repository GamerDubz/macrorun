# For agents

- `macrorun check INPUT` returns JSON with `macros` and `diagnostics`. A clean scan covers parser diagnostics. Test actual execution for runtime compatibility.
- `macrorun INPUT MACRO --json -o OUTPUT.xlsx` returns `value`, `log` and `notes`, and writes a separate workbook. Use a fresh output path.
- `macrorun INPUT MACRO --dry-run --json` saves nothing and returns `changes`: every cell, formula, format, name, sheet and file that the macro would change. Look at it before you save.
- `src/product.rs` owns the workflow shared by the CLI, MCP server and WASM. `src/run.rs` interprets VBA, `src/excel.rs` handles the workbook object model, and `src/calc.rs` evaluates worksheet formulas. `src/change.rs` lists the changes. `src/files.rs` holds the macro's files until `commit`; file access from VBA goes through it only.
- Regenerate `src/names.rs` with `python tools/names.py` after introducing a new formula, VBA function, or Excel object member.
- After a change run `bash build.sh`, `cargo test` and `cargo clippy --all-targets -- -D warnings`. Use `python tools/compare_excel.py` after changing XML export or formula behavior when Excel is available.
- Use `python tools/compare_excel.py --run-packed-vba` after changing how a VBA project is packed or retained. This verifies actual Excel execution on generated fixtures.
- Use `python tools/compare_excel_authored.py` for Excel-authored workbook parity. Review `tests/excel/LedgerScenarios.bas` and the authored workbook before intentionally refreshing a fixture hash. The fixtures use synthetic data and have normalized author metadata.
- Use `python tools/compare_excel_macros.py` after changing the workbook object model. To cover more of it, add a macro to `tests/excel/ParityScenarios.bas` and run it with `--save`.
- After rebuilding the native CLI and WASM, run `node tests/web.mjs` to compare both outputs on the same Excel-authored fixtures.
