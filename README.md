# Macrorun

Run supported Excel VBA macros on your computer from the command line, an MCP
client, or a browser. The Rust runtime has no external dependencies and
processes workbooks locally.

```sh
macrorun list report.xlsm
macrorun check report.xlsm
macrorun report.xlsm Reports.Fill "June" -o result.xlsx
macrorun --code Report.bas MakeReport -o result.xlsx
macrorun pack Report.bas -o macros.xlsm
macrorun serve
macrorun spec
```

Use a new filename for `-o`. Excel can open `.xlsx` results without VBA. Use
`.xlsm` output to retain the VBA project. Standalone `.bas` files support
UTF-8 and Windows-1252. Packing a `.bas` into `.xlsm` requires source
characters representable in Windows-1252.

`list` shows compiled public procedures. `check` prints JSON containing the
same list and parser diagnostics. It exits with 1 when diagnostics are present.
An input or runtime failure exits with 2 and a message on stderr. `--json` on
a run emits the return value, printed lines, and calculation notes. Arguments
are passed as strings and converted to each VBA parameter's declared type.
`--answer TEXT` can be repeated to supply InputBox answers in order.

## Install

Download the program for Windows, Linux or macOS from the [releases](https://github.com/GamerDubz/macrorun/releases), unpack it and run it.
Or install it from [crates.io](https://crates.io/crates/macrorun) with Rust 1.99 or newer:

```
cargo install macrorun
```

## Browser and MCP

`macrorun serve` serves the app on loopback port 8093. To host it as static
files, copy `web/index.html`, `web/worker.js`, and `web/macrorun.wasm` together.
The browser runs the macro in a worker and downloads a new `.xlsx` workbook.
The local server reports its app name, version, and readiness at `GET /health`.

Run `macrorun mcp` for stdio MCP. The tools are `inspect`, `run`, and `spec`.
Paths are relative to the MCP server's workspace, and `run` optionally saves a
new `.xlsx` there. The native CLI and MCP use the same workbook runtime as WASM.

## Compatibility

The supported subset includes VBA procedures, arrays, classes, common workbook
formulas, and many worksheet, range, formatting and table operations. Excel's
object model is larger than this runtime. Expect gaps in areas such as add-ins,
forms, pivot tables, charts, or external data integrations. Where a worksheet
formula is unsupported, the runtime reports a note and keeps the cached value
for Excel to recalculate.

Macros cannot start host programs or use external COM servers. Workbook macros
have file access disabled by default. The native CLI accepts `--files FOLDER`
for macros that intentionally read or write within a particular folder. This
flag grants write access, so use a dedicated folder for those runs. The browser
accepts inputs up to 64 MiB. Workbook archives can expand to at most 256 MiB in
WASM or 512 MiB natively.

## Build and verify

`bash build.sh` builds WASM and the native executable. Run `cargo test` and
`cargo clippy --all-targets -- -D warnings`. Set `FUZZ=12000` for a longer
damaged-workbook test.

On Windows with Excel and Python's `pywin32`, run
`python tools/compare_excel.py` to compare cached output with Excel's
recalculation on generated files. The check opens those files read-only and
disables macros in its own Excel instance. It also checks that Excel recognizes
the packed VBA project and reads the generated formatting.

Run `python tools/compare_excel.py --run-packed-vba` to also execute a generated
cell-write macro in Excel. It checks a newly packed workbook, a workbook saved
with its VBA retained, and an `.xlsm` saved directly from `.bas` source. The
execution check uses a separate Excel instance with its default automation
settings and opens only the generated fixtures.

Run `python tools/compare_excel_authored.py` on Windows with Excel and
`pywin32` to compare the same six macro runs in Excel and Macrorun. The
fixtures in `tests/excel` were authored and saved in Excel using synthetic data.
The comparison checks saved formula values before Excel can recalculate them,
then compares formulas, formatting and worksheet properties in Excel. It also
checks that Macrorun preserves the original VBA project.

After building the native CLI and WASM, run `node tests/web.mjs`. It checks the same inputs on
both builds. The Macrorun test compares the result report and workbook bytes.

The 1.0 comparison matched all 30 sampled Excel formula results.

## Benchmarks

Medians on Windows 11 with a Ryzen 5 2600. "Program" is a whole run of the command line, with starting up and reading the file. "WASM" is
the browser version, already loaded, in Node 24.

| | Program | WASM |
|---|---:|---:|
| Ledger saved by Excel | 37.1 ms | 2.6 ms |
| Statistics of 24,000 rows | 149.0 ms | 103.7 ms |
| Size on disk (Windows) | 3.30 MiB | 1.38 MiB |

Run `node bench/bench.mjs` after building. It checks that no result has changed
and compares with `bench/results.json`, which has every sample. The 24,000 rows
are airport elevations from [OurAirports](https://ourairports.com/data/), which
are in the public domain. The macro computes mode, average, median and count.

## License

MIT. To help, see [CONTRIBUTING.md](CONTRIBUTING.md).
