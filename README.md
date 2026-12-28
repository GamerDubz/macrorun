# Macrorun

Run supported Excel VBA macros on your computer from the command line, an MCP
client, or a browser. The Rust runtime has no external dependencies and
processes workbooks locally.

```sh
macrorun list report.xlsm
macrorun check report.xlsm
macrorun report.xlsm Reports.Fill "June" --dry-run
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
same list, parser diagnostics, and what the macros could do to a computer. It
exits with 1 when diagnostics are present.
An input or runtime failure exits with 2 and a message on stderr. `--json` on
a run emits the return value, printed lines, and calculation notes. Arguments
are passed as strings and converted to each VBA parameter's declared type.
`--answer TEXT` can be repeated to supply InputBox answers in order.

## See what a macro changes

`--dry-run` runs the macro on a copy in memory, saves nothing, and lists what
it did:

```
Cells changed: 2 (0 with another formula). Recalculated: 2. Formatted: 2.

[Report]
  insert 3:3
  changed: A2:B2
  recalculated: B6, B9
    A2: (empty) -> "Pencils"
    B2: (empty) -> 4
    B6 =SUM(B2:B5): 10 -> 14
    B9 =B6*2: 20 -> 28
  format of A1:B1: bold false -> true
```

The list has every changed cell and formula, cells that only show another
result, formats, merged cells, tables, names, and added, deleted, renamed,
moved or hidden sheets. Cells that moved because a row or column went in or
out are not counted as changes. With `--files` it also has each file that
would be made, replaced or deleted. `--changes` gives the same list for a run
that does save, `--json` gives it as JSON, and `--details N` sets how many
single cells it shows for each sheet. The changed ranges are always complete.

Results are stored together or not at all. The files that a macro writes stay
in memory until it has finished. Then they and the new workbook are put in
place in one go. If the macro fails, or one of the files cannot be stored,
everything stays as it was.

## See what a macro could do before you trust it

`check` reads the source and runs nothing. Under `safety` it lists each line
that can start a program, download, write or delete files, change the registry
or other macros, call Windows functions, or hide text, and the procedures that
start by themselves when Excel opens the file:

```
"safety":{"level":"high","runs_by_itself":["ThisWorkbook.Workbook_Open"],
 "findings":[{"risk":"starts-programs","at":"ThisWorkbook:3",
  "code":"Set x = CreateObject(\"WScript.Shell\")","means":"It can start another program."}],
 "workbook":[]}
```

It also says when a project is locked or signed, and when a workbook has Excel
4 macro sheets or embedded objects, which it does not look into. It is a list
of things to look at and no virus scan: `none-found` does not prove that a file
is safe.

## Formulas

About 390 worksheet functions work, with `LET`, `LAMBDA` and its helpers, and
array results that fill the cells beside them (`Formula2`, `A1#`, `@`).
`tests/excel/formulas.tsv` has 2,090 formulas with the answers of Excel 16, and
every one gives the same here; `XIRR` agrees to eight digits. Missing are the
functions for bonds and complex numbers, cubes, `GROUPBY`, `PIVOTBY`,
`FORECAST.ETS`, and those that need the internet.

## Install

Download the program for Windows or Linux from the [releases](https://github.com/GamerDubz/macrorun/releases), unpack it and run it.
Or install it, also on a Mac, from [crates.io](https://crates.io/crates/macrorun) with Rust 1.99 or newer:

```
cargo install macrorun
```

### As a plugin for Claude Code or Codex

The plugin has the MCP server and a small skill that tells an agent how to work with it. The plugin needs the program: `macrorun` must be on the PATH, as `cargo install macrorun` puts it.

```
claude plugin marketplace add GamerDubz/macrorun
claude plugin install macrorun@macrorun
```

```
codex plugin marketplace add GamerDubz/macrorun
codex plugin add macrorun@macrorun
```

## Browser and MCP

`macrorun serve` serves the app on loopback port 8093. To host it as static
files, copy `web/index.html`, `web/worker.js`, and `web/macrorun.wasm` together.
The browser runs the macro in a worker, lists what it changed and downloads a
new `.xlsx` workbook.
The local server reports its app name, version, and readiness at `GET /health`.

Run `macrorun mcp` for stdio MCP. The tools are `inspect`, `run`, and `spec`.
Paths are relative to the MCP server's workspace, and `run` optionally saves a
new `.xlsx` there. With `dry_run` it saves nothing and returns the list of
changes. The native CLI and MCP use the same workbook runtime as WASM.

## Compatibility

The supported subset includes VBA procedures, arrays, classes, common workbook
formulas, and many worksheet, range, formatting and table operations. Excel's
object model is larger than this runtime. Expect gaps in areas such as add-ins,
forms, pivot tables, charts, or external data integrations. Where a worksheet
formula is unsupported, the runtime reports a note and keeps the cached value
for Excel to recalculate. `Range.Text` does not turn into `####` when a column
is too narrow.

Macros cannot use the network, start host programs or use external COM servers. Workbook macros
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

Run `python tools/record_formulas.py` to ask Excel for the answers in
`tests/excel/formulas.tsv` again, and `python tools/compare_excel_spill.py` to
compare step by step how array results fill cells.

Run `python tools/compare_excel_authored.py` on Windows with Excel and
`pywin32` to compare the same six macro runs in Excel and Macrorun. The
fixtures in `tests/excel` were authored and saved in Excel using synthetic data.
The comparison checks saved formula values before Excel can recalculate them,
then compares formulas, formatting and worksheet properties in Excel. It also
checks that Macrorun preserves the original VBA project.

Run `python tools/compare_excel_macros.py` to run the 17 macros of
`tests/excel/ParityScenarios.bas` in Excel and in Macrorun. They sort, filter,
insert, delete, copy, fill, find, replace, format, calculate and rearrange
sheets. The check compares every cell, formula, format and sheet, and compares
the dry run's list with what changed in Excel. All 17 give the same workbook in
Excel 16. `--save` stores Excel's results in `tests/excel/parity.json`, which
`cargo test` checks on every system.

After building the native CLI and WASM, run `node tests/web.mjs`. It checks the same inputs on
both builds. The Macrorun test compares the result report and workbook bytes.

The 1.0 comparison matched all 30 sampled Excel formula results.

## Benchmarks

Medians on Windows 11 with a Ryzen 5 2600. "Program" is a whole run of the command line, with starting up and reading the file. "WASM" is
the browser version, already loaded, in Node 24.

| | Program | WASM |
|---|---:|---:|
| Ledger saved by Excel | 41.0 ms | 2.3 ms |
| Statistics of 24,000 rows | 134.7 ms | 99.3 ms |
| Size on disk (Windows) | 4.05 MiB | 1.69 MiB |

Run `node bench/bench.mjs` after building. It checks that no result has changed
and compares with `bench/results.json`, which has every sample. The 24,000 rows
are airport elevations from [OurAirports](https://ourairports.com/data/), which
are in the public domain. The macro computes mode, average, median and count.

## License

MIT. To help, see [CONTRIBUTING.md](CONTRIBUTING.md).
