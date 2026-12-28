"""Run the macros of tests/excel/ParityScenarios.bas in Excel and in Macrorun, and compare the workbooks.

Also checks that a dry run lists the same changed cells as a comparison of Excel's own workbooks before and after.
With --save it stores Excel's results in tests/excel/parity.json, which `cargo test` uses where there is no Excel.
Windows, Excel and pywin32 required.
"""

import argparse
import json
import re
import subprocess
import sys
import tempfile
import threading
from pathlib import Path

import pywintypes
import win32api
import win32con
import win32process
from win32com.client import DispatchEx

from compare_excel_authored import FIXTURES, describe, equal_value, read_cells

SOURCE = FIXTURES / "ParityScenarios.bas"
RESULTS = FIXTURES / "parity.json"


def cells_of(ranges):
    """All addresses in blocks such as A1:B2."""
    def number(name):
        n = 0
        for c in name:
            n = n * 26 + ord(c) - 64
        return n

    def name(n):
        s = ""
        while n:
            n, k = divmod(n - 1, 26)
            s = chr(65 + k) + s
        return s

    out = set()
    for block in ranges:
        ends = [re.fullmatch(r"([A-Z]+)(\d+)", e).groups() for e in (block.split(":") * 2)[:2]]
        for c in range(number(ends[0][0]), number(ends[1][0]) + 1):
            out |= {f"{name(c)}{r}" for r in range(int(ends[0][1]), int(ends[1][1]) + 1)}
    return out


def formula_text(cell):
    """A cell of a deleted sheet is #REF!A1 until the file is saved, and #REF! from then on."""
    return re.sub(r"#REF!\$?[A-Z]+\$?\d+(:\$?[A-Z]+\$?\d+)?", "#REF!", cell.Formula)


def content(workbook, stored):
    """Formula and value of every cell that has any. An array that spills or a shared formula counts for each cell."""
    lookup = {s.Name: s for s in workbook.Worksheets}
    out = {}
    for (sheet, address), value in stored.items():
        cell = lookup[sheet].Range(address)
        formula = formula_text(cell) if cell.HasFormula else None
        if formula or value is not None:
            out[sheet, address] = (formula, value)
    return out


def stop(process):
    """Excel waits for an answer when a macro fails in it, and nobody is there."""
    try:
        handle = win32api.OpenProcess(win32con.PROCESS_TERMINATE, False, process)
        win32api.TerminateProcess(handle, 1)
    except pywintypes.error:
        pass


def compare(binary, macros):
    """Runs the macros in one Excel. Gives what Excel made of each, and how many differ."""
    saved, wrong = {}, 0
    excel = DispatchEx("Excel.Application")
    process = win32process.GetWindowThreadProcessId(excel.Hwnd)[1]
    timer = threading.Timer(60 + 30 * len(macros), stop, [process])
    timer.start()
    try:
        excel.Visible = False
        excel.DisplayAlerts = False

        def run(*args):
            done = subprocess.run([binary, *args], capture_output=True, text=True, encoding="utf-8", timeout=30)
            if done.returncode:
                raise RuntimeError(done.stderr.strip())
            return done.stdout

        def open_readonly(path):
            return excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True, IgnoreReadOnlyRecommended=True, AddToMru=False)

        with tempfile.TemporaryDirectory(prefix="macrorun-parity-") as directory:
            directory = Path(directory)
            base = directory / "base.xlsm"
            run("--code", SOURCE, "Setup", "-o", base)
            for macro in macros:
                differences = []
                ours, theirs = directory / f"{macro}-macrorun.xlsm", directory / f"{macro}-excel.xlsm"
                workbook = open_readonly(base)
                try:
                    before = content(workbook, read_cells(base)[0])
                    excel.Run(f"'{workbook.Name}'!ParityScenarios.{macro}")
                    excel.CalculateFull()
                    workbook.SaveCopyAs(str(theirs))
                    expected = read_cells(theirs)[0]
                    after = content(workbook, expected)
                    try:
                        run(base, macro, "-o", ours)
                    except RuntimeError as error:
                        print(f"{macro}: Macrorun stopped: {error}")
                        wrong += 1
                        continue
                    actual = read_cells(ours)[0]
                    addresses = sorted(expected.keys() | actual.keys())
                    native = describe(workbook, addresses)
                finally:
                    workbook.Close(False)
                try:
                    workbook = open_readonly(ours)
                except pywintypes.com_error:
                    print(f"{macro}: Excel cannot open what Macrorun saved", flush=True)
                    wrong += 1
                    continue
                try:
                    result = describe(workbook, addresses)
                finally:
                    workbook.Close(False)
                plain = lambda sheets: [(name, visible) for name, _, visible in sheets]
                if plain(native[1]) != plain(result[1]):
                    differences.append(f"sheets: Excel={plain(native[1])}, Macrorun={plain(result[1])}")
                for key in addresses:
                    if not equal_value(expected.get(key), actual.get(key)):
                        differences.append(f"{key}: Excel={expected.get(key)!r}, Macrorun={actual.get(key)!r}")
                    if native[2].get(key) != result[2].get(key):
                        differences.append(f"{key}: Excel={native[2].get(key)}, Macrorun={result[2].get(key)}")

                # Moved and renamed cells are not changes in the report, so only the other macros can be compared so.
                report = json.loads(run(base, macro, "--dry-run", "--json"))["changes"]
                structural = any("moved" in s for s in report["sheets"]) or "sheets_renamed" in report
                if not structural:
                    listed = {(s["sheet"], a) for s in report["sheets"] for k in ("changed", "recalculated") for a in cells_of(s.get(k, []))}
                    real = {k for k in before.keys() | after.keys() if before.get(k, (None, None))[0] != after.get(k, (None, None))[0]
                            or not equal_value(before.get(k, (None, None))[1], after.get(k, (None, None))[1])}
                    if listed != real:
                        differences.append(f"dry run: listed only {sorted(listed - real)}, missed {sorted(real - listed)}")
                saved[macro] = {
                    "sheets": plain(native[1]),
                    "cells": {f"{s}!{a}": [f, None if v is None else v[1] if v[0] != "b" else v[1] == "1"] for (s, a), (f, v) in sorted(after.items())},
                }
                wrong += bool(differences)
                print(f"{macro}: " + ("\n  ".join([f"{len(differences)} differences", *differences]) if differences else f"{len(addresses)} cells matched") , flush=True)
        excel.Quit()
    finally:
        timer.cancel()
        stop(process)
    return saved, wrong


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--binary", type=Path, default=Path("target/release/macrorun.exe"))
    parser.add_argument("--only", help="names of macros, with commas")
    parser.add_argument("--save", action="store_true")
    parser.add_argument("--part", type=Path, help=argparse.SUPPRESS)
    arguments = parser.parse_args()
    binary = arguments.binary.resolve(strict=True)
    macros = re.findall(r"^Public Sub (\w+)", SOURCE.read_text(encoding="utf-8"), re.M)[1:]
    if arguments.only:
        macros = [m for m in macros if m in arguments.only.split(",")]
    if arguments.part:
        arguments.part.write_text(json.dumps(compare(binary, macros)), encoding="utf-8")
        return
    # Excel answers one question at a time, so four of them share the work.
    with tempfile.TemporaryDirectory(prefix="macrorun-parity-") as directory:
        parts = [(Path(directory) / f"{i}.json", macros[i::4]) for i in range(4) if macros[i::4]]
        runs = [subprocess.Popen([sys.executable, __file__, "--binary", binary, "--only", ",".join(m), "--part", p]) for p, m in parts]
        if any([r.wait() for r in runs]):
            raise SystemExit("an Excel did not finish")
        results = [json.loads(p.read_text(encoding="utf-8")) for p, _ in parts]
    wrong = sum(r[1] for r in results)
    saved = {m: r[0][m] for m in macros for r in results if m in r[0]}
    if arguments.save and not wrong and not arguments.only:
        RESULTS.write_text(json.dumps(saved, separators=(",", ":"), ensure_ascii=False).replace('},"', '},\n"') + "\n", encoding="utf-8", newline="\n")
    print(f"{len(macros) - wrong} of {len(macros)} macros give the same workbook")
    raise SystemExit(bool(wrong))


if __name__ == "__main__":
    main()
