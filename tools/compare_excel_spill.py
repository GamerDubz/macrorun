"""Run tests/excel/Spill.bas in Excel and in Macrorun and compare each step, and the workbook that Macrorun saves.

With --save it stores what Excel showed in tests/excel/spill.txt, which `cargo test` uses where there is no Excel.
Windows, Excel and pywin32 required.
"""
import os
import subprocess
import sys
import tempfile
import time
from pathlib import Path

import pywintypes
from win32com.client import DispatchEx

ROOT = Path(__file__).resolve().parent.parent
PROGRAM = ROOT / "target/release/macrorun.exe"


def patient(read):
    """Excel turns calls down while it is busy."""
    def go(book):
        for wait in (1, 2, 4, 0):
            try:
                return read(book)
            except pywintypes.com_error as error:
                if error.hresult != -2147418111 or not wait:
                    raise
                time.sleep(wait)
    return go


@patient
def log(book):
    sheet = book.Worksheets("Log")
    return [str(sheet.Cells(i, 1).Value) for i in range(2, 40) if sheet.Cells(i, 1).Value]


@patient
def cells(book):
    return {c.Address: (c.Formula2, c.Text, c.HasSpill, c.HasArray) for c in book.Worksheets(1).Range("A1:V6").Cells if c.Formula2 or c.HasSpill}


def main():
    bad = 0
    excel = DispatchEx("Excel.Application")
    try:
        excel.DisplayAlerts = False
        with tempfile.TemporaryDirectory(prefix="macrorun-spill-", ignore_cleanup_errors=True) as folder:
            source, ours = os.path.join(folder, "source.xlsm"), os.path.join(folder, "ours.xlsm")
            subprocess.run([PROGRAM, "pack", ROOT / "tests/excel/Spill.bas", "-o", source], check=True)
            subprocess.run([PROGRAM, source, "Go", "-o", ours], check=True)
            book = excel.Workbooks.Open(source)
            excel.Run("'source.xlsm'!M.Go")
            theirs = log(book), cells(book)
            book.Close(False)
            book = excel.Workbooks.Open(ours)
            mine = log(book), cells(book)
            excel.CalculateFull()
            again = cells(book)
            book.Close(False)
    finally:
        excel.Quit()
    for a, b in zip(theirs[0], mine[0], strict=True):
        a, b = set(a.split("  ")), set(b.split("  "))
        if a != b:
            bad += 1
            print("Excel only", sorted(a - b), "\nMacrorun only", sorted(b - a))
    for what, x in (("saved", mine[1]), ("recalculated", again)):
        if x != theirs[1]:
            bad += 1
            print(what, "workbook differs:", {k: (theirs[1].get(k), x.get(k)) for k in theirs[1].keys() | x.keys() if theirs[1].get(k) != x.get(k)})
    if "--save" in sys.argv:
        (ROOT / "tests/excel/spill.txt").write_text("\n".join(theirs[0]) + "\n", encoding="utf-8", newline="\n")
    print(f"{len(theirs[0])} steps, {bad} differences")
    return bool(bad)


if __name__ == "__main__":
    sys.exit(main())
