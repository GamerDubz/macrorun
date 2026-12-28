"""Compare Macrorun with installed Excel. Windows and pywin32 required."""

import math
import subprocess
import tempfile
import xml.etree.ElementTree as xml
from pathlib import Path
from zipfile import ZipFile

from pywintypes import com_error
from win32com.client import DispatchEx


FORMULAS = (
    "SUM(A1:A3)", "COUNTIF(A1:A3,\">2\")", "MEDIAN(A1:A3)", 'FIND("c","abcd")',
    "XMATCH(4,A1:A3)", "XLOOKUP(4,A1:A3,A1:A3)", "INDEX(A1:A3,2)",
    "AVERAGE(A1:A3)", "MIN(A1:A3)", "MAX(A1:A3)", "SUMPRODUCT(A1:A3,A1:A3)",
    "COUNTIFS(A1:A3,\">2\",A1:A3,\"<6\")", "MAXIFS(A1:A3,A1:A3,\"<6\")",
    "STDEV.S(A1:A3)", "VAR.P(A1:A3)", "PERCENTILE.INC(A1:A3,0.5)",
    "DATE(2026,1,2)", "WEEKDAY(DATE(2026,1,2),2)", "DAYS(DATE(2026,1,8),DATE(2026,1,2))",
    "ROUND(1.285,2)", "FLOOR.MATH(-3.4)", "BITAND(7,3)", "ISNUMBER(A1)",
    'TEXTJOIN("-",TRUE,"One","Two")', 'CONCAT("T","est")', 'LEFT("abcd",2)',
    'IFNA(NA(),"missing")', 'IF(A1>1,"yes","no")', 'UNICHAR(8594)',
    'NUMBERVALUE("1,5",",",".")',
)


def command(binary, *args):
    subprocess.run([binary, *args], capture_output=True, text=True, encoding="utf-8", check=True, timeout=30)


def cached_values(workbook):
    values = {}
    with ZipFile(workbook) as package:
        sheet = xml.fromstring(package.read("xl/worksheets/sheet1.xml"))
        for cell in sheet.findall(".//{*}c"):
            name = cell.attrib["r"]
            if not name.startswith("B"):
                continue
            text = cell.findtext("{*}v")
            kind = cell.get("t")
            if kind == "e":
                raise AssertionError(f"Macrorun cached an error at {name}: {text}")
            if kind == "b":
                values[name] = text == "1"
            elif kind == "str":
                values[name] = text
            elif text is not None:
                values[name] = float(text)
    return values


def run_packed_vba(binary, directory):
    source = directory / "NativeCheck.bas"
    source.write_text(
        "Option Explicit\n"
        "Public Sub WriteProbe()\n"
        '    ThisWorkbook.Worksheets(1).Range("A1").Value2 = 6 * 7\n'
        "End Sub\n"
        "Public Sub PrepareWorkbook()\n"
        '    ThisWorkbook.Worksheets(1).Range("B1").Value2 = "prepared"\n'
        "End Sub\n",
        encoding="utf-8",
    )
    packed = directory / "native-pack.xlsm"
    preserved = directory / "native-preserve.xlsm"
    direct = directory / "native-source.xlsm"
    command(binary, "pack", source, "-o", packed)
    command(binary, packed, "PrepareWorkbook", "-o", preserved)
    command(binary, "--code", source, "PrepareWorkbook", "-o", direct)

    excel = DispatchEx("Excel.Application")
    try:
        excel.Visible = False
        excel.DisplayAlerts = False
        # Use this new instance's default automation settings. Only open the
        # fixed, locally generated fixtures above in this instance.
        for path, prepared in ((packed, None), (preserved, "prepared"), (direct, "prepared")):
            workbook = excel.Workbooks.Open(
                str(path), UpdateLinks=0, ReadOnly=True, IgnoreReadOnlyRecommended=True, AddToMru=False,
            )
            try:
                sheet = workbook.Worksheets(1)
                result = sheet.Range("A1")
                assert result.Value2 is None, f"{path.name}: expected an empty A1 before Excel runs VBA"
                assert sheet.Range("B1").Value2 == prepared, f"{path.name}: unexpected prepared state"
                try:
                    excel.Run(f"'{workbook.Name}'!NativeCheck.WriteProbe")
                except com_error as error:
                    raise RuntimeError(
                        f"Excel could not execute the packed probe in {path.name} "
                        f"(automation mode {excel.AutomationSecurity}): {error}"
                    ) from error
                assert result.Value2 == 42, f"{path.name}: Excel wrote {result.Value2!r} instead of 42"
                print(f"Excel {excel.Version} executed NativeCheck.WriteProbe in {path.name}: A1=42")
            finally:
                workbook.Close(False)
    finally:
        excel.Quit()


def compare(binary, directory):
    source = directory / "Compare.bas"
    packed = directory / "compare.xlsm"
    result = directory / "compare.xlsx"
    code = [
        "Option Explicit", "Sub CalculateSample()",
        'Range("A1").Value = 2', 'Range("A2").Value = 4', 'Range("A3").Value = 6',
        'Range("A1").Font.Bold = True', 'Range("A1").NumberFormat = "0.00"',
    ]
    for index, formula in enumerate(FORMULAS, 1):
        quoted = formula.replace('"', '""')
        code.append(f'Range("B{index}").Formula = "={quoted}"')
    source.write_text("\n".join([*code, "End Sub", ""]), encoding="utf-8")
    command(binary, "pack", source, "-o", packed)
    command(binary, packed, "CalculateSample", "-o", result)
    values = cached_values(result)

    excel = DispatchEx("Excel.Application")
    try:
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AutomationSecurity = 3  # Disable workbook macros for this isolated instance.
        print(f"Excel {excel.Version}")

        def open_readonly(path):
            return excel.Workbooks.Open(
                str(path), UpdateLinks=0, ReadOnly=True, IgnoreReadOnlyRecommended=True, AddToMru=False,
            )

        workbook = open_readonly(packed)
        try:
            assert workbook.HasVBProject, "Excel did not recognize the packed VBA project."
        finally:
            workbook.Close(False)
        workbook = open_readonly(result)
        try:
            excel.CalculateFull()
            sheet = workbook.Worksheets.Item(1)
            assert sheet.Range("A1").Font.Bold
            assert sheet.Range("A1").NumberFormat == "0.00"
            excel_values = sheet.Range(f"B1:B{len(FORMULAS)}").Value2
            mismatches = []
            for index, (formula, (expected,)) in enumerate(zip(FORMULAS, excel_values, strict=True), 1):
                actual = values.get(f"B{index}")
                if isinstance(actual, float) and isinstance(expected, (int, float)):
                    equal = math.isclose(actual, expected, rel_tol=1e-10, abs_tol=1e-12)
                else:
                    equal = actual == expected
                if not equal:
                    mismatches.append(f"{formula}: Macrorun={actual!r}, Excel={expected!r}")
            print(f"{len(FORMULAS) - len(mismatches)}/{len(FORMULAS)} formula results matched; workbook and styles opened.")
            if mismatches:
                raise AssertionError("\n".join(mismatches))
        finally:
            workbook.Close(False)
    finally:
        excel.Quit()


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--binary", type=Path, default=Path("target/release/macrorun.exe"))
    parser.add_argument("--run-packed-vba", action="store_true", help="Run the generated cell-write probes in Excel")
    args = parser.parse_args()
    with tempfile.TemporaryDirectory(prefix="macrorun-excel-") as directory:
        binary = args.binary.resolve(strict=True)
        directory = Path(directory)
        compare(binary, directory)
        if args.run_packed_vba:
            run_packed_vba(binary, directory)
