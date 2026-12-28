"""Compare the frozen Excel-authored fixtures in Excel and Macrorun."""

import re
import argparse
import hashlib
import json
import math
import posixpath
import subprocess
import tempfile
import xml.etree.ElementTree as xml
from pathlib import Path
from zipfile import ZipFile

from win32com.client import DispatchEx


FIXTURES = Path(__file__).resolve().parents[1] / "tests" / "excel"
RELATIONSHIP_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def read_fixtures():
    config = json.loads((FIXTURES / "cases.json").read_text(encoding="utf-8"))
    paths = []
    for fixture in config["workbooks"]:
        path = FIXTURES / fixture["file"]
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        if digest != fixture["sha256"]:
            raise ValueError(f"{path.name} changed. Review its VBA source before refreshing its hash.")
        paths.append(path)
    return paths, config["macros"]


def read_cells(path):
    """Read stored results directly, before Excel can recalculate the file."""
    with ZipFile(path) as workbook:
        project = workbook.read("xl/vbaProject.bin")
        sheet_list = xml.fromstring(workbook.read("xl/workbook.xml"))
        relationships = {
            ref.get("Id"): ref.get("Target")
            for ref in xml.fromstring(workbook.read("xl/_rels/workbook.xml.rels"))
        }
        strings = []
        if "xl/sharedStrings.xml" in workbook.namelist():
            strings = [
                "".join(text.text or "" for text in item.findall(".//{*}t"))
                for item in xml.fromstring(workbook.read("xl/sharedStrings.xml"))
            ]
        stored = {}
        for sheet in sheet_list.findall(".//{*}sheet"):
            target = relationships[sheet.get(RELATIONSHIP_ID)]
            part = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
            for cell in xml.fromstring(workbook.read(part)).findall(".//{*}c"):
                value = cell.findtext("{*}v")
                kind = cell.get("t", "n")
                if kind == "inlineStr":
                    kind = "str"
                    value = "".join(text.text or "" for text in cell.findall(".//{*}t"))
                elif kind == "s" and value is not None:
                    kind, value = "str", strings[int(value)]
                elif kind == "n" and value is not None:
                    value = float(value)
                if value is not None or cell.get("s") or cell.find("{*}f") is not None:
                    stored[sheet.get("name"), cell.get("r")] = None if value is None else (kind, value)
    return stored, project


def describe(workbook, addresses):
    sheets = [(sheet.Name, sheet.CodeName, sheet.Visible) for sheet in workbook.Worksheets]
    lookup = {sheet.Name: sheet for sheet in workbook.Worksheets}
    properties = {}
    for name, address in addresses:
        if name not in lookup:
            continue
        cell = lookup[name].Range(address)
        owner = cell.MergeArea
        properties[name, address] = {
            "formula": re.sub(r"#REF![$A-Z0-9:]+", "#REF!", cell.Formula2) if cell.HasFormula else None,
            "number_format": cell.NumberFormat,
            "bold": cell.Font.Bold,
            "italic": cell.Font.Italic,
            "row_hidden": cell.EntireRow.Hidden,
            "merged_area": owner.Address if cell.MergeCells else None,
        }
    return bool(workbook.Date1904), sheets, properties


def equal_value(left, right):
    if left and right and left[0] == right[0] == "n":
        return math.isclose(left[1], right[1], rel_tol=1e-12, abs_tol=1e-12)
    return left == right


def run_macrorun(binary, fixture, macro, result):
    process = subprocess.run(
        [binary, fixture, macro, "--json", "-o", result],
        capture_output=True, text=True, encoding="utf-8", timeout=30,
    )
    if process.returncode:
        raise RuntimeError(f"{fixture.name}, {macro}: {process.stderr.strip()}")
    report = json.loads(process.stdout)
    if report.get("notes"):
        raise AssertionError(f"{fixture.name}, {macro}: {report['notes']}")


def compare_cases(binary, directory):
    fixtures, macros = read_fixtures()
    excel = DispatchEx("Excel.Application")
    try:
        excel.Visible = False
        excel.DisplayAlerts = False
        print(f"Excel {excel.Version}", flush=True)

        def open_readonly(path):
            return excel.Workbooks.Open(
                str(path), UpdateLinks=0, ReadOnly=True, IgnoreReadOnlyRecommended=True, AddToMru=False,
            )

        for fixture in fixtures:
            _, original_project = read_cells(fixture)
            for macro in macros:
                label = f"{fixture.stem}-{macro.rsplit('.', 1)[-1]}"
                macrorun_path = directory / f"{label}-macrorun.xlsm"
                excel_path = directory / f"{label}-excel.xlsm"
                run_macrorun(binary, fixture, macro, macrorun_path)
                actual, project = read_cells(macrorun_path)
                assert project == original_project, f"{label}: original VBA project changed"
                workbook = open_readonly(fixture)
                try:
                    excel.Run(f"'{workbook.Name}'!{macro}")
                    excel.CalculateFull()
                    workbook.SaveCopyAs(str(excel_path))
                    expected, _ = read_cells(excel_path)
                    addresses = sorted(actual.keys() | expected.keys())
                    native_date, native_sheets, native_properties = describe(workbook, addresses)
                finally:
                    workbook.Close(False)
                workbook = open_readonly(macrorun_path)
                try:
                    result_date, result_sheets, result_properties = describe(workbook, addresses)
                finally:
                    workbook.Close(False)

                differences = []
                if (native_date, native_sheets) != (result_date, result_sheets):
                    differences.append(
                        f"workbook properties: Excel={(native_date, native_sheets)!r}, "
                        f"Macrorun={(result_date, result_sheets)!r}"
                    )
                for key in addresses:
                    if not equal_value(expected.get(key), actual.get(key)):
                        differences.append(f"{key}: cached Excel={expected.get(key)!r}, Macrorun={actual.get(key)!r}")
                    if native_properties.get(key) != result_properties.get(key):
                        differences.append(
                            f"{key}: Excel={native_properties.get(key)!r}, Macrorun={result_properties.get(key)!r}"
                        )
                if differences:
                    raise AssertionError(f"{label}:\n" + "\n".join(differences))
                print(f"{label}: {len(addresses)} cells matched, and source VBA was preserved", flush=True)
    finally:
        excel.Quit()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--binary", type=Path, default=Path("target/release/macrorun.exe"))
    arguments = parser.parse_args()
    with tempfile.TemporaryDirectory(prefix="macrorun-excel-authored-") as directory:
        compare_cases(arguments.binary.resolve(strict=True), Path(directory))
