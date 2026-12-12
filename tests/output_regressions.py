#!/usr/bin/env python3
"""Exercise the Rust CLI on generated OOXML edge cases in both output modes."""

import io
import os
import subprocess
import tempfile
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula

ROOT = Path(__file__).resolve().parents[1]
RUST = Path(os.environ.get("EXCEL_SPLITTER", ROOT / "target" / "debug" / "excel-splitter"))
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XR = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
SHEET = "xl/worksheets/sheet1.xml"
COMMENTS = "xl/comments/comment1.xml"
FORMATS = {group: f'"{group}组专用格式"0.00' for group in "甲乙"}


def make_fixture(path, case):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["组别", "金额", "计算"])
    sheet.append(["甲", 20])
    sheet.append(["乙", 100])
    sheet.append(["乙", 999])
    if case == "index":
        sheet["C3"] = "=SUM(B3:INDEX(B:B,ROW()))"
    elif case == "offset":
        sheet["C3"] = "=SUM(B3:OFFSET(B3,0,0))"
    elif case == "array":
        sheet["B3"] = 80
        sheet["C2"] = ArrayFormula(ref="C2:C3", text="=B2:B3/SUM(B2:B3)")
        sheet["C3"] = 0.8  # Cached array result whose anchor will be excluded.
    elif case in ("uid", "meta"):
        for row, group in enumerate("甲乙", 2):
            cell = sheet.cell(row, 2)
            cell.comment = Comment(f"{group}组批注内容", f"仅{group}组作者")
            cell.number_format = FORMATS[group]
        sheet.auto_filter.ref = "A1:C4"
        sheet.auto_filter.add_filter_column(0, ["甲", "乙"])
    elif case == "rules":
        sheet.conditional_formatting.add("C2 C4", FormulaRule(formula=["$B2>0"]))
        sheet.add_data_validation(DataValidation(type="custom", sqref="C2 C4", formula1="$B2>0"))

    buf = io.BytesIO()
    book.save(buf)
    book.close()
    if case not in ("prefix", "uid"):
        path.write_bytes(buf.getvalue())
        return

    # openpyxl normally emits an unprefixed worksheet and no revision UID.
    part = SHEET if case == "prefix" else COMMENTS
    with ZipFile(buf) as src, ZipFile(path, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == part:
                root = ET.fromstring(data)
                ET.register_namespace("x" if case == "prefix" else "", MAIN)
                if case == "uid":
                    ET.register_namespace("xr", XR)
                    note = root.find(".//{*}comment[@ref='B3']")
                    note.set(f"{{{XR}}}uid", "{E5AB291F-B9A7-4013-BB7F-C1BE35119CD7}")
                data = ET.tostring(root, encoding="utf-8")
            dst.writestr(name, data)


class OutputRegressions(unittest.TestCase):
    def test_individual_files(self):
        self.check_mode(single=False)

    def test_single_workbook(self):
        self.check_mode(single=True)

    def check_mode(self, single):
        for case in ("index", "offset", "array", "uid", "prefix", "meta", "rules"):
            with self.subTest(case=case), tempfile.TemporaryDirectory() as tmp:
                source = Path(tmp) / f"{case}.xlsx"
                dest = Path(tmp) / "output"
                make_fixture(source, case)
                args = [
                    str(RUST), "--input", str(source), "--header-rows", "1",
                    "--key-column", "1", "--group", "乙", "--output-dir", str(dest),
                ]
                if single:
                    args.append("--single-workbook")
                result = subprocess.run(args, capture_output=True, encoding="utf-8", timeout=60)
                expected_error = {"offset": "OFFSET", "array": "数组公式"}.get(case)
                if expected_error:
                    self.assertEqual(result.returncode, 1, result.stdout or result.stderr)
                    self.assertIn(expected_error, result.stderr)
                    self.assertEqual(list(dest.glob("*")), [])
                    continue
                self.assertEqual(result.returncode, 0, result.stderr)
                files = list(dest.glob("*.xlsx"))
                self.assertEqual(len(files), 1, files)
                self.check_output(files[0], case, single)

    def check_output(self, path, case, single):
        with ZipFile(path) as archive:
            parts = {}
            for name in archive.namelist():
                if name.endswith((".xml", ".rels", ".vml")):
                    try:
                        parts[name] = ET.fromstring(archive.read(name))
                    except ET.ParseError as exc:
                        self.fail(f"{name}: {exc}")
        if case == "meta":
            authors = [a.text for a in parts[COMMENTS].findall(".//{*}author")]
            filters = [f.get("val") for f in parts[SHEET].findall(".//{*}filter")]
            formats = [f.get("formatCode") for f in parts["xl/styles.xml"].findall(".//{*}numFmt")]
            self.assertEqual(authors, ["仅乙组作者"])
            self.assertEqual(filters, ["乙"])
            self.assertNotIn(FORMATS["甲"], formats)
            self.assertIn(FORMATS["乙"], formats)

        book = openpyxl.load_workbook(path)
        try:
            self.assertEqual(book.sheetnames, ["乙" if single else "Sheet"])
            sheet = book.active
            rows = list(sheet.iter_rows(min_row=2, max_col=2, values_only=True))
            self.assertEqual(rows, [("乙", 100), ("乙", 999)])
            if case == "index":
                self.assertEqual(sheet["C2"].value, "=SUM(B2:INDEX(B:B,ROW()))")
            elif case in ("uid", "meta"):
                cell = sheet["B2"]
                self.assertIsNotNone(cell.comment)
                self.assertEqual(cell.comment.text, "乙组批注内容")
                self.assertEqual(cell.comment.author, "仅乙组作者")
                self.assertEqual(cell.number_format, FORMATS["乙"])
            elif case == "rules":
                cf = sheet.conditional_formatting
                rules = [(str(area.sqref), rule.formula) for area in cf for rule in cf[area]]
                validations = [(str(d.sqref), d.formula1) for d in sheet.data_validations.dataValidation]
                self.assertEqual(rules, [("C3", ["$B3>0"])])
                self.assertEqual(validations, [("C3", "$B3>0")])
        finally:
            book.close()


if __name__ == "__main__":
    unittest.main()
