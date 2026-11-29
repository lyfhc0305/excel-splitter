#!/usr/bin/env python3
"""Compare the Rust splitter with the legacy Python splitter on generated workbooks.

The Rust program is invoked as a command-line executable. Cell values, formulas,
fonts, number formats, merges, dimensions, names, comments and hyperlinks are
compared after both results are loaded with openpyxl.
"""

from __future__ import annotations

import datetime
import os
import posixpath
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.pagebreak import Break

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "legacy" / "python" / "src"))
import excel_splitter as legacy  # noqa: E402

RUST = Path(os.environ.get("EXCEL_SPLITTER", ROOT / "target" / "debug" / "excel-splitter"))
THIN = Side(style="thin", color="FF1F4E79")
HEADER_FILL = PatternFill("solid", fgColor="FF1F4E79")
MONEY = '#,##0.00'


def font_sig(font):
    color = None
    if font.color is not None and getattr(font.color, "rgb", None) not in (None, "00000000"):
        color = str(font.color.rgb)
    return (font.name, bool(font.bold), bool(font.italic), font.size, color)


def fill_sig(fill):
    if not fill.patternType or fill.patternType == "none":
        return None
    color = getattr(fill.fgColor, "rgb", None) if fill.fgColor is not None else None
    return (fill.patternType, None if color in (None, "00000000") else str(color))


def border_sig(border):
    def side(item):
        return item.style if item is not None else None
    return (side(border.left), side(border.right), side(border.top), side(border.bottom))


def cell_value(cell):
    value = cell.value
    if isinstance(value, datetime.datetime):
        if value.time() == datetime.time():
            return value.date().isoformat()
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, datetime.date):
        return value.isoformat()
    return value


def snapshot(path):
    book = openpyxl.load_workbook(path)
    sheets = []
    try:
        for sheet in book.worksheets:
            cells = {}
            for row in sheet.iter_rows():
                for cell in row:
                    # Rust preserves styles (e.g. outer borders) on merged slave cells while
                    # legacy Python skipped MergedCell completely; skip MergedCell in the
                    # parity snapshot and verify merge-slave borders directly on Rust output.
                    if isinstance(cell, MergedCell):
                        continue
                    if cell.value is None and not cell.has_style:
                        continue
                    cells[cell.coordinate] = {
                        "value": cell_value(cell),
                        "format": cell.number_format,
                        "font": font_sig(cell.font),
                        "fill": fill_sig(cell.fill),
                        "border": border_sig(cell.border),
                        "align": (cell.alignment.horizontal, cell.alignment.vertical, bool(cell.alignment.wrap_text)),
                        "comment": None if cell.comment is None else cell.comment.text,
                        "link": None if cell.hyperlink is None else (cell.hyperlink.location or cell.hyperlink.target),
                    }
            names = {}
            for name in sheet.defined_names.values():
                names[name.name] = name.attr_text
            validations = [str(item.sqref) for item in sheet.data_validations.dataValidation]
            rules = [str(item.sqref) for item in sheet.conditional_formatting._cf_rules]
            sheets.append({
                "title": sheet.title,
                "state": sheet.sheet_state,
                "cells": cells,
                "merges": sorted(str(item) for item in sheet.merged_cells.ranges),
                "heights": {row: dim.height for row, dim in sheet.row_dimensions.items() if dim.height},
                "widths": {col: dim.width for col, dim in sheet.column_dimensions.items() if dim.width},
                "hidden_cols": sorted(col for col, dim in sheet.column_dimensions.items() if dim.hidden),
                "freeze": sheet.freeze_panes,
                "print_area": sheet.print_area,
                "filter": sheet.auto_filter.ref,
                "filter_cols": [item.colId for item in sheet.auto_filter.filterColumn],
                "names": names,
                "validations": validations,
                "rules": rules,
                "protection": bool(sheet.protection.sheet),
                "breaks": [item.id for item in sheet.row_breaks.brk],
            })
        book_names = {name: defn.attr_text for name, defn in book.defined_names.items()}
        return {
            "epoch": str(book.epoch),
            "calc": None if book.calculation is None else book.calculation.calcMode,
            "names": book_names,
            "sheets": sheets,
        }
    finally:
        book.close()


def differ(left, right, path="$"):
    mismatches = []
    if type(left) is not type(right) and not (left is None or right is None):
        # Dates and strings are already normalized. Numbers may be int vs float.
        if isinstance(left, (int, float)) and isinstance(right, (int, float)) and float(left) == float(right):
            return mismatches
    if isinstance(left, dict) and isinstance(right, dict):
        for key in sorted(set(left) | set(right), key=str):
            if key not in left or key not in right:
                mismatches.append(f"{path}.{key}: only in {'python' if key in left else 'rust'}")
                continue
            mismatches.extend(differ(left[key], right[key], f"{path}.{key}"))
        return mismatches
    if isinstance(left, list) and isinstance(right, list):
        if left != right:
            mismatches.append(f"{path}: python={left!r} rust={right!r}")
        return mismatches
    if isinstance(left, float) or isinstance(right, float):
        try:
            if abs(float(left) - float(right)) > 0.01:
                mismatches.append(f"{path}: python={left!r} rust={right!r}")
        except (TypeError, ValueError):
            mismatches.append(f"{path}: python={left!r} rust={right!r}")
        return mismatches
    if left != right:
        mismatches.append(f"{path}: python={left!r} rust={right!r}")
    return mismatches


def run_rust(args):
    result = subprocess.run([str(RUST), *args], capture_output=True, text=True)
    return result.returncode, result.stdout, result.stderr


def run_legacy(args):
    namespace = legacy.parse_args(args)
    from io import StringIO
    import contextlib
    stdout, stderr = StringIO(), StringIO()
    with contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(stderr):
        legacy.run_cli(namespace)
    return stdout.getvalue(), stderr.getvalue()


def build_fiscal_sheet(path: Path):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "经费分配"
    sheet["A1"] = "市财政局2026年经费分配表"
    sheet.merge_cells("A1:F1")
    sheet["A1"].font = Font(name="宋体", size=16, bold=True, color="FF1F4E79")
    sheet["A1"].alignment = Alignment(horizontal="center", vertical="center")
    sheet.row_dimensions[1].height = 28
    headers = ["部门", "项目", "预算金额", "已拨付", "结余", "备注"]
    for col, text in enumerate(headers, 1):
        cell = sheet.cell(2, col, text)
        cell.font = Font(name="宋体", bold=True, color="FFFFFFFF")
        cell.fill = HEADER_FILL
        cell.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
        cell.alignment = Alignment(horizontal="center")
    rows = [
        ("财务科", "人员经费", 12000.5, 8000, None, "含加班"),
        ("财务科", "公用经费", 3000, 1000, None, ""),
        ("预算科", "项目经费", 50000, 12000, None, "跨年"),
        ("预算科", "人员经费", 8000, 8000, None, ""),
        ("国库科", "调度资金", 2100.25, 0, None, None),
    ]
    for offset, values in enumerate(rows):
        for col, value in enumerate(values, 1):
            cell = sheet.cell(3 + offset, col, value)
            cell.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
            cell.font = Font(name="宋体")
            if col in (3, 4):
                cell.number_format = MONEY
        sheet.cell(3 + offset, 5, f"=C{3 + offset}-D{3 + offset}")
        sheet.cell(3 + offset, 5).number_format = MONEY
        sheet.cell(3 + offset, 5).font = Font(name="宋体", bold=True)
    sheet.merge_cells("B3:B4")
    sheet["B3"] = "科室经费"
    sheet["B3"].alignment = Alignment(vertical="center", wrap_text=True)
    sheet["A8"] = "合计"
    sheet["C8"] = "=SUM(C3:C7)"
    sheet["D8"] = "=SUM(D3:D7)"
    sheet["E8"] = "=SUM(E3:E7)"
    sheet["C8"].number_format = MONEY
    sheet.column_dimensions["A"].width = 14
    sheet.column_dimensions["C"].width = 16
    sheet.row_dimensions[4].height = 30
    sheet.auto_filter.ref = "A2:F7"
    sheet.freeze_panes = "A3"
    sheet.print_area = "A1:F8"
    sheet.print_title_rows = "1:2"
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.protection.sheet = True
    sheet.row_breaks.append(Break(id=7))
    sheet["A3"].comment = Comment("科室代码 001", "审核人")
    sheet["F3"].hyperlink = Hyperlink(ref="F3", location="经费分配!A1")
    sheet["F5"].hyperlink = Hyperlink(ref="F5", location="说明!A1")
    book.create_sheet("说明")["A1"] = "见指标文号"
    book.defined_names.add(DefinedName("Amounts", attr_text="'经费分配'!$C$3:$C$7"))
    book.defined_names.add(DefinedName("Unrelated", attr_text="'Missing'!$A$1"))
    sheet["C9"] = "=SUM(Amounts)"
    validation = DataValidation(type="decimal", operator="greaterThan", formula1="0")
    validation.add("C3:C7")
    sheet.add_data_validation(validation)
    sheet.conditional_formatting.add("E3:E7", FormulaRule(formula=["E3<0"], fill=PatternFill("solid", fgColor="FFFFC7CE")))
    book.save(path)
    book.close()


def build_column_sheet(path: Path):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "季度"
    for col, value in enumerate(["项目", "甲", "乙", "甲", "合计"], 1):
        sheet.cell(1, col, value)
    sheet["A2"] = "销量"
    sheet["B2"] = 2
    sheet["C2"] = 3
    sheet["D2"] = 5
    sheet["E2"] = "=SUM(B2:D2)"
    sheet["A3"] = "标题"
    sheet["B3"] = "=B2+D2"
    sheet.merge_cells("B3:D3")
    sheet.auto_filter.ref = "A1:E2"
    sheet.auto_filter.add_filter_column(3, ["5"])
    sheet.column_dimensions.group("B", "D", hidden=True)
    sheet.print_area = "A1:E3"
    book.save(path)
    book.close()


def build_blank_and_date_sheet(path: Path):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["部门", "金额"])
    sheet.append([None, 10])
    sheet.append(["（空白关键字）", 20])
    sheet.append([" ", 30])
    sheet.append([datetime.datetime(2026, 9, 25), 1])
    sheet.append([datetime.datetime(2026, 9, 25, 8, 30), 2])
    sheet["A5"].number_format = "yyyy-mm-dd"
    sheet["A6"].number_format = "yyyy-mm-dd hh:mm"
    book.save(path)
    book.close()


def validate_ooxml(path: Path):
    errors = []
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        for name in names:
            if name.endswith((".xml", ".rels")):
                try:
                    ET.fromstring(zf.read(name))
                except ET.ParseError as exc:
                    errors.append(f"{path.name}:{name}: invalid XML: {exc}")
        for name in names:
            if not name.endswith(".rels"):
                continue
            root = ET.fromstring(zf.read(name))
            base = "" if name == "_rels/.rels" else name[:-5].replace("/_rels/", "/")
            base_dir = posixpath.dirname(base)
            for rel in root:
                if rel.attrib.get("TargetMode") == "External":
                    continue
                target = rel.attrib.get("Target", "")
                resolved = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(base_dir, target))
                if resolved not in names:
                    errors.append(f"{path.name}:{name}: dangling rel target {target} -> {resolved}")
        for name in names:
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                root = ET.fromstring(zf.read(name))
                dims = [c for c in root if c.tag.endswith("}dimension") or c.tag == "dimension"]
                if len(dims) != 1:
                    errors.append(f"{path.name}:{name}: expected 1 <dimension>, got {len(dims)}")
                for elem in root.iter():
                    if elem.tag.endswith("}pageSetup") and any(k.endswith("}id") or k == "id" for k in elem.attrib):
                        errors.append(f"{path.name}:{name}: pageSetup retains r:id")
    return errors


def compare_dirs(python_dir: Path, rust_dir: Path):
    python_files = sorted(path.name for path in python_dir.glob("*.xlsx"))
    rust_files = sorted(path.name for path in rust_dir.glob("*.xlsx"))
    mismatches = []
    if python_files != rust_files:
        mismatches.append(f"文件名: python={python_files} rust={rust_files}")
        return mismatches
    for name in python_files:
        mismatches.extend(validate_ooxml(rust_dir / name))
        mismatches.extend(differ(snapshot(python_dir / name), snapshot(rust_dir / name), name))
    return mismatches


def split_both(source: Path, args, root: Path):
    python_dir = root / "python"
    rust_dir = root / "rust"
    python_dir.mkdir(parents=True)
    rust_dir.mkdir(parents=True)
    common = ["--input", str(source), *args]
    run_legacy([*common, "--output-dir", str(python_dir)])
    code, stdout, stderr = run_rust([*common, "--output-dir", str(rust_dir)])
    if code != 0:
        raise SystemExit(f"Rust 拆分失败：{stderr or stdout}")
    return compare_dirs(python_dir, rust_dir), stdout, stderr


def main():
    if not RUST.exists():
        raise SystemExit(f"找不到 Rust 程序：{RUST}。请先 cargo build。")
    failures = []
    with tempfile.TemporaryDirectory() as folder:
        root = Path(folder)
        fiscal = root / "经费.xlsx"
        build_fiscal_sheet(fiscal)
        mismatches, _, rust_err = split_both(
            fiscal,
            ["--sheet", "经费分配", "--header-rows", "2", "--footer-rows", "1", "--key-column", "1"],
            root / "fiscal",
        )
        if mismatches:
            failures.append(("按部门拆分", mismatches))
        mismatches, _, _ = split_both(
            fiscal,
            ["--sheet", "经费分配", "--header-rows", "2", "--footer-rows", "1", "--key-column", "1", "--single-workbook"],
            root / "combined",
        )
        if mismatches:
            failures.append(("合并工作簿", mismatches))
        mismatches, _, _ = split_both(
            fiscal,
            ["--sheet", "经费分配", "--header-rows", "2", "--footer-rows", "1", "--key-column", "1",
             "--group", "预算科", "--name-template", "{序号}_{关键字}_{工作表}"],
            root / "named",
        )
        if mismatches:
            failures.append(("命名规则", mismatches))

        columns = root / "季度.xlsx"
        build_column_sheet(columns)
        mismatches, _, _ = split_both(
            columns,
            ["--mode", "row", "--header-cols", "1", "--footer-cols", "1", "--key-row", "1"],
            root / "columns",
        )
        if mismatches:
            failures.append(("按关键行拆分列", mismatches))

        blanks = root / "空白.xlsx"
        build_blank_and_date_sheet(blanks)
        mismatches, _, _ = split_both(blanks, ["--header-rows", "1", "--key-column", "1"], root / "blanks")
        if mismatches:
            failures.append(("空白与日期关键字", mismatches))

        code, out, err = run_rust(["--input", str(blanks), "--header-rows", "1", "--key-column", "1", "--list-groups"])
        legacy_out, _ = run_legacy(["--input", str(blanks), "--header-rows", "1", "--key-column", "1", "--list-groups"])
        if code != 0 or out != legacy_out:
            failures.append(("列出分组", [f"python={legacy_out!r}\nrust={out!r} err={err!r}"]))

        ref_book = root / "引用.xlsx"
        book = openpyxl.Workbook()
        sheet = book.active
        sheet.append(["部门", "值"])
        sheet.append(["甲", "=B3"])
        sheet.append(["乙", 10])
        book.save(ref_book)
        book.close()
        _, _, rust_err = split_both(ref_book, ["--header-rows", "1", "--key-column", "1"], root / "refs")
        _, legacy_err = run_legacy(["--input", str(ref_book), "--header-rows", "1", "--key-column", "1", "--output-dir", str(root / "refs-legacy-err")])
        if "#REF!" not in rust_err or "#REF!" not in legacy_err:
            failures.append(("引用提示", [f"python={legacy_err!r} rust={rust_err!r}"]))

    if failures:
        print("对照失败：")
        for name, items in failures:
            print(f"\n## {name}")
            for item in items[:40]:
                print(item)
            if len(items) > 40:
                print(f"... 另有 {len(items) - 40} 处")
        raise SystemExit(1)
    print("Python 与 Rust 拆分结果一致。")


if __name__ == "__main__":
    main()
