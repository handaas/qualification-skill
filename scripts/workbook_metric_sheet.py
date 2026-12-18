"""Add the indicators and their scope to the existing business workbook."""
from __future__ import annotations

from collections.abc import Callable, Iterable, Mapping
import json
from math import ceil
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
from unicodedata import east_asian_width

from openpyxl import load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# Keep the original metric keys in data.json. Only the workbook uses the display names.
_WORDING = json.loads((Path(__file__).resolve().parents[1] / "assets/workbook_wording.json").read_text(encoding="utf-8"))
SHEET_NAME = "指标口径"
WIDTHS = (32, 24, 88)
SCOPE_WORDING = (
    ("上游响应 total", "数据源披露的地区总数"),
    ("resultList 归纳的地区明细行数", "纳入本次分析的地区明细行数"),
    ("（recruitingCount）", ""),
    ("qualificationClasses 去重数", "同类资质合并后的类别数"),
    ("highTechIndustryList 去重领域数", "重复项合并后的高新技术领域数"),
    ("接口情感分类合计", "公开资讯按情感分类的统计合计"),
    ("上游近三月字段返回同值", "数据源披露的近三月招聘数与当前在招数相同"),
    ("当前响应实际返回记录数", "本次取得的公开记录数"),
    ("接口原始精度", "原始披露精度"),
    ("非上游原始比例", "按披露金额推算"),
    ("数据清洗", "记录核对"),
    ("清洗说明", "记录核对说明"),
    ("扩大分页采样范围", "扩大记录采集范围"),
)


def _copy(text: str, sanitize_scope_copy: Callable[[str], str]) -> str:
    result = sanitize_scope_copy(text)
    for original, replacement in SCOPE_WORDING:
        result = result.replace(original, replacement)
    return ILLEGAL_CHARACTERS_RE.sub("", result.replace("**", "")).strip()


def _rows(payload: Mapping[str, Any], sanitize_scope_copy: Callable[[str], str]):
    for metric in payload.get("metrics") or ():
        if not isinstance(metric, Mapping):
            continue
        key = str(metric.get("label") or "")
        label = _copy(_WORDING["labels"].get(key, key), sanitize_scope_copy)
        if not label:
            continue
        raw = metric.get("value")
        if type(raw) is int and abs(raw) < 10**15:
            value: str | int = raw
        elif isinstance(raw, (str, int, float)) and not isinstance(raw, bool):
            # Names, exact percentages and other source values are never narrative copy.
            value = ILLEGAL_CHARACTERS_RE.sub("", str(raw)) or "-"
        else:
            value = "-"
        hint = str(metric.get("hint") or "")
        for phrase, wording in _WORDING["hints"].items():
            hint = hint.replace(phrase, wording)
        yield label, value, _copy(hint, sanitize_scope_copy)


def _row_height(values: Iterable[Any]) -> float:
    lines = 1
    for value, width in zip(values, WIDTHS):
        wraps = sum(
            max(1, ceil(sum(2 if east_asian_width(ch) in ("W", "F") else 1 for ch in line) / (width - 5)))
            for line in str(value).split("\n")
        )
        lines = max(lines, wraps)
    return min(390, max(22, 16 * lines + 6))


def _write_sheet(workbook, rows: list[tuple[str, str | int, str]]) -> None:
    sheet = workbook.create_sheet(SHEET_NAME)
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "1:3"
    sheet.freeze_panes = "A4"
    sheet.merge_cells("A1:C1")
    sheet["A1"] = SHEET_NAME
    sheet["A1"].font = Font(name="Microsoft YaHei", size=15, color="0F3A6E", bold=True)
    sheet["A1"].alignment = Alignment(vertical="center")
    sheet.row_dimensions[1].height = 29
    for column, (heading, width) in enumerate(zip(("指标", "数值或结果", "统计范围与说明"), WIDTHS), 1):
        sheet.column_dimensions[get_column_letter(column)].width = width
        cell = sheet.cell(3, column, heading)
        cell.font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0F3A6E")
        cell.alignment = Alignment(vertical="center")
    sheet.row_dimensions[3].height = 22
    for row_index, values in enumerate(rows, 4):
        for column, value in enumerate(values, 1):
            cell = sheet.cell(row_index, column, value)
            if isinstance(value, str):
                cell.data_type = "s"
            cell.font = Font(name="Microsoft YaHei", size=10, bold=column == 2, color="1E293B")
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if row_index % 2 == 1:
                cell.fill = PatternFill("solid", fgColor="F4F8FD")
        sheet.row_dimensions[row_index].height = _row_height(values)
    sheet.auto_filter.ref = f"A3:C{sheet.max_row}"
    sheet.print_area = f"A1:C{sheet.max_row}"


def add_workbook_metrics(
    deliverables: Iterable[Mapping[str, str]],
    payload: Mapping[str, Any],
    *,
    sanitize_scope_copy: Callable[[str], str],
) -> None:
    """Retain reported units and precision beside the original business sheets."""
    rows = list(_rows(payload, sanitize_scope_copy))
    if not rows:
        return
    for item in deliverables:
        path = Path(item["path"])
        if path.suffix.lower() != ".xlsx":
            continue
        workbook = load_workbook(path)
        try:
            if SHEET_NAME in workbook.sheetnames:
                continue
            _write_sheet(workbook, rows)
            with TemporaryDirectory(prefix=".metric-sheet-", dir=path.parent) as directory:
                updated = Path(directory) / path.name
                workbook.save(updated)
                updated.replace(path)
        finally:
            workbook.close()
