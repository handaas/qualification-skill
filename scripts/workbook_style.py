"""Apply the local business layout after the workbook and its metric sheet are complete."""
from __future__ import annotations

from functools import lru_cache
import json
from math import ceil
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from unicodedata import east_asian_width

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as letter
from openpyxl.worksheet.page import PageMargins

from workbook_numbers import format_workbook_numbers


def select_design(sheet_names, bundle):
    """Only distinguish a group or an active record when the source identifies it."""
    profiles = json.loads((Path(__file__).resolve().parents[1] / "assets/workbook_design.json").read_text(encoding="utf-8"))
    core = bundle.get("core_analysis") or {}
    features = {"subsidiary_aggregation": bool(core.get("subsidiary_aggregation"))}
    features["current_dishonesty"] = any(
        r.get("风险维度") == "失信被执行人" and re.match(r"^[1-9]\d*", str(r.get("当前存续/近12月", "")))
        for r in core.get("fp_risk_dims") or [] if isinstance(r, dict)
    )
    return next(p for p in profiles if ("sheet" not in p and "feature" not in p)
                or p.get("sheet") in sheet_names or features.get(p.get("feature")))


def _tint(rgb, amount):
    return "".join(f"{round(255 + (int(rgb[i:i+2], 16) - 255) * amount):02X}" for i in (0, 2, 4))


def _width(text):
    return sum(2 if east_asian_width(c) in "FW" else 1 for c in text)


def _matches(title, labels):
    return any(label in title for label in labels)


def _row_role(cells):
    if not cells:
        return "space"
    first = cells[0]
    if len(cells) > 1:
        # Both legacy renderers mark their heading rows in white type on dark fill.
        if all(c.font.bold and c.fill.patternType == "solid" and c.fill.fgColor.type == "rgb"
               and max(bytes.fromhex(c.fill.fgColor.rgb[-6:])) < 190 for c in cells):
            return "header"
        if str(first.value).startswith(("合计", "总计")) and any(c.data_type == "f" for c in cells):
            return "total"
        if all(re.match(r"^[一二三四五六七八九十]+、", str(c.value)) for c in cells):
            return "section"
    elif first.column == 1:
        if first.row == 1:
            return "title"
        if first.row == 2 or (first.row <= 4 and not first.font.bold):
            return "note"
        if first.font.bold and isinstance(first.value, str) and len(first.value) <= 80:
            return "section"
    return "data"


def _numeric_width(cell):
    if cell.is_date:
        return 24 if "h" in cell.number_format.lower() else 16
    if cell.data_type == "f":
        return 18
    number = cell.value
    if cell.data_type != "n" or number is None:
        return 0
    mask = cell.number_format.split(";")[0]
    fraction = re.search(r"\.(0+)", mask)
    places = len(fraction[1]) if fraction else len(str(number).partition(".")[2])
    literals = sum(_width(t) for t in re.findall('"([^"]*)"', mask))
    digits = len(f"{abs(number) * (100 if '%' in mask else 1):,.0f}")
    return max(12, digits + places + literals + 7)


def _measure(ws, rows, roles, widths, spans):
    # Small tables need room for explanations. Large tables keep identifiers in view.
    narrow = ws.max_column <= 4
    for col, cells in enumerate(zip(*rows), 1):
        dimension = ws.column_dimensions[letter(col)]
        original = dimension.width
        body = []
        minimum = 10
        for c, role in zip(cells, roles):
            if c.value is None or (c.row, col) in spans or role in ("title", "note", "section"):
                continue
            if role == "header":
                minimum = max(minimum, min(20, _width(str(c.value)) + 6))
            elif required := _numeric_width(c):
                minimum = max(minimum, required)
            else:
                body.append(max(map(_width, str(c.value).split("\n"))))
        if col <= len(widths):
            width = widths[col-1]
        else:
            typical = sorted(body)[int(.85 * len(body))] if body else 0
            limit = 76 if narrow else 49
            width = min(limit, max(min(original, 64 if narrow else 39), typical + 5))
            if not narrow and max(body, default=0) < 18 and original > 26:
                width = 23
        # Excel caps row height at 409 points. Give unusually long licence text
        # enough room to wrap even when only one entry is much longer than usual.
        dimension.width = max(minimum, width, min(125, ceil(max(body, default=0) / 21) + 6))
    if not widths and narrow:
        total = sum(ws.column_dimensions[letter(c)].width for c in range(1, ws.max_column+1))
        if total < 108:
            ws.column_dimensions[letter(min(2, ws.max_column))].width += 108 - total
    return [ws.column_dimensions[letter(c)].width for c in range(1, ws.max_column+1)]


def _usable_range(ws, rows, roles, headers):
    """Never sort a narrative, multiple tables or a merged block as one data set."""
    if len(headers) != 1:
        return
    start = headers[0]
    labels = rows[start-1]
    if not all(c.value is not None for c in labels) or any(r.min_row >= start for r in ws.merged_cells.ranges):
        return
    end = len(rows) - int(roles[-1] == "total")
    if end - start < 5 or any(r != "data" for r in roles[start:end]):
        return
    if not ws.auto_filter.ref:
        ws.auto_filter.ref = f"A{start}:{letter(len(labels))}{end}"
    ws.print_title_rows = f"{start}:{start}"


def _bars(ws, rows, roles, headers, profile):
    for start in headers:
        end = start
        while end < len(roles) and roles[end] == "data":
            end += 1
        if end - start < 3:
            continue
        for label in rows[start-1]:
            if not label.value or not _matches(str(label.value), profile["bars"]):
                continue
            cells = [r[label.column-1] for r in rows[start:end] if r[label.column-1].value not in (None, "-")]
            if len(cells) < 3 or any(c.data_type != "n" or c.value < 0 for c in cells):
                continue
            percent = all("%" in c.number_format for c in cells)
            if not percent and len({re.sub(r"[#,0.]", "", c.number_format) for c in cells}) > 1:
                continue
            if not any(c.value for c in cells) or (percent and max(c.value for c in cells) > 1):
                continue
            col = label.column_letter
            rule = DataBarRule(start_type="num", start_value=0, end_type="num" if percent else "max",
                               end_value=1 if percent else None, color="FF" + _tint(profile["accent"], .32),
                               showValue=True, minLength=0, maxLength=100)
            ws.conditional_formatting.add(f"{col}{start+1}:{col}{end}", rule)


@lru_cache(maxsize=512)
def _paint(fg, bg, size, bold, align, rule="", line="", wrap=True):
    edge = Side(style="thin", color=line) if line else Side()
    return (
        Font(name="Microsoft YaHei", size=size, color="FF"+fg, bold=bold),
        PatternFill("solid", fgColor="FF"+bg) if bg else PatternFill(),
        Alignment(horizontal=align, vertical="center", wrap_text=wrap, indent=int(align != "center")),
        Border(top=edge if rule == "top" else None, bottom=edge if rule == "bottom" else None),
    )


def _put(cell, *style):
    cell.font, cell.fill, cell.alignment, cell.border = _paint(*style)


def _extend_notes(ws, rows, roles):
    """Let the last narrative column use the empty space under a wide comparison."""
    if ws.max_column < 4 or ws.auto_filter.ref or ws.data_validations.dataValidation:
        return
    inside = False
    for index, (row, role) in enumerate(zip(rows, roles), 1):
        if role == "header":
            inside = row[1].value in ("主要差异", "主要发现") and row[2].value in (
                "依据与建议", "依据及建议", "数据与说明", "对比依据", "统计说明")
        elif role != "data":
            inside = False
        if (inside and all(c.data_type == "s" and c.value for c in row[:3])
                and not any(c.value is not None or c.comment or c.hyperlink for c in row[3:])
                and not any(r.min_row <= index <= r.max_row for r in ws.merged_cells.ranges)):
            ws.merge_cells(start_row=index, end_row=index, start_column=3, end_column=ws.max_column)


def _layout(ws, profile, first):
    ink, accent, layout = profile["ink"], profile["accent"], profile["layout"]
    light = _tint(accent, .10)
    mist = _tint(ink, .035)
    rows = list(ws.rows)
    roles = [_row_role([c for c in row if c.value is not None]) for row in rows]
    headers = [n for n, role in enumerate(roles, 1) if role == "header"]
    if not rows:
        return
    if first:
        _extend_notes(ws, rows, roles)
        rows = list(ws.rows)
    spans = {(r.min_row, r.min_col): r.max_col for r in ws.merged_cells.ranges}
    widths = profile["overview"] if first else [31, 32, 70] if ws.title == "指标口径" else []
    widths = _measure(ws, rows, roles, widths, spans)
    entry_ranges = [region for dv in ws.data_validations.dataValidation for region in dv.sqref.ranges]
    _usable_range(ws, rows, roles, headers)
    if not ws.freeze_panes and headers and headers[0] <= 7:
        ws.freeze_panes = ("B" if len(widths) >= 7 and widths[0] < 44 else "A") + str(headers[0] + 1)
    _bars(ws, rows, roles, headers, profile)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 95 if sum(widths) <= 165 else 85
    is_reference = any(part in ws.title for part in ("口径", "术语", "统计说明"))
    ws.sheet_properties.tabColor = "FF" + (ink if first else "8795A2" if is_reference else accent)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3 if sum(widths) > 200 else ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_setup.scale = None
    ws.page_margins = PageMargins(left=.3, right=.3, top=.45, bottom=.5, header=.18, footer=.2)
    ws.oddFooter.left.text = "&A"
    ws.oddFooter.right.text = "&P / &N"

    titles = [""] * len(widths)
    base = 0
    for index, (row, role) in enumerate(zip(rows, roles), 1):
        if role == "space":
            ws.row_dimensions[index].height = 9
            continue
        if role == "header":
            titles = [str(c.value or "") for c in row]
            base = index
        height = {"title": 48 if first else 39, "note": 27, "header": 32,
                  "section": 32, "total": 34}.get(role, 31 if first else 26)
        for j, cell in enumerate(row):
            if cell.value is None and (role != "data" or (index, j+1) in spans or not titles[j]):
                continue
            if isinstance(cell, MergedCell):
                continue
            value, key = cell.value, titles[j]
            text = str(value) if value is not None else ""
            number = value is not None and cell.data_type in ("n", "f", "d")
            focused = _matches(key, profile["focus"])
            size = 10
            if role == "title":
                strong = layout in {"register", "review", "directory"}
                size = (18 if first else 15) if layout != "compare" else (17 if first else 14)
                _put(cell, "FFFFFF" if strong else ink, ink if strong else light if layout == "calendar" else "",
                     size, True, "left", "bottom", accent)
            elif role == "note":
                _put(cell, "485E6D", light if layout == "review" else mist, 10, False, "left")
            elif role == "section":
                size = 12
                _put(cell, accent, "", size, True, "left", "", "", False)
            elif role == "header":
                soft = layout in {"analysis", "calendar", "directory"} and not focused
                _put(cell, ink if soft else "FFFFFF", light if soft else accent if focused else ink,
                     10, True, "left" if widths[j] >= 27 else "center")
            elif role == "total":
                _put(cell, ink, light, 11, True, "right" if number else "left", "top", accent)
            else:
                entry = any(r.min_row <= index <= r.max_row and r.min_col <= j+1 <= r.max_col for r in entry_ranges)
                entry |= key in {"走访备注", "推进备注", "阶段反馈", "对接销售", "续证说明", "跟进备注"} and not text
                missing = text in ("-", "—")
                main = first and len(widths) <= 6 and (j == 0 or key == "项目")
                metric = (first or ws.title == "指标口径") and number and (len(widths) <= 6 or focused)
                time_column = layout == "calendar" and focused and (cell.is_date or "天数" in key or "展期" in key)
                emphasized = (focused or metric or time_column) and not missing
                bold = not missing and (main or metric or (emphasized and len(text) <= 22) or (
                    layout in {"directory", "compare"} and j == 0 and len(text) <= 30))
                size = 11 if metric or (time_column and not missing) else 10
                color = "72818C" if missing else accent if emphasized else ink if bold else "253746"
                bg = mist if (index-base) % 2 == 0 else "FFFFFF"
                if time_column or (layout == "compare" and j == 0) or (layout == "review" and focused):
                    bg = light
                if entry:
                    bg, color = "FCF5E5", "674617"
                if cell.hyperlink:
                    color = "16669A"
                align = "right" if number or re.fullmatch(r"[+-]?[0-9.]+%", text) else (
                    "center" if missing or key in {"序", "序号", "层级", "#"} else "left")
                _put(cell, color, bg, size, bold, align, "bottom" if entry else "", "E9D5A7" if entry else "")
            if not number and text:
                stop = spans.get((index, j+1), j+1)
                if role == "section" and j == 0 and not any(c.value is not None for c in row[1:]):
                    stop = len(widths)
                space = sum(widths[j:stop]) - (7 if role == "header" and ws.auto_filter.ref else 5)
                lines = sum(max(1, ceil(_width(part) * size / 10 / max(5, space))) for part in text.split("\n"))
                height = max(height, ceil(lines * size * 1.55 + 10))
        ws.row_dimensions[index].height = min(405, height)


def style_deliverables(deliverables, bundle):
    for item in deliverables:
        path = Path(item["path"])
        if path.suffix.lower() != ".xlsx":
            continue
        workbook = load_workbook(path)
        try:
            profile = select_design(workbook.sheetnames, bundle)
            format_workbook_numbers(workbook)
            for index, sheet in enumerate(workbook):
                _layout(sheet, profile, index == 0)
            with TemporaryDirectory(prefix=".layout-", dir=path.parent) as directory:
                updated = Path(directory) / path.name
                workbook.save(updated)
                updated.replace(path)
        finally:
            workbook.close()
