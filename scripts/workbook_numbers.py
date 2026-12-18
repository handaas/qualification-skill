"""Store unambiguous workbook measurements as Excel values with their original units."""

from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal, InvalidOperation

from openpyxl.cell.cell import Cell
from openpyxl.styles.numbers import is_date_format
from openpyxl.workbook.workbook import Workbook

_NUMBER = r"(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(?:\.[0-9]+)?"
_CURRENCY = (
    r"人民币|港币|港元|美元|欧元|日元|日圆|英镑|澳元|加元|新加坡元|新币|韩元|新台币|"
    r"台币|瑞郎|瑞士法郎|卢布|泰铢|越南盾|CNY|RMB|USD|HKD|EUR|GBP|JPY|AUD|CAD|SGD|"
    r"KRW|TWD|CHF|INR|RUB|THB|VND|[¥￥$€£]"
)
_SCALE = r"十亿|千万|百万|十万|万亿|千|万|亿|百"
_QUANTITY = (
    r"平方米|立方米|平方公里|平方千米|毫升|毫克|千克|公斤|千米|厘米|毫米|公里|平米|"
    r"公顷|亩|吨|克|升|米|小时|分钟|秒|条|件|家|人|名|个|次|项|张|篇|本|组|册|笔|所|间|"
    r"套|台|辆|箱|部|批次|批|日|天|个月|月|年|周|页|门店|岗|省|市|国|类|层|倍|分|单|人次|"
    r"kWh|MWh|Wh|GB|MB|TB|kg|km|cm|mm|m²|m³"
)
_UNIT = (
    rf"(?:(?:{_SCALE})?\s*(?:元|{_CURRENCY})|{_SCALE}|{_QUANTITY})"
    rf"(?:\s*/\s*(?:{_QUANTITY})){{0,2}}"
)
_PERCENT_TEXT = re.compile(
    rf"(?P<prefix>约\s*)?(?P<sign>[+\-−])?(?P<number>{_NUMBER})"
    r"\s*[%％](?P<note>\s*[（(](?:推算|估算|约值)[）)])?"
)
_MEASURE_TEXT = re.compile(
    rf"(?P<approx>约\s*)?(?P<leading_sign>[+\-−])?(?P<currency>(?:{_CURRENCY})\s*)?"
    rf"(?P<sign>[+\-−])?(?P<number>{_NUMBER})(?P<exponent>[Ee][+\-]?[0-9]{{1,3}})?"
    rf"(?P<unit>\s*(?:{_UNIT}))?"
)
_DATE_TEXT = re.compile(
    r"(?P<year>[0-9]{4})(?P<first>[-/.年])(?P<month>[0-9]{1,2})"
    r"(?P<second>[-/.月])(?P<day>[0-9]{1,2})(?P<day_mark>日)?"
    r"(?:(?P<space>[ T])(?P<hour>[0-9]{1,2}):(?P<minute>[0-9]{2})"
    r"(?::(?P<second_time>[0-9]{2})(?:\.(?P<ms>[0-9]{1,3}))?)?)?"
)
_NUMERIC_START = re.compile(r"^[+\-−]?[0-9][0-9,.]*(?:\s|[%％]|$)")
_PERCENT_HEADER = re.compile(r"[（(]\s*(?:约\s*)?[%％]\s*[）)]$|^百分比$|(?:单位[：:]\s*)[%％]$")
_IDENT_FIELD = re.compile(
    r"代码|编码|编号|号码|证号|注册号|申请号|公告号|公开号|公开.?号|文号|专利号|案号|"
    r"账号|帐号|证件号|税号|序列号|流水号|订单号|区号|邮编|电话|手机|传真|热线|邮箱|"
    r"地址|证书.?号|信用码|证照号|统一社会信用|(?:^|[ /])ID(?:$|[ /])|ID$|\b(?:HS|IPC|CPC|DOI|ISBN|UPC|EAN)\b",
    re.IGNORECASE,
)
_LABEL_FIELD = re.compile(
    r"名称|标题|全称|标的物|事项|内容|标签|代码|编码|编号|记录号|日期|年月|年度|年份|时间|"
    r"维度|所在|期限|区域|地区|国家|分类|类别|类型|状态|等级|序号|排名|单位|部门|来源|"
    r"主要|备注|提示|简述|说明|指标|比例|占比|金额|资本|价格|薪资|评分|数值|数量|结果|天数|"
    r"累计|合计|份额|行业|职位|采购商|采购方|供应商|企业数|家数|次数|条数|人数|岗位数|"
    r"省份|比例|金额|Amount|Price|Quantity|Count|Year|Percent|Date|Code|Name|ID"
)
_QUANT_FIELD = re.compile(
    r"数量|资产|金额|价格|流量|资本|采购额|规模|人数|条数|次数|家数|件数|评分|工资|薪资|"
    r"数量级|数值|合计|总量|总数|总计|记录数|企业数|岗位数|发布数|动态数|计数|次数|"
    r"(?:对外)?投资额|出口额|进口额|营收|营业额|销售额|预算|用量|余额|支出|采购量|订单量|发票额|"
    r"(?i:amount|price|quantity|count|total|revenue|cost|salary|weight|volume|value)"
)
_NO_GROUP_FIELD = re.compile(r"(?:年|年度|年份)$|序号|排名|层级|评分|比例|占比|百分点|(?i:year|rank|score|ratio|percent)")
_TEXT_FIELD = re.compile(r"(?:企业|主体|公司|客户|机构|品牌|采购商|供应商|品类|商品|证书|展会|园区|工厂|公告|项目|标项|楼宇|地址|港口)?(?:名[称单]|全称|标题)$")
_GROUPABLE_FORMAT = re.compile(r"0(?:\.[0#]+)?$")
_BARE_UNKNOWN_ID = re.compile(r"[0-9]{5,}")
_DURATION_FIELD = re.compile(r"剩余天数|距(?:离)?(?:到期|应缴).*天数")
_DURATION_TEXT = re.compile(r"(已逾期|剩余)\s*([0-9]{1,7})\s*天")
_EXPLICIT_CURRENCY = re.compile(_CURRENCY)
_FORMAT_LITERAL = re.compile(r'"[^"]*"|\\.|_.|\*.')


def _date_value(text: str) -> tuple[date | datetime, str] | None:
    match = _DATE_TEXT.fullmatch(text)
    if not match:
        return None
    year, first, month, second, day, day_mark, space, hour, minute, seconds, millis = match.groups()
    chinese = first == "年"
    if (chinese and (second != "月" or not day_mark)) or (not chinese and (first != second or day_mark)):
        return None
    if int(year) < 1900:
        return None
    pattern = f"yyyy{_literal(first)}{'m' * len(month)}{_literal(second)}{'d' * len(day)}{_literal(day_mark)}"
    try:
        if hour is None:
            return date(int(year), int(month), int(day)), pattern
        pattern += f"{_literal(space)}{'h' * len(hour)}:mm"
        if seconds is not None:
            pattern += ":ss"
        if millis is not None:
            pattern += "." + "0" * len(millis)
        return datetime(
            int(year), int(month), int(day), int(hour), int(minute), int(seconds or 0),
            int((millis or "").ljust(6, "0")),
        ), pattern
    except ValueError:
        return None


def _literal(text: str | None) -> str:
    return f'"{text}"' if text else ""


def _decimal_value(number: str, sign: str = "", exponent: str = "") -> Decimal | None:
    digits = number.replace(",", "")
    integer = digits.partition(".")[0]
    if len(integer) > 1 and integer.startswith("0"):
        return None
    try:
        value = Decimal(("-" if sign in ("-", "−") else "") + digits + exponent)
    except InvalidOperation:
        return None
    if len(value.as_tuple().digits) > 15 or len(number) > 200 or (value.is_zero() and value.is_signed()):
        return None
    if value and not -307 <= value.adjusted() <= 307:
        return None
    return value


def _excel_number(value: Decimal) -> int | float:
    return int(value) if value == value.to_integral_value() and value.adjusted() < 15 else float(value)


def _decimal_pattern(number: str) -> str:
    fraction = number.partition(".")[2]
    return ("#,##0" if "," in number else "0") + ("." + "0" * len(fraction) if fraction else "")


def _signed_pattern(pattern: str, sign: str, prefix: str = "", suffix: str = "", *, leading_sign: bool = False) -> str:
    normal = _literal(prefix) + pattern + _literal(suffix)
    if not sign:
        return normal
    if sign == "+":
        label = _literal(sign + prefix) if leading_sign else _literal(prefix + sign)
        return label + pattern + _literal(suffix)
    label = _literal(sign + prefix) if leading_sign else _literal(prefix + sign)
    return normal + ";" + label + pattern + _literal(suffix)


def _assign_percent(cell: Cell, number: str, sign: str = "", prefix: str = "", note: str = "") -> None:
    value = _decimal_value(number, sign)
    if value is None or (value and value.adjusted() < -305):
        return
    cell.value = _excel_number(value.scaleb(-2))
    cell.number_format = _signed_pattern(_decimal_pattern(number) + "%", sign, prefix, note)


def _field_name(value: object) -> bool:
    return isinstance(value, str) and len(value.strip()) <= 32 and bool(
        _LABEL_FIELD.search(value) or _IDENT_FIELD.search(value) or _PERCENT_HEADER.search(value)
    )


def _headers(row: tuple[Cell, ...], *, first: bool) -> dict[int, str] | None:
    cells = [cell for cell in row if cell.value not in (None, "", "-", "—")]
    if len(cells) < 2 or any(
        not isinstance(cell.value, str) or cell.data_type == "f" or _NUMERIC_START.match(cell.value)
        for cell in cells
    ):
        return None
    if all(cell.font.bold and cell.fill.patternType == "solid" for cell in cells):
        return {cell.column: cell.value.strip() for cell in cells}
    if first and all(_field_name(cell.value) for cell in cells):
        return {cell.column: cell.value.strip() for cell in cells}
    return None


def _groupable(field: str) -> bool:
    return bool(_QUANT_FIELD.search(field)) and not _NO_GROUP_FIELD.search(field)


def _protected(field: str) -> bool:
    return bool(_TEXT_FIELD.fullmatch(field) or (_IDENT_FIELD.search(field) and not _QUANT_FIELD.search(field)))


def _native_grouping(cell: Cell, field: str, current_format: str) -> None:
    if abs(cell.value) < 1000 or not _groupable(field):
        return
    if cell.number_format == "General":
        number = str(cell.value)
        if "e" not in number.lower():
            cell.number_format = "#,##" + _decimal_pattern(number).removeprefix("#,##")
    elif _GROUPABLE_FORMAT.fullmatch(current_format) and cell.number_format == current_format:
        cell.number_format = "#,##" + current_format


def _format_cell(cell: Cell, field: str, *, percent_points: bool) -> None:
    value = cell.value
    if cell.data_type in ("f", "e", "b") or value is None or cell.number_format == "@":
        return
    current_format = _FORMAT_LITERAL.sub("", cell.number_format)
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if percent_points and "%" not in current_format and not is_date_format(cell.number_format):
            number = str(value)
            if _MEASURE_TEXT.fullmatch(number) and "e" not in number.lower():
                decimals = re.search(r"\.([0#]+)", current_format)
                if decimals:
                    source_decimals = len(number.partition(".")[2])
                    number = f"{Decimal(number):.{max(source_decimals, len(decimals[1]))}f}"
                # These are already Excel numbers, distinct from the raw source
                # strings beside them. Only rescale when XLSX can round-trip.
                scaled = Decimal(number).scaleb(-2)
                serialized = format(float(scaled), ".16g")
                if scaled.is_finite() and Decimal(str(float(serialized))) == scaled:
                    cell.value = _excel_number(scaled)
                    cell.number_format = _decimal_pattern(number.lstrip("-")) + "%"
        elif "%" not in current_format and not is_date_format(cell.number_format):
            _native_grouping(cell, field, current_format)
        return
    if not isinstance(value, str):
        return
    text = value.strip()
    if _DURATION_FIELD.search(field) and (duration := _DURATION_TEXT.fullmatch(text)):
        days = int(duration[2])
        cell.value = -days if duration[1] == "已逾期" else days
        cell.number_format = '"剩余 "0" 天";"已逾期 "0" 天";"剩余 "0" 天"'
        return
    date_value = _date_value(text)
    if date_value:
        cell.value, cell.number_format = date_value
        return
    if percent := _PERCENT_TEXT.fullmatch(text):
        _assign_percent(cell, percent["number"], percent["sign"] or "", percent["prefix"] or "", percent["note"] or "")
        return
    match = _MEASURE_TEXT.fullmatch(text)
    if not match or (match["sign"] and match["leading_sign"]):
        return
    approx, leading_sign, currency, sign, number, exponent, unit = (part or "" for part in match.groups())
    sign = leading_sign or sign
    if currency and _EXPLICIT_CURRENCY.search(unit):
        return
    if not (currency or unit or exponent or approx or percent_points) and not _QUANT_FIELD.search(field):
        if _BARE_UNKNOWN_ID.fullmatch(number):
            return
    if percent_points and not (currency or unit or exponent) and "%" not in current_format:
        _assign_percent(cell, number, sign, approx)
        return
    parsed = _decimal_value(number, sign, exponent)
    if parsed is None:
        return
    if exponent and (currency or unit or "," in number or ("." not in number and exponent[1] not in "+-")):
        return
    cell.value = _excel_number(parsed)
    if not (currency or unit or approx or exponent or sign == "+") and cell.number_format != "General":
        _native_grouping(cell, field, current_format)
        return
    pattern = _decimal_pattern(number)
    if abs(parsed) >= 1000 and not exponent and (
        currency or (unit and unit.strip() != "年") or _groupable(field)
    ) and "," not in number:
        pattern = "#,##" + pattern
    if exponent:
        exponent_digits = exponent[1:].lstrip("+-")
        pattern += ("E-" if exponent[1] == "-" else "E+") + "0" * len(exponent_digits)
    cell.number_format = _signed_pattern(pattern, sign, approx + currency, unit, leading_sign=bool(leading_sign and not approx))


def _mixed_columns(rows, fields: dict[int, str]) -> set[int]:
    """Do not let Excel compare yuan with dollars, or ten thousands with millions."""
    mixed = set()
    for column, title in fields.items():
        if not re.search(r"金额|资本|出资|报价|单价|价格|数量|用量|规模|合同额|采购额|中标额|销售额|交易额|投资额|出口额|进口额|营收|采购量|采购规模|成交额", title):
            continue
        units = set()
        for row in rows:
            value = row[column-1].value
            match = _MEASURE_TEXT.fullmatch(value.strip()) if isinstance(value, str) else None
            if match and (match["currency"] or match["unit"]):
                units.add(re.sub(r"\s+", "", (match["currency"] or "") + (match["unit"] or "")))
            if len(units) > 1:
                mixed.add(column)
                break
    return mixed


def format_workbook_numbers(workbook: Workbook) -> None:
    """Type dates and simple measurements without changing their displayed precision."""
    for sheet in workbook.worksheets:
        fields = {}
        rows = list(sheet.rows)
        tables: dict[int, dict[int, str]] = {}
        for index, row in enumerate(rows):
            if headings := _headers(row, first=not tables):
                tables[index] = headings
        stops = dict(zip(tables, [*list(tables)[1:], len(rows)]))
        mixed = set()
        bidding_share_column = None
        for index, row in enumerate(rows):
            if index in tables:
                fields = tables[index]
                mixed = _mixed_columns(rows[index+1:stops[index]], fields)
                bidding_share_column = next((
                    column for column, name in fields.items()
                    if sheet.title == "采购方、标的及地区"
                    and name == "占比"
                    and [fields.get(column + offset) for offset in (-2, -1, 1)] == ["维度名称", "数量", "分类"]
                ), None)
                continue
            for i, cell in enumerate(row):
                if not isinstance(cell, Cell) or cell.column in mixed:
                    continue
                field = fields.get(cell.column, "")
                label = row[i - 1].value if i else None
                if isinstance(label, str) and _field_name(label) and not re.search(r"日期|时间|有效期|交易日", field):
                    if _protected(label):
                        continue
                    if _QUANT_FIELD.search(label):
                        field = label
                if _protected(field):
                    continue
                percent_points = bool(_PERCENT_HEADER.search(field)) or cell.column == bidding_share_column
                _format_cell(cell, field, percent_points=percent_points)
