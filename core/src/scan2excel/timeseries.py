# -*- coding: utf-8 -*-
"""时序归集校验（移植 ref-VBA_A1402_CHECK 的 PBCManual 国库/会计链路）。

输入：多份 `YYYY.MM 地区名.xls` 指标表（Sheet0，5 列：指标代码/指标名称/
行序号/余额/上期－余额）+ 一本时序工作簿（每地区一 sheet，行=指标，列=月份）。
行为：归集进时序 → 总分校验（市级 vs Σ县区）→ 不应有数校验 →
时序表内写「校验结果」（13 列）。
全部规则读 config.xlsx：归集配置/地区规则/白名单/补录映射 四 sheet。

运算在内存快照完成，默认快速重建，也可用 openpyxl 保留原簿格式。
"""
from __future__ import annotations

import math
import os
import re
from contextlib import contextmanager
from tempfile import TemporaryDirectory
from xml.sax.saxutils import escape
from zipfile import ZipFile
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from graphlib import CycleError, TopologicalSorter
from hashlib import sha256
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from .fast_excel import TIMESERIES_CHANGE_FILL, FastWorkbook, FastWorksheet, read_workbook

# ---------------------------------------------------------------- 配色（VBA 同款 RGB）
_RESULT_HEADERS = ["月份", "区域/来源", "指标代码", "指标名称", "异常说明",
                   "当前值1", "调整前值2", "地区合计值3", "差异(1-2)", "差异(1-3)",
                   "业务类型", "源文件名称", "处理时间"]


def _num(v: Any) -> float:
    """VBA Val 口径：空/None/错误 → 0；字符串取前导数字。"""
    if v is None or isinstance(v, str) and not v.strip():
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        text = str(v).strip().replace(",", "").replace("，", "")
        text = re.sub(r"[\s\u00a0\u3000]+", "", text)
        try:
            return float(text)
        except (TypeError, ValueError):
            m = re.match(r"[-+]?\d*\.?\d+", text)
        return float(m.group(0)) if m else 0.0


def _cell_text(value: Any) -> str:
    """Convert integral Excel numeric identifiers to stable text."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _code_text(value: Any) -> str:
    """指标代码归一：数值 11600、"11600.0"（数值格被文本化）都收敛成 "11600"。

    配置表里的代码用户可能设成数值格式，python-calamine 读出来是 11600.0，
    直接 str() 得 "11600.0"，与时序表里的 "11600" 永远匹配不上（白名单失效、
    补录映射错位都是这个原因）。"""
    text = _cell_text(value)
    if re.fullmatch(r"[-+]?\d+\.0+", text):
        return text.split(".")[0]
    return text


# ---------------------------------------------------------------- 配置读取
def load_config(config_xlsx: Path) -> Dict[str, Any]:
    """读 config.xlsx 的 归集配置/地区规则/白名单/补录映射 四 sheet，缺省值兜底。"""
    cfg: Dict[str, Any] = {
        "value_col": "余额",
        "tolerance": 0.01,
        "month_fmt": "YYYY.MM",
        "base_region": "惠州市",
        "backfill_parents": "11364;11001;11628;11371",
        "regions": [
            {"name": "惠州市", "kw": "惠州市", "role": "base", "no_data": False},
            {"name": "市本部", "kw": "市本部", "role": "member", "no_data": False},
            {"name": "惠东县", "kw": "惠东", "role": "member", "no_data": False},
            {"name": "惠阳区", "kw": "惠阳", "role": "member", "no_data": True},
            {"name": "博罗县", "kw": "博罗", "role": "member", "no_data": True},
            {"name": "龙门县", "kw": "龙门", "role": "member", "no_data": True},
        ],
        "backfill_regions": ["惠州市"],
        "backfill_map": [("11367", "512", 7), ("11368", "513", 7), ("11369", "514", 7),
                         ("11370", "515", 7), ("11631", "502", 8)],
        "whitelist": {"国库": set(), "会计": set()},
        "carryover_whitelist": {"国库": set(), "会计": set()},
    }
    if not Path(config_xlsx).is_file():
        return cfg
    wb = read_workbook(config_xlsx)
    try:
        if "归集配置" in wb.sheetnames:
            ws = wb["归集配置"]
            kvmap = {"取数列": "value_col", "容差": "tolerance", "市级基准": "base_region",
                     "月份格式": "month_fmt", "补录父项": "backfill_parents",
                     "补录地区": "backfill_regions"}
            for r in range(2, ws.max_row + 1):
                k = str(ws.cell(r, 1).value or "").strip()
                v = ws.cell(r, 2).value
                if k in kvmap and v not in (None, ""):
                    cfg[kvmap[k]] = v
            try:
                cfg["tolerance"] = float(cfg["tolerance"])
            except (TypeError, ValueError):
                cfg["tolerance"] = 0.01
            if isinstance(cfg["backfill_regions"], str):
                cfg["backfill_regions"] = [x.strip() for x in
                                           cfg["backfill_regions"].split(";") if x.strip()]
            # 用户可能把代码填成数值：python-calamine 读成 11600.0，直接 str()
            # 会变成 "11600.0" 而匹配不上指标代码 "11600"，这里统一走 _cell_text。
            cfg["backfill_parents"] = ";".join(
                _code_text(x) for x in str(cfg["backfill_parents"]).split(";") if x.strip())

        if "地区规则" in wb.sheetnames:
            ws = wb["地区规则"]
            regions = []
            for r in range(2, ws.max_row + 1):
                name = str(ws.cell(r, 1).value or "").strip()
                if not name:
                    continue
                regions.append({
                    "name": name,
                    "kw": str(ws.cell(r, 2).value or "").strip() or name,
                    "role": str(ws.cell(r, 3).value or "成员").strip(),
                    "no_data": str(ws.cell(r, 4).value or "").strip() in ("是", "1", "y", "Y"),
                })
            if regions:
                cfg["regions"] = regions
        if "补录映射" in wb.sheetnames:
            ws = wb["补录映射"]
            bmap = []
            for r in range(2, ws.max_row + 1):
                code = _code_text(ws.cell(r, 1).value)
                fee_code = _code_text(ws.cell(r, 2).value)
                fee_col = ws.cell(r, 3).value
                if code and fee_code:
                    bmap.append((code, fee_code, int(_num(fee_col)) or 7))
            if bmap:
                cfg["backfill_map"] = bmap
        if "白名单" in wb.sheetnames:
            ws = wb["白名单"]
            for r in range(2, ws.max_row + 1):
                for col, key in ((2, "国库"), (5, "会计")):   # B 列国库 / E 列会计（VBA 布局）
                    v = _code_text(ws.cell(r, col).value)
                    if v:
                        cfg["whitelist"][key].add(v)
            for col in range(1, ws.max_column + 1):
                header = _cell_text(ws.cell(1, col).value)
                if header not in ("国库结转还原白名单", "会计结转还原白名单"):
                    continue
                for row in range(2, ws.max_row + 1):
                    code = _code_text(ws.cell(row, col).value)
                    if code:
                        cfg["carryover_whitelist"][header[:2]].add(code)
    finally:
        wb.close()
    return cfg


# ---------------------------------------------------------------- 文件名解析
def normalize_period(raw: str) -> str:
    """VBA NormalizeDate：去掉 -./，取 YYYY+MM 拼 'YYYY.MM'。"""
    clean = re.sub(r"[-./]", "", str(raw)).strip()
    if len(clean) >= 6:
        return clean[:4] + "." + clean[4:6].zfill(2)
    return str(raw)


def _header_period(value: Any) -> str:
    """标准化时序表头；数值 2026.1 有一月/十月歧义，保留原样待人工核实。"""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        raw = str(value).strip()
        if re.fullmatch(r"\d{4}\.1", raw):
            return raw
        raw = f"{value:.2f}"
    else:
        raw = str(value).strip()
    if re.fullmatch(r"\d{4}[-./]01[-./]01", raw):
        return f"{raw[:4]}.01.01"
    return normalize_period(raw)


def _period_label(period: str) -> str:
    return period + ".31" if re.fullmatch(r"\d{4}\.01", period) else period


def _period_columns_in_order(headers: Sequence[Any]) -> Dict[int, int]:
    """返回需要移动的日期列（原列 → 目标列），非日期列留在原位。"""
    dated = []
    for col, value in enumerate(headers, 1):
        if col < 4:
            continue
        period = _header_period(value)
        if re.fullmatch(r"\d{4}\.(?:0[1-9]|1[0-2])(?:\.01)?", period):
            dated.append((period if period.endswith(".01.01") else period + ".31", col))
    return {src: dest for (_, src), (_, dest) in zip(sorted(dated), dated) if src != dest}


def _check_period_sort_safe(book: FastWorkbook, sheet: FastWorksheet) -> None:
    names = any(item.name != "_xlnm._FilterDatabase" for item in book.defined_names)
    if (names or sheet.merged_cells.ranges or sheet.conditional_formats
            or any(ws.formula_cells for ws in book.worksheets)):
        raise ValueError(f"{sheet.title} 需要重排时序列，但工作簿存在公式、命名区域、合并单元格"
                         "或条件格式。请先在 Excel 中调整列顺序，再运行写入。")


def _sort_fast_period_columns(book: FastWorkbook) -> None:
    for sheet in book.worksheets:
        if not sheet.hide_zero_values or not sheet.rows:
            continue
        moves = _period_columns_in_order(sheet.rows[0])
        if not moves:
            continue
        _check_period_sort_safe(book, sheet)
        width = max(moves)
        for row in sheet.rows:
            old = row[:]
            if len(row) < width:
                row.extend([None] * (width - len(row)))
            for src, dest in moves.items():
                row[dest - 1] = old[src - 1] if src <= len(old) else None
        sheet.yellow_cells = {(row, moves.get(col, col)) for row, col in sheet.yellow_cells}


def _sort_openpyxl_period_columns(book: FastWorkbook, sheet, source: FastWorksheet) -> None:
    from openpyxl.utils.cell import get_column_letter, column_index_from_string

    moves = _period_columns_in_order([cell.value for cell in sheet[1]])
    if not moves:
        return
    _check_period_sort_safe(book, source)
    if (sheet.tables or sheet.data_validations.dataValidation or sheet._charts or sheet._images
            or sheet.auto_filter.filterColumn or sheet.auto_filter.sortState):
        raise ValueError(f"{sheet.title} 含引用列的表格、验证、图形或筛选，请先在 Excel 中重排时序列")
    for key, dimension in sheet.column_dimensions.items():
        first = dimension.min or column_index_from_string(key)
        last = dimension.max or first
        if first != last and any(first <= col <= last for col in moves):
            raise ValueError(f"{sheet.title} 的时序列含分组列样式，请先在 Excel 中重排列")
    # 同时移动原单元格对象，保留样式、批注及单元格类型。
    cells = {key: cell for key, cell in sheet._cells.items() if key[1] in moves}
    for key in cells:
        del sheet._cells[key]
    for (row, col), cell in cells.items():
        cell.column = moves[col]
        if cell.hyperlink:
            cell.hyperlink.ref = cell.coordinate
        sheet._cells[row, cell.column] = cell

    dimensions = {}
    for col in moves:
        letter = get_column_letter(col)
        if letter in sheet.column_dimensions:
            dimensions[col] = sheet.column_dimensions.pop(letter)
    for col, dimension in dimensions.items():
        dest = moves[col]
        dimension.index = get_column_letter(dest)
        dimension.min = dimension.max = dest
        sheet.column_dimensions[dimension.index] = dimension


def parse_file_name(name: str, regions: List[Dict[str, Any]]) -> Dict[str, str]:
    """`2026.09 惠州市.xls` → {period, region}（关键字最长优先防歧义）。"""
    stem = name.rsplit(".", 1)[0]
    parts = stem.split(" ")
    if not parts or not parts[0]:
        return {"period": "", "region": "未知区域"}
    period = normalize_period(parts[0])
    rest = "".join(parts[1:]) or stem
    for rg in sorted(regions, key=lambda x: -len(x["kw"])):
        if rg["kw"] in rest:
            return {"period": period, "region": rg["name"]}
    return {"period": period, "region": "未知区域"}


# ---------------------------------------------------------------- 源表读取
def read_source_table(path: Path, value_col_name: str) -> List[Dict[str, Any]]:
    """读源指标表（.xls/.xlsx 均用 python-calamine），返回
    [{code, name, rowidx, value}]；取数列按表头名匹配，找不到退回第 4 列。"""
    rows: List[Dict[str, Any]] = []
    wb = read_workbook(path)
    if not wb.worksheets:
        return rows
    ws = wb.worksheets[0]
    matrix = ws.rows
    if not matrix:
        return rows
    headers = [str(h).strip() if h is not None else "" for h in matrix[0]]
    vcol = headers.index(value_col_name) if value_col_name in headers else 3

    def cell(row: Sequence[Any], index: int) -> Any:
        return row[index] if index < len(row) else None

    for r, row in enumerate(matrix[1:], 1):
        code = _code_text(cell(row, 0))
        if not code:
            continue
        rows.append({"code": code, "name": _cell_text(cell(row, 1)),
                     "rowidx": _cell_text(cell(row, 2)),
                     "value": _num(cell(row, vcol)),
                     "src_row": r,
                     "prev_raw": cell(row, 4)})
    wb.close()
    return rows


_TREASURY_CARRYOVER_PAIRS = {
    "11348": "11345", "11349": "11346", "11604": "11601", "11605": "11602",
}
_ACCOUNTING_PROFIT_CODE = "11623"
_CARRYOVER_HEADER = "12月31日还原余额"


def _carryover_amount(value: Any, address: str) -> Decimal:
    try:
        amount = Decimal(str(value).strip().replace(",", ""))
    except InvalidOperation:
        raise ValueError(f"{address} 的余额为空或不是数值，请检查导出的余额列") from None
    if not amount.is_finite():
        raise ValueError(f"{address} 的余额不是有限数值")
    return amount


def restore_treasury_carryover(path: Path) -> Dict[str, Any]:
    return _restore_carryover(path, {})


def _accounting_relationships(config: FastWorkbook):
    groups = {}
    subsets = []
    if "会计结转加总" not in config.sheetnames:
        return groups, subsets
    table = config["会计结转加总"]
    has_relation = _cell_text(table.cell(1, 6).value) == "关系"
    subset_pairs = set()
    for row, (raw_parent, raw_child, raw_sign, _, _, relation) in enumerate(
            table.iter_rows(min_row=2, max_col=6, values_only=True), 2):
        parent, child = _code_text(raw_parent), _code_text(raw_child)
        if not parent and not child and raw_sign in (None, ""):
            continue
        if not parent or not child or parent == child:
            raise ValueError(f"会计结转加总第 {row} 行的父子代码无效")
        relation = _cell_text(relation) if has_relation else ""
        if relation == "其中":
            if (parent, child) in subset_pairs:
                raise ValueError(f"会计结转加总第 {row} 行重复配置 {parent} → {child}")
            subset_pairs.add((parent, child))
            subsets.append((parent, child))
            continue
        if relation not in ("", "等于"):
            raise ValueError(f"会计结转加总第 {row} 行的关系须为「等于」或「其中」")
        sign = _carryover_amount(raw_sign, f"会计结转加总 C{row}")
        if sign not in (-1, 1):
            raise ValueError(f"会计结转加总第 {row} 行的系数须为 1 或 -1")
        children = groups.setdefault(parent, {})
        if child in children:
            raise ValueError(f"会计结转加总第 {row} 行重复配置 {parent} → {child}")
        children[child] = sign
    if any(child in groups.get(parent, {}) for parent, child in subsets):
        raise ValueError("「其中」指标不能同时参与同一母项的加总")
    return groups, subsets


def _within_cent(difference: Decimal) -> bool:
    return abs(difference).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP) == 0


def _profit_value_column(raw: Any, label: str) -> int:
    from openpyxl.utils.cell import column_index_from_string

    value = _code_text(raw).upper()
    if not value:
        return 2
    try:
        col = int(value) if value.isdecimal() else column_index_from_string(value)
    except ValueError:
        col = 0
    if not 2 <= col <= 16384:
        raise ValueError(f"{label}须为 B 至 XFD 的列字母或列号")
    return col


def restore_accounting_carryover(path: Path, profit_path: Path,
                                config_path: Path, *, preview: bool = False,
                                closing_profit: Decimal = Decimal(0)) -> Dict[str, Any]:
    if path.resolve() == profit_path.resolve():
        raise ValueError("会计指标表和损益表请选择不同文件")
    config = read_workbook(config_path)
    try:
        if "会计损益映射" not in config.sheetnames:
            raise ValueError("请在 config.xlsx 增加「会计损益映射」表，A 列填损益指标名称，B 列填目标指标代码")
        mapping = {}
        amount_columns = {}
        mapping_sheet = config["会计损益映射"]
        amount_column = 3 if _cell_text(mapping_sheet.cell(1, 3).value) == "取数列" else 4
        profit_column = amount_column + 2
        profit_cell = (_cell_text(mapping_sheet.cell(2, profit_column).value).upper().replace("$", "")
                       if _cell_text(mapping_sheet.cell(1, profit_column).value) == "本年利润取数单元格" else "")
        codes = (set(_TREASURY_CARRYOVER_PAIRS) | set(_TREASURY_CARRYOVER_PAIRS.values())
                 | {_ACCOUNTING_PROFIT_CODE})
        for row, values in enumerate(
                mapping_sheet.iter_rows(min_row=2, max_col=amount_column, values_only=True), 2):
            raw_name, raw_code = values[:2]
            raw_column = values[amount_column - 1]
            name, code = _cell_text(raw_name), _code_text(raw_code)
            if not name and not code:
                continue
            if not name or not code:
                raise ValueError(f"会计损益映射第 {row} 行的名称或代码为空")
            if name in mapping or code in codes:
                raise ValueError(f"会计损益映射第 {row} 行的名称或目标代码重复：{name} / {code}")
            mapping[name] = code
            amount_columns[name] = _profit_value_column(raw_column, f"会计损益映射取数列第 {row} 行")
            codes.add(code)
        if not mapping:
            raise ValueError("请先填写 config.xlsx 的「会计损益映射」表")
        groups, subsets = _accounting_relationships(config)
    finally:
        config.close()

    if not groups:
        raise ValueError("请先在 config.xlsx 中配置「会计结转加总」")
    if _ACCOUNTING_PROFIT_CODE in groups:
        raise ValueError("11623 本年利润的 12 月末余额固定为 0，不能配置为加总母项")
    overlap = set(mapping.values()) & groups.keys()
    if overlap:
        raise ValueError("损益映射应填明细指标，以下指标由配置自动加总：" + "、".join(sorted(overlap)))

    profit = read_workbook(profit_path)
    try:
        if not profit.worksheets:
            raise ValueError("损益表没有工作表")
        from openpyxl.utils.cell import get_column_letter

        balances = {}
        sheet = profit.worksheets[0]
        for row, cells in enumerate(profit.worksheets[0].rows, 1):
            name = _cell_text(cells[0]) if cells else ""
            if name not in mapping:
                continue
            code = mapping[name]
            if code in balances:
                raise ValueError(f"损益表中的指标名称重复：{name}")
            col = amount_columns[name]
            raw = cells[col - 1] if col <= len(cells) else None
            balances[code] = (Decimal(0) if not _cell_text(raw)
                              else _carryover_amount(raw, f"损益表 {get_column_letter(col)}{row}（{name}）"))
        missing = [name for name, code in mapping.items() if code not in balances]
        if missing:
            raise ValueError("损益表缺少已配置的指标：" + "、".join(missing))

        profit_check = None
        if profit_cell:
            address = re.fullmatch(r"([A-Z]{1,3})([1-9]\d{0,6})", profit_cell)
            if not address or int(address[2]) > 1048576:
                raise ValueError("本年利润取数单元格须填写 Excel 地址，例如 B120")
            col = _profit_value_column(address[1], "本年利润取数单元格的列")
            index = int(address[2])
            raw = sheet.cell(index, col).value
            name = _cell_text(sheet.cell(index, 1).value) or "本年利润"
            try:
                amount = _carryover_amount(raw, f"损益表 {profit_cell}（{name}）")
            except ValueError as exc:
                profit_check = {"status": "invalid", "message": str(exc)}
            else:
                profit_check = {"status": "found", "name": name, "cell": profit_cell,
                                "value": str(amount)}
    finally:
        profit.close()
    balances[_ACCOUNTING_PROFIT_CODE] = closing_profit
    return _restore_carryover(path, balances, groups, preview=preview, profit_check=profit_check, subsets=subsets)


def _restore_carryover(path: Path, balances: Dict[str, Decimal],
                       groups: Optional[Dict[str, Dict[str, Decimal]]] = None,
                       *, preview: bool = False, profit_check: Optional[Dict[str, Any]] = None,
                       subsets: Sequence[Tuple[str, str]] = ()) -> Dict[str, Any]:
    """计算结转差额，并将已配置的损益余额写入原簿的还原列。"""
    from openpyxl import load_workbook
    from openpyxl.utils.cell import get_column_letter

    if path.suffix.lower() not in (".xlsx", ".xlsm") or not path.is_file():
        raise ValueError("请选择存在的 .xlsx 或 .xlsm 指标表")
    required = set(_TREASURY_CARRYOVER_PAIRS) | set(_TREASURY_CARRYOVER_PAIRS.values()) | set(balances)
    checked_codes = set(groups or {})
    for children in (groups or {}).values():
        checked_codes.update(children)
    for parent, child in subsets:
        checked_codes.update((parent, child))
    cached = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = cached.worksheets[0]
        row_by_code = {}
        for row, values in enumerate(sheet.iter_rows(min_row=2, max_col=5, values_only=True), 2):
            code = _code_text(values[0])
            if code not in required and code not in checked_codes:
                continue
            if code in row_by_code:
                raise ValueError(f"指标 {code} 重复出现，请核对第 {row_by_code[code][0]}、{row} 行")
            row_by_code[code] = (row, values)
        missing = sorted(required - row_by_code.keys())
        if missing:
            raise ValueError("缺少指标：" + "、".join(missing))
        restored = dict(balances)
        for incoming, outgoing in _TREASURY_CARRYOVER_PAIRS.items():
            row, values = row_by_code[incoming]
            current = _carryover_amount(values[3], f"{sheet.title}!D{row}（{incoming}）")
            previous = _carryover_amount(values[4], f"{sheet.title}!E{row}（{incoming}）")
            if current != previous:
                restored[outgoing] = current - previous
                if groups is not None:
                    restored[incoming] = previous

        if profit_check and profit_check["status"] == "found":
            _, values = row_by_code[_ACCOUNTING_PROFIT_CODE]
            raw_opening = values[3]
            try:
                opening_profit = _carryover_amount(raw_opening, "1 月 1 日指标 11623")
            except ValueError as exc:
                profit_check.update(status="invalid", message=str(exc))
            else:
                delta = Decimal(profit_check["value"]) - opening_profit
                ok = abs(delta) <= Decimal("0.01")
                profit_check.update(status="ok" if ok else "mismatch", opening=str(opening_profit),
                                    difference=format(delta.normalize(), "f"),
                                    message="损益表利润与 1 月 1 日 11623 " + ("一致" if ok else "不一致"))

        def opening_value(code: str) -> Decimal:
            row, values = row_by_code[code]
            raw = values[3]
            return (Decimal(0) if _cell_text(raw) == "" else
                    _carryover_amount(raw, f"{sheet.title}!D{row}（{code}）"))

        def closing_value(code: str) -> Decimal:
            return restored[code] if code in restored else opening_value(code)

        def group_total(children, value=closing_value) -> Decimal:
            return sum((sign * value(code) for code, sign in children.items()), Decimal(0))

        def missing_members(parent: str, children: Dict[str, Decimal]) -> List[str]:
            return [code for code in (parent, *children) if code not in row_by_code]

        def difference_check(label: str, difference: Decimal) -> Dict[str, Any]:
            return {"parent": label, "difference": format(difference.normalize(), "f"),
                    "ok": _within_cent(difference)}

        recalculated = []
        if groups:
            try:
                order = list(TopologicalSorter(groups).static_order())
            except CycleError as exc:
                cycle = " → ".join(exc.args[1])
                raise ValueError(f"会计结转加总存在循环关系：{cycle}") from exc

            # 先算直接受影响的母项，再向更高层传递。
            for parent in order:
                children = groups.get(parent)
                if not children or restored.keys().isdisjoint(children):
                    continue
                missing_codes = missing_members(parent, children)
                if missing_codes:
                    raise ValueError(f"母项 {parent} 无法加总，缺少指标：" + "、".join(missing_codes))
                restored[parent] = group_total(children)
                recalculated.append(parent)

        def validate(value):
            checks = []
            for parent, children in (groups or {}).items():
                missing_codes = missing_members(parent, children)
                if missing_codes:
                    checks.append({"parent": parent, "missing": missing_codes})
                else:
                    checks.append(difference_check(parent, value(parent) - group_total(children, value)))
            for parent, child in subsets:
                label = f"{parent} ≥ {child}（其中）"
                missing = [code for code in (parent, child) if code not in row_by_code]
                if missing:
                    checks.append({"parent": label, "missing": missing})
                else:
                    gap = value(parent) - value(child)
                    result = difference_check(label, gap)
                    result["ok"] = gap >= 0 or result["ok"]
                    checks.append(result)
            if groups and {"11001", "11371"} <= row_by_code.keys():
                checks.append(difference_check(
                    "资产合计 11001 − 负债合计 11371",
                    value("11001") - value("11371")))
            return checks

        checks = validate(closing_value)
        opening_checks = validate(opening_value)
        changes = list(restored.items())
    finally:
        cached.close()

    if preview:
        return {"rows": [{"code": code, "value": str(amount)} for code, amount in changes],
                "checks": checks, "opening_checks": opening_checks,
                "recalculated": recalculated, "profit_check": profit_check}

    book = load_workbook(path, keep_vba=path.suffix.lower() == ".xlsm")
    try:
        sheet = book.worksheets[0]
        existing = [cell.column for cell in sheet[1][5:] if cell.value == _CARRYOVER_HEADER]
        if len(existing) > 1:
            raise ValueError("存在多列「12月31日还原余额」，请保留一列后再处理")
        column = existing[0] if existing else max(sheet.max_column + 1, 6)
        if not changes and not existing:
            return {"path": str(path), "sheet": sheet.title, "column": "", "rows": [], "checks": checks, "opening_checks": opening_checks,
                "recalculated": recalculated, "profit_check": profit_check}
        sheet.cell(1, column, _CARRYOVER_HEADER)
        if existing:
            for row in range(2, sheet.max_row + 1):
                cell = sheet.cell(row, column)
                if cell.value is not None:
                    cell.value = None
        for outgoing, amount in changes:
            row = row_by_code[outgoing][0]
            cell = sheet.cell(row, column, amount)
            cell.number_format = sheet.cell(row, 4).number_format
        with TemporaryDirectory(prefix=".carryover-", dir=path.parent) as directory:
            staged = Path(directory) / path.name
            book.save(staged)
            os.replace(staged, path)
        return {"path": str(path), "sheet": sheet.title, "column": get_column_letter(column),
                "rows": [{"code": code, "value": str(amount)} for code, amount in changes],
                "checks": checks, "opening_checks": opening_checks,
                "recalculated": recalculated, "profit_check": profit_check}
    except PermissionError as exc:
        raise RuntimeError(f"请先关闭 Excel/WPS 中的 {path.name}，再运行结转还原") from exc
    finally:
        book.close()


def _carryover_source_rows(path: Path) -> dict:
    book = read_workbook(path)
    try:
        if not book.worksheets:
            raise ValueError(f"源表没有工作表：{path.name}")
        rows = {}
        for raw_code, name, rowidx, raw in book.worksheets[0].iter_rows(
                min_row=2, max_col=4, values_only=True):
            code = _code_text(raw_code)
            if not code:
                continue
            if code in rows:
                raise ValueError(f"{path.name} 指标代码重复：{code}")
            value = None if not _cell_text(raw) else _carryover_amount(raw, f"{path.name} 指标 {code}")
            rows[code] = name, rowidx, value
        if not rows:
            raise ValueError(f"源表没有指标数据：{path.name}")
        return rows
    finally:
        book.close()


def carryover_to_timeseries(source: Path, target: Path, year: int, region: str,
                            config: Path, profit: Optional[Path] = None,
                            confirmation: str = "", profit_choice: str = "", *,
                            passthrough: bool = False, business: str = "",
                            companions: Optional[Dict[str, Path]] = None) -> Dict[str, Any]:
    """预览两个期间的快照，持有同一版本的确认标识后才写入。"""
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import PatternFill

    if not 1900 <= year < 9999 or not region.strip():
        raise ValueError("请选择有效的结转年度和地区")
    if target.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("时序表须为 .xlsx 或 .xlsm")
    companions = companions or {}
    files = [source, target, *companions.values()]
    if profit is not None:
        files.append(profit)
    if config.is_file():
        files.append(config)
    if len({path.resolve() for path in files}) != len(files):
        raise ValueError("源表、时序表、损益表和配置表须为不同文件")

    def revision() -> str:
        digest = sha256(repr((year, region, profit_choice, tuple(companions))).encode("utf-8"))
        for path in files:
            digest.update(str(path.resolve()).encode("utf-8"))
            try:
                with path.open("rb") as stream:
                    for chunk in iter(lambda: stream.read(1024 * 1024), b""):
                        digest.update(chunk)
            except FileNotFoundError:
                raise ValueError(f"文件不存在：{path}") from None
        return digest.hexdigest()

    token = revision()
    if confirmation and confirmation != token:
        raise ValueError("输入或时序表已变化，请重新预览后再写入")
    november, december, opening = f"{year}.11", f"{year}.12", f"{year + 1}.01.01"
    source_rows = _carryover_source_rows(source)
    companion_rows = {name: _carryover_source_rows(path) for name, path in companions.items()}
    histories = read_workbook(target, include_metadata=True)
    try:
        if region not in histories.sheetnames:
            raise ValueError(f"时序表没有地区工作表：{region}")
        ws = histories[region]
        periods = {}
        for col, value in enumerate(ws.rows[0] if ws.rows else [], 1):
            period = _header_period(value)
            if col >= 4 and period in (november, december, opening):
                if period in periods:
                    raise ValueError(f"{region} 存在重复的期间列：{period}")
                periods[period] = col
        if november not in periods and not passthrough:
            raise ValueError(f"{region} 时序表缺少 {november} 列")

        history = {}
        for index, row in enumerate(ws.rows[1:], 2):
            code = _code_text(row[0]) if row else ""
            if not code:
                continue
            if code in history:
                raise ValueError(f"时序表指标代码重复：{code}")
            history[code] = (index, row)

        def existing(code: str, period: str):
            col = periods.get(period, 0)
            row = history.get(code, (0, []))[1]
            return row[col - 1] if col and col <= len(row) else None

        closing_profit = Decimal(0)
        if profit is not None:
            raw_profit = existing(_ACCOUNTING_PROFIT_CODE, november)
            prior_profit = (_carryover_amount(raw_profit, f"{november} 本年利润")
                            if _cell_text(raw_profit) else None)
            if prior_profit != 0:
                if not profit_choice.strip():
                    return {"requires_profit_choice": True, "previous": november,
                            "previous_profit": "" if prior_profit is None else str(prior_profit)}
                closing_profit = _carryover_amount(profit_choice, "12 月末本年利润")

        if passthrough:
            report = {"rows": [], "checks": [], "opening_checks": [], "recalculated": []}
        else:
            with TemporaryDirectory(prefix="carryover-preview-") as directory:
                temp = Path(directory) / "source.xlsx"
                working = Workbook()
                working.active.append(["指标代码", "指标名称", "行序号", "1 月 1 日", "11 月 30 日"])
                for code, (name, rowidx, balance) in source_rows.items():
                    previous = existing(code, november)
                    # 原报表只对无余额的单元格留空，结转计算按零处理。
                    if code in _TREASURY_CARRYOVER_PAIRS:
                        if code not in history:
                            raise ValueError(f"{november} 时序表缺少结转指标 {code}")
                        previous = 0 if _cell_text(previous) == "" else previous
                        balance = 0 if balance is None else balance
                    working.active.append([code, name, rowidx, balance, previous])
                working.save(temp)
                working.close()
                report = (restore_accounting_carryover(temp, profit, config, preview=True,
                                                           closing_profit=closing_profit)
                          if profit is not None else _restore_carryover(temp, {}, preview=True))

        indicators = []
        for code in (() if passthrough else _TREASURY_CARRYOVER_PAIRS):
            current = source_rows[code][2] or Decimal(0)
            previous = existing(code, november)
            prior = (_carryover_amount(previous, f"{november} 指标 {code}")
                     if _cell_text(previous) else Decimal(0))
            if current != prior:
                indicators.append(code)
        if profit is not None and "11623" in source_rows and "11623" in history:
            current = source_rows["11623"][2]
            previous = existing("11623", november)
            if (current and _cell_text(previous)
                    and _carryover_amount(previous, f"{november} 指标 11623") == 0):
                indicators.append("11623")
        report["carryover_indicators"] = indicators

        restored = {item["code"]: Decimal(item["value"]) for item in report["rows"]}
        highlighted = {code for code, balance in restored.items()
                       if not _within_cent(balance - (source_rows[code][2] or Decimal(0)))}

        overwrite = []
        for code, (_, _, balance) in source_rows.items():
            for period, new_value in ((december, restored.get(code, balance)), (opening, balance)):
                old_value = existing(code, period)
                if _cell_text(old_value) != "" and (
                        new_value is None or _carryover_amount(old_value, f"{period} 指标 {code}") != new_value):
                    overwrite.append({"code": code, "period": period, "old": str(old_value),
                                      "new": "" if new_value is None else str(new_value)})
        for item in report["rows"]:
            name, _, balance = source_rows[item["code"]]
            item["name"] = _cell_text(name)
            item["opening"] = "" if balance is None else str(balance)
            item["highlighted"] = item["code"] in highlighted
        report["regional_totals"] = _carryover_regional_totals(
            histories, region, source_rows, restored, december, opening, periods,
            load_config(config), business or ("会计" if profit is not None else "国库"), target.name,
            companion_rows)
        report.update(path=str(target), region=region, previous=november, closing=december,
                      opening=opening, count=len(source_rows), overwrite=overwrite,
                      confirmation=token, written=False, highlighted=len(highlighted))
        if not confirmation:
            return report

        book = load_workbook(target, keep_vba=target.suffix.lower() == ".xlsm")
        try:
            for region_sheet in book.worksheets:
                if _cell_text(region_sheet["A1"].value) == "指标代码":
                    region_sheet.sheet_view.showZeros = False
            sheet = book[region]
            closing_col = periods.get(december) or sheet.max_column + 1
            sheet.cell(1, closing_col, december)
            opening_col = periods.get(opening) or sheet.max_column + 1
            sheet.cell(1, opening_col, opening)
            for header in sheet[1][3:]:
                period = _header_period(header.value)
                if re.fullmatch(r"\d{4}\.01(?:\.01)?", period):
                    header.value = _period_label(period)
            change_fill = PatternFill("solid", fgColor="FF" + TIMESERIES_CHANGE_FILL)
            for code, (name, rowidx, balance) in source_rows.items():
                if code in history:
                    row = history[code][0]
                else:
                    row = sheet.max_row + 1
                    sheet.cell(row, 1, code).number_format = "@"
                    sheet.cell(row, 2, name)
                    sheet.cell(row, 3, rowidx)
                for col, value in ((closing_col, restored.get(code, balance)), (opening_col, balance)):
                    cell = sheet.cell(row, col)
                    if cell.data_type == "f":
                        raise ValueError(f"时序目标单元格 {cell.coordinate} 包含公式，无法覆盖")
                    cell.value = value
                    if col == closing_col and code in highlighted:
                        cell.fill = change_fill

            _sort_openpyxl_period_columns(histories, sheet, ws)
            with TemporaryDirectory(prefix=".carryover-", dir=target.parent) as directory:
                staged = Path(directory) / target.name
                book.save(staged)
                if revision() != token:
                    raise ValueError("写入期间输入文件有变化，请重新预览")
                os.replace(_restore_timeseries_formula_caches(staged, histories, book), target)
            report["written"] = True
            return report
        except PermissionError as exc:
            raise RuntimeError(f"请关闭 Excel/WPS 中的 {target.name} 后重试") from exc
        finally:
            book.close()
    finally:
        histories.close()


def carryover_batch(sources: Sequence[Path], target: Path, year: int, selected_region: str,
                    config: Path, profit: Optional[Path], allowed_regions: Sequence[str],
                    confirmation: str = "", profit_choice: str = "") -> Dict[str, Any]:
    """多选时只写市级，县区文件提供总分校验所需的同期原数。"""
    cfg = load_config(config)
    base = cfg["base_region"]
    matched = {}
    aliases = [(str(item[key]), item["name"]) for item in cfg["regions"] for key in ("name", "kw")
               if item.get(key)]
    for source in sources:
        candidates = [(len(alias), region) for alias, region in aliases if alias in source.stem]
        if candidates:
            longest = max(length for length, _ in candidates)
            best = {region for length, region in candidates if length == longest}
            if len(best) != 1:
                raise ValueError(f"文件名匹配到多个地区：{source.name}")
            region = best.pop()
            if len(sources) == 1 and region != selected_region:
                raise ValueError(f"{source.name} 匹配到 {region}，与所选地区 {selected_region} 不一致")
        elif len(sources) == 1:
            region = selected_region
        else:
            raise ValueError(f"文件名未识别出地区：{source.name}。批量选择时请在文件名中包含地区名称。")
        if region in matched:
            raise ValueError(f"{region} 选择了多份源数据")
        matched[region] = source
    if not matched:
        raise ValueError("请至少选择一份结转源数据")
    if len(matched) > 1:
        if base not in matched:
            raise ValueError(f"多选时请同时选择市级结转源表（{base}）；其他地区只参加校验")
        region = base
    else:
        region = next(iter(matched))
        if region not in allowed_regions:
            raise ValueError(f"{region} 未开放单独写入，请先在设置中启用其他地区")
    source = matched[region]
    companions = {name: path for name, path in matched.items() if name != region}
    report = carryover_to_timeseries(
        source, target, year, region, config, profit if region == base else None,
        confirmation, profit_choice, passthrough=profit is not None and region != base,
        business="会计" if profit is not None else "国库", companions=companions)
    if not report.get("requires_profit_choice"):
        report["sources"] = [{"region": name, "name": file.name, "validation_only": name != region}
                             for name, file in matched.items()]
    return report


# ---------------------------------------------------------------- 内存快照模型
def _snapshot(ws) -> Tuple[Dict[int, str], Dict[str, Dict[str, Any]]]:
    """一次性读时序 sheet →
    cols: {列号: 'YYYY.MM'}（数值月份归一）
    indicators: {code: {"row": 行号, "name": 名, "rowidx": 行次, "vals": {列号: 值},
                        "own": 首行自身的值, "dups": [重复行号]}}

    旧版按未归一代码追加过副本行（数字代码经 calamine 读成 11001.0，文本化成
    "11001.0" 后与原行 "11001" 匹配不上）。这里把同代码的多行合并到首行：
    后出现的副本只补齐/覆盖自己非空的月份列，行号记入 dups，写回时删除。
    own 保留首行实际值，供写回判断哪些格需要真正落盘（否则删掉副本会丢数）。"""
    cols: Dict[int, str] = {}
    indicators: Dict[str, Dict[str, Any]] = {}
    for r, row in enumerate(ws.iter_rows(values_only=True), 1):
        if r == 1:
            for c, v in enumerate(row, 1):
                if c >= 4 and v not in (None, ""):
                    cols[c] = _header_period(v)
            continue
        code = _code_text(row[0]) if row else ""
        if not code:
            continue
        vals: Dict[int, float] = {}
        for c, v in enumerate(row, 1):
            if c >= 4 and v not in (None, ""):
                vals[c] = _num(v)
        name = str(row[1]) if len(row) > 1 and row[1] is not None else ""
        rowidx = str(row[2]) if len(row) > 2 and row[2] is not None else ""
        prev = indicators.get(code)
        if prev is None:
            indicators[code] = {"row": r, "name": name, "rowidx": rowidx,
                                "rowidx_raw": row[2] if len(row) > 2 else None,
                                "name_missing": not name,
                                "rowidx_missing": not rowidx,
                                "vals": vals, "own": dict(vals), "dups": []}
        else:
            prev["vals"].update(vals)
            prev["dups"].append(r)
            if not prev["name"]:
                prev["name"] = name
                if len(row) > 2:
                    prev["rowidx_raw"] = row[2]
            if not prev["rowidx"]:
                prev["rowidx"] = rowidx
    return cols, indicators


# ---------------------------------------------------------------- 校验结果 / log 落表
def _write_result_sheet(ts: FastWorkbook, issues: List[List[Any]], biz: str) -> None:
    if "校验结果" in ts.sheetnames:
        del ts["校验结果"]
    ts.add_sheet(FastWorksheet("校验结果", [_RESULT_HEADERS] + issues))


# ---------------------------------------------------------------- 写回（只写变更格）
def _write_back(ts: FastWorkbook, region: str,
                model: Dict[str, Dict[str, Any]],
                cols: Dict[int, str],
                orig_cols: Dict[int, str],
                orig_vals: Dict[str, Dict[int, Any]],
                new_rows: List[str],
                warnings: Optional[List[str]] = None) -> None:
    """把内存模型写回 region sheet：新月份列表头、新增指标行、值有变化的格。

    快照里同代码的副本行先删除（行号重新映射），合并后的值按首行实际值判断
    是否落盘，避免删掉副本时把只在副本里的月份数据一起丢掉。
    warnings：表内有公式时跳过删行等保护性动作的提示，由调用方汇总展示。"""
    if warnings is None:
        warnings = []
    ws = ts[region] if region in ts.sheetnames else ts.create_sheet(region)
    if all(ws.cell(1, col).value in (None, "") for col in (1, 2, 3)):
        for col, label in enumerate(("指标代码", "指标名称", "行次号"), 1):
            ws.cell(1, col).value = label
    ws.text_columns.add(1)   # 指标代码列：整列文本格式，补录后不再变数值
    drop = {r for ind in model.values() for r in ind.get("dups", [])}
    if drop and ws.formula_cells:
        # 删行会让公式文本里的单元格引用（=D4*2 之类）指错行，改写引用超出
        # 本模块范围；宁可保留副本行并提示，也不静默写坏公式。
        skip_rows = sorted(drop)
        warnings.append(
            f"{region}：表内有 {len(ws.formula_cells)} 个公式单元格，"
            f"为避免公式引用错位，未删除第 {skip_rows[0]}"
            f"~{skip_rows[-1]} 行的重复指标行，请人工确认")
        for ind in model.values():
            ind["dups"] = []
        drop = set()
    if drop:
        ws.deleted_row_batches.append(sorted(drop, reverse=True))
        renumber: Dict[int, int] = {}
        kept: List[List[Any]] = []
        for old_row, values in enumerate(ws.rows, 1):
            if old_row in drop:
                continue
            renumber[old_row] = len(kept) + 1
            kept.append(values)
        ws.rows = kept
        ws.yellow_cells = {(renumber[row], col) for row, col in ws.yellow_cells if row in renumber}
        # 公式单元格按 (行, 列) 存，删行后必须跟着重映射，否则公式会写到错行。
        ws.formula_cells = {
            (renumber[row], col): formula
            for (row, col), formula in ws.formula_cells.items()
            if row in renumber}
        for ind in model.values():
            r = ind.get("row")
            if r in renumber:
                ind["row"] = renumber[r]
            ind["dups"] = []
    for c, period in cols.items():
        cell = ws.cell(1, c)
        cell.value = _period_label(period)
    r_next = ws.max_row + 1
    for code in new_rows:
        ind = model[code]
        ws.cell(r_next, 1, code)
        ws.cell(r_next, 2, ind["name"])
        ws.cell(r_next, 3, ind["rowidx"])
        ind["row"] = r_next
        r_next += 1
    for code, ind in model.items():
        r = ind.get("row")
        if r is None:
            continue
        # 指标代码一律写字符串：写回是整本重建，Excel 里设的"文本"格式不会被保留，
        # 只有把值本身写成文本，补录后代码才不会又变回数值。
        ws.cell(r, 1, code)
        if ind.get("name_missing") and ind["name"]:
            ws.cell(r, 2, ind["name"])
        if ind.get("rowidx_missing") and ind.get("rowidx_raw") not in (None, ""):
            ws.cell(r, 3, ind["rowidx_raw"])
        ovals = orig_vals.get(code, {})
        for c, v in ind["vals"].items():
            # 首行该格没有值时也要写（副本行带的显式 0 不能因为 0==空 被吞掉）
            if c not in orig_cols or c not in ovals or _num(ovals.get(c)) != v:
                ws.cell(r, c, v)


def _merge_duplicate_rows(ts: FastWorkbook, models: Dict[str, Any],
                          warnings: Optional[List[str]] = None) -> List[str]:
    """把未参与本次归集的 sheet 里同代码的重复行也合并掉，返回清理过的地区名。

    旧版每次运行都会在表尾追加一整块文本代码的副本行，即使本次只归集了部分
    地区，其他地区的历史副本也应该清掉；重复行的非空月份值合并到首行。"""
    cleaned: List[str] = []
    for ws in list(ts.worksheets):
        title = ws.title
        if title in ("校验结果", "log") or title in models:
            continue
        # 只碰地区时序 sheet（首行是「指标代码」表头），别的工作表一律不动。
        if _cell_text(ws.cell(1, 1).value) != "指标代码":
            continue
        cols, indicators = _snapshot(ws)
        if not any(ind["dups"] for ind in indicators.values()):
            continue
        orig_vals = {code: dict(ind.get("own", ind["vals"]))
                     for code, ind in indicators.items()}
        _write_back(ts, title, indicators, cols, dict(cols), orig_vals, [],
                    warnings)
        cleaned.append(title)
    return cleaned


def _normalize_code_column(ts: FastWorkbook) -> List[str]:
    """把所有地区时序 sheet 的 A 列（指标代码）统一成文本并挂文本格式。

    时序表每次归集都是整本重建，Excel 手工设的"文本"格式带不过来；只有把
    值本身和列格式一起写成文本，补录后代码才不会又变回数值。返回处理过的
    sheet 名（供日志核对）。"""
    done: List[str] = []
    for ws in ts.worksheets:
        if ws.title in ("校验结果", "log"):
            continue
        if _cell_text(ws.cell(1, 1).value) != "指标代码":
            continue
        for r in range(2, ws.max_row + 1):
            raw = ws.cell(r, 1).value
            if raw in (None, ""):
                continue
            code = _code_text(raw)
            if not isinstance(raw, str) or raw != code:
                ws.cell(r, 1, code)
        ws.text_columns.add(1)
        done.append(ws.title)
    return done


def _verify_written_values(wb: FastWorkbook, expected: Dict[Tuple[str, str, str], Tuple[str, float, str]],
                           tolerance: float, biz_label: str,
                           ts_name: str) -> List[List[Any]]:
    """重新打开已保存时序后，逐项核对本次导入的最终源值。"""
    issues: List[List[Any]] = []
    indexes: Dict[str, Tuple[Dict[int, str], Dict[str, Dict[str, Any]]]] = {}
    for region, period, code in expected:
        if region not in indexes and region in wb.sheetnames:
            indexes[region] = _snapshot(wb[region])

    for (region, period, code), (name, expected_value, source_name) in expected.items():
        detail = "写入核对不符"
        actual: Optional[float] = None
        indexed = indexes.get(region)
        if indexed is None:
            detail += "：缺少地区工作表"
        else:
            cols, indicators = indexed
            col = next((c for c, p in cols.items() if p == period), None)
            if col is None:
                detail += "：缺少月份列"
            else:
                indicator = indicators.get(code)
                if indicator is None:
                    detail += "：缺少指标行"
                else:
                    raw = indicator["vals"].get(col)
                    if raw is None:
                        # 写回只写变更格，空单元格在本模块口径下等于 0；
                        # 只有源值为非 0 时才算真的没写进去。
                        raw = 0.0
                        if abs(expected_value) > tolerance + 1e-9:
                            detail += "：时序值为空"
                            raw = None
                    if raw is not None:
                        try:
                            actual = float(str(raw).replace(",", "").strip())
                            if actual != actual or actual in (float("inf"), float("-inf")):
                                raise ValueError("non-finite")
                        except (TypeError, ValueError):
                            actual = None
                            detail += "：时序值异常"
                        if actual is not None:
                            if abs(expected_value - actual) > tolerance + 1e-9:
                                detail += "：金额不一致"
                            else:
                                continue
        delta = expected_value - actual if actual is not None else ""
        issues.append([period, region, code, name, detail,
                       expected_value, "", actual if actual is not None else "",
                       "", delta, biz_label, source_name or ts_name, datetime.now()])
    return issues


def _check_accounting_relationships(wb: FastWorkbook, base: str, periods: set,
                                    config_path: Path, filename: str) -> List[List[Any]]:
    if not periods or base not in wb.sheetnames or not config_path.is_file():
        return []
    config = read_workbook(config_path)
    try:
        groups, subsets = _accounting_relationships(config)
    finally:
        config.close()
    cols, indicators = _snapshot(wb[base])
    issues = []
    for col, period in cols.items():
        if period not in periods:
            continue

        def balance(code: str) -> Decimal:
            return Decimal(str(indicators[code]["vals"].get(col, 0)))

        def check(parent: str, children: Dict[str, Decimal], subset: bool = False) -> None:
            missing = [code for code in (parent, *children) if code not in indicators]
            label = "其中关系（母项 ≥ 其中项）" if subset else "母项加总"
            name = indicators.get(parent, {}).get("name", "")
            if missing:
                issues.append([period, base, parent, name, label + "缺少指标：" + "、".join(missing),
                               "", "", "", "", "", "会计校验", filename, datetime.now()])
                return
            current = balance(parent)
            expected = sum((sign * balance(code) for code, sign in children.items()), Decimal(0))
            gap = current - expected
            if _within_cent(gap) or (subset and gap >= 0):
                return
            issues.append([period, base, parent, name, label + "不平", float(current), "",
                           float(expected), "", float(gap), "会计校验", filename, datetime.now()])

        for parent, children in groups.items():
            check(parent, children)
        for parent, child in subsets:
            check(parent, {child: Decimal(1)}, subset=True)
    return issues


def _check_saved_totals(wb: FastWorkbook, base: str, regions: List[Dict[str, Any]],
                        periods: set, tolerance: float, whitelist: set,
                        biz_label: str, ts_name: str,
                        pre_adjust: Optional[Dict[str, float]] = None
                        ) -> Tuple[List[List[Any]], int, int]:
    """仅从已保存的时序工作表读取本期数据，按各地区自己的月份列校验。"""
    if not periods or base not in wb.sheetnames:
        return [], 0, 0
    base_cols, base_rows = _snapshot(wb[base])
    region_data = {}
    for rg in regions:
        name = rg["name"]
        if name != base and name in wb.sheetnames:
            region_data[name] = _snapshot(wb[name])
    ordered_periods = sorted(periods)
    total_cols = {
        period: next((col for col, p in base_cols.items() if p == period), None)
        for period in ordered_periods
    }
    region_period_cols = {
        name: {period: next((col for col, p in cols.items() if p == period), None)
               for period in ordered_periods}
        for name, (cols, _rows) in region_data.items()
    }
    issues: List[List[Any]] = []
    whitelist_hits = 0
    adjustments = pre_adjust or {}
    for code, indicator in base_rows.items():
        for period, base_col in total_cols.items():
            if base_col is None:
                continue
            city = _num(indicator["vals"].get(base_col))
            total = 0.0
            for name, (_cols, rows) in region_data.items():
                region_col = region_period_cols[name][period]
                row = rows.get(code)
                if region_col is not None and row is not None:
                    total += _num(row["vals"].get(region_col))
            if abs(city - total) <= tolerance:
                continue
            pre = adjustments.get(f"{period}|{code}", city)
            detail = "总分校验不平"
            if code in whitelist:
                detail = "总分不平 (白名单指标)"
                whitelist_hits += 1
            if pre_adjust and abs(city - pre) > tolerance:
                detail += " - 费用调整"
            issues.append([period, "总分校验", code, indicator["name"], detail,
                           city, pre if pre_adjust else "", total,
                           city - pre if pre_adjust else "", city - total,
                           biz_label, ts_name, datetime.now()])
    return issues, len(issues), whitelist_hits


def _carryover_regional_totals(histories: FastWorkbook, region: str, source_rows: dict,
                               restored: dict, closing: str, opening: str, periods: dict,
                               cfg: dict, business: str, filename: str,
                               companions: dict) -> List[Dict[str, Any]]:
    """用即将写入的数据预演月报同口径的市县总分校验。"""
    projected = FastWorkbook()
    for sheet in histories.worksheets:
        if sheet.title not in companions:
            projected.add_sheet(FastWorksheet(sheet.title, sheet.rows) if sheet.title == region else sheet)
    for name, records in companions.items():
        rows = [["指标代码", "指标名称", "行次号", closing, opening]]
        rows.extend([code, label, sequence, value, value]
                    for code, (label, sequence, value) in records.items())
        projected.add_sheet(FastWorksheet(name, rows))
    sheet = projected[region]
    indexes = {_code_text(row[0]): index for index, row in enumerate(sheet.rows[1:], 2) if row}
    for period in (closing, opening):
        col = periods.get(period) or sheet.max_column + 1
        sheet.cell(1, col, period)
        for code, (name, sequence, original) in source_rows.items():
            if code not in indexes:
                row = sheet.max_row + 1
                indexes[code] = row
                sheet.cell(row, 1, code)
                sheet.cell(row, 2, name)
                sheet.cell(row, 3, sequence)
            value = restored.get(code, original) if period == closing else original
            sheet.cell(indexes[code], col).value = value

    base = cfg["base_region"]
    members = [item["name"] for item in cfg["regions"] if item["name"] != base]
    available = {}
    for name in dict.fromkeys([base] + members):
        if name not in projected.sheetnames:
            available[name] = set()
            continue
        cols, codes = _snapshot(projected[name])
        populated = {col for item in codes.values() for col in item["vals"]}
        available[name] = {period for col, period in cols.items() if col in populated}

    results = []
    for period in (closing, opening):
        missing = [name for name in available if period not in available[name]]
        if missing or not members:
            results.append({"period": period, "checked": False, "missing": missing})
            continue
        issues, count, whitelist_hits = _check_saved_totals(
            projected, base, cfg["regions"], {period}, cfg["tolerance"],
            cfg["whitelist"][business] | cfg["carryover_whitelist"][business],
            business + "结转", filename)
        results.append({"period": period, "checked": True, "missing": [], "count": count,
                        "whitelist_hits": whitelist_hits, "rows": _issue_rows(issues, set())})
    return results


def _original_rows(ts: FastWorkbook, preserve_format: bool):
    if preserve_format:
        return {sheet: [row[:] for row in ts[sheet].rows] for sheet in ts.sheetnames}
    return None


# openpyxl 生成的公式单元格带空 <v>。仅补写缓存，保留工作表其余 XML。
_EMPTY_FORMULA_CACHE = re.compile(
    rb'<c r="([A-Z]+[0-9]+)"([^>]*)>(<f(?: [^>]*)?>[^<]*</f>)<v></v></c>'
)


def _restore_timeseries_formula_caches(staged: Path, ts: FastWorkbook, book) -> Path:
    from openpyxl.utils.cell import get_column_letter

    parts = {}
    for index, sheet in enumerate(book.worksheets, 1):
        if sheet.title not in ts.sheetnames or sheet.title == "校验结果":
            continue
        source = ts[sheet.title]
        cached = {}
        for row, col in source.formula_cells:
            value = source.cell(row, col).value
            if isinstance(value, bool):
                kind, text = "b", str(int(value))
            elif isinstance(value, (int, float)) and math.isfinite(value):
                kind, text = "n", str(value)
            elif isinstance(value, str) and value:
                kind, text = "str", escape(value)
            else:
                continue
            address = f"{get_column_letter(col)}{row}".encode("ascii")
            cached[address] = kind.encode("ascii"), text.encode("utf-8")
        if cached:
            parts[f"xl/worksheets/sheet{index}.xml"] = cached
    if not parts:
        return staged

    restored = staged.with_name("cached-" + staged.name)
    with ZipFile(staged) as source_zip, ZipFile(restored, "w") as target_zip:
        for entry in source_zip.infolist():
            data = source_zip.read(entry)
            cached = parts.get(entry.filename)
            if cached:
                def restore(match):
                    address, attrs, formula = match.groups()
                    if address not in cached:
                        return match[0]
                    kind, value = cached[address]
                    attrs = re.sub(rb' t="[^"]*"', b"", attrs)
                    return (b'<c r="' + address + b'"' + attrs + b' t="' + kind +
                            b'">' + formula + b'<v>' + value + b'</v></c>')

                data = _EMPTY_FORMULA_CACHE.sub(restore, data)
            target_zip.writestr(entry, data)
    return restored


@contextmanager
def _stage_timeseries(ts: FastWorkbook, path: Path, original_rows):
    """保存并回读明细，校验结果写完后再替换原簿。"""
    for sheet in ts.worksheets:
        sheet.hide_zero_values = _cell_text(sheet.cell(1, 1).value) == "指标代码"
    if original_rows is None:
        _sort_fast_period_columns(ts)
        ts.save(path)
        yield read_workbook(path)
        ts.save(path)
        return

    from openpyxl import Workbook, load_workbook
    from openpyxl.cell.cell import MergedCell
    from openpyxl.styles import PatternFill

    path.parent.mkdir(parents=True, exist_ok=True)
    existed = path.is_file()
    book = load_workbook(path) if existed else Workbook()
    try:
        if not existed:
            book.remove(book.active)
        if "log" in book.sheetnames and "log" not in ts.sheetnames:
            del book["log"]
        for name in ts.sheetnames:
            if name == "校验结果":
                continue
            source = ts[name]
            sheet = book[name] if name in book.sheetnames else book.create_sheet(name)
            if source.hide_zero_values:
                sheet.sheet_view.showZeros = False
            baseline = original_rows.get(name, [])
            for batch in source.deleted_row_batches:
                for row in batch:
                    sheet.delete_rows(row)
                    del baseline[row - 1]
            for row, values in enumerate(source.rows, 1):
                old = baseline[row - 1] if row <= len(baseline) else ()
                for col, value in enumerate(values, 1):
                    previous = old[col - 1] if col <= len(old) else None
                    if value in (None, "") and previous in (None, ""):
                        continue
                    changed = value != previous or type(value) is not type(previous)
                    text_column = col in source.text_columns and isinstance(value, str)
                    if not changed and not text_column:
                        continue
                    cell = sheet.cell(row, col)
                    if isinstance(cell, MergedCell) or cell.data_type == "f":
                        continue
                    if changed:
                        cell.value = value
                        if isinstance(value, str):
                            cell.data_type = "s"
                    if text_column:
                        cell.number_format = "@"

        change_fill = PatternFill("solid", fgColor="FF" + TIMESERIES_CHANGE_FILL)
        for source in ts.worksheets:
            if source.title not in book.sheetnames:
                continue
            sheet = book[source.title]
            for row, col in source.yellow_cells:
                sheet.cell(row, col).fill = change_fill
            if source.hide_zero_values:
                _sort_openpyxl_period_columns(ts, sheet, source)

        # 即使没有数据页，也需要一个可见工作表才能进行回读。
        if "校验结果" not in book.sheetnames:
            book.create_sheet("校验结果")
        with TemporaryDirectory(prefix=".timeseries-", dir=path.parent) as directory:
            staged = Path(directory) / path.name
            book.save(staged)
            saved = read_workbook(staged)
            # openpyxl 清除公式缓存。沿用原快照中未被写入覆盖的公式值做校验，
            # 与快速引擎保留原公式缓存的口径一致。
            for name in saved.sheetnames:
                if name not in ts.sheetnames:
                    continue
                for (row, col) in ts[name].formula_cells:
                    if book[name].cell(row, col).data_type == "f":
                        saved[name].cell(row, col, ts[name].cell(row, col).value)
            yield saved

            result = book["校验结果"]
            for row in result.iter_rows():
                for cell in row:
                    if not isinstance(cell, MergedCell):
                        cell.value = None
            for row, values in enumerate(ts["校验结果"].rows, 1):
                for col, value in enumerate(values, 1):
                    cell = result.cell(row, col)
                    cell.value = value
                    if isinstance(value, str):
                        cell.data_type = "s"
            book.save(staged)
            os.replace(_restore_timeseries_formula_caches(staged, ts, book), path)
    except PermissionError as exc:
        raise RuntimeError(f"时序工作簿被占用，请先关闭 Excel/WPS 中的 {path.name}") from exc
    finally:
        book.close()


# ---------------------------------------------------------------- 国库链路
def run_treasury(timeseries_path: Path, source_paths: List[Path],
                 config_xlsx: Path, *, preserve_format: bool = False) -> Dict[str, Any]:
    """国库链路：归集写回 → 回读核对 → 时序总分/不应有数校验。"""
    cfg = load_config(config_xlsx)
    tol = cfg["tolerance"]
    base = cfg["base_region"]
    regions = cfg["regions"]
    wl = cfg["whitelist"].get("国库", set())
    ts_path = Path(timeseries_path)
    # 必须带 include_metadata：时序表是用户自己的簿，整本重建时不能把
    # 其中的公式/命名区域/条件格式降级成静态值。
    ts = (read_workbook(ts_path, include_metadata=True)
          if ts_path.is_file() else FastWorkbook())
    original_rows = _original_rows(ts, preserve_format)

    issues: List[List[Any]] = []
    logs: List[List[Any]] = []
    processed_periods: set = set()
    expected_writes: Dict[Tuple[str, str, str], Tuple[str, float, str]] = {}
    stats: Dict[str, Any] = {"files": 0, "regions_new": [], "cells": 0,
                             "total_bad": 0, "no_data_bad": 0, "wl_hit": 0}
    models: Dict[str, Tuple[Dict[int, str], Dict[str, Dict[str, Any]],
                            Dict[int, str], Dict[str, Dict[int, Any]], List[str]]] = {}

    def model_for(region: str):
        if region in models:
            return models[region]
        ws = ts[region] if region in ts.sheetnames else None
        cols, indicators = _snapshot(ws) if ws is not None else ({}, {})
        orig_cols = dict(cols)
        # 首行实际值（不是合并值）：合并副本带来的月份值必须真正写到首行。
        orig_vals = {code: dict(ind.get("own", ind["vals"]))
                     for code, ind in indicators.items()}
        new_rows: List[str] = []
        if ws is None:
            stats["regions_new"].append(region)
        models[region] = (cols, indicators, orig_cols, orig_vals, new_rows)
        return models[region]

    for src in map(Path, source_paths):
        if not src.is_file():
            continue
        info = parse_file_name(src.name, regions)
        period, region = info["period"], info["region"]
        if not period or region == "未知区域":
            logs.append([src.name, region or "?", period,
                         "[跳过] 文件名无法解析地区/月份", datetime.now()])
            continue
        cols, indicators, orig_cols, orig_vals, new_rows = model_for(region)
        col = next((c for c, p in cols.items() if p == period), None)
        if col is None:
            col = max(cols, default=3) + 1
            cols[col] = period
        rows = read_source_table(src, cfg["value_col"])
        changed = 0
        for row in rows:
            expected_writes[(region, period, row["code"])] = (
                row["name"], _num(row["value"]), src.name)
            ind = indicators.get(row["code"])
            if ind is None:
                indicators[row["code"]] = {"row": None, "name": row["name"],
                                           "rowidx": row["rowidx"],
                                           "vals": {col: row["value"]}}
                new_rows.append(row["code"])
                changed += 1
                stats["cells"] += 1
                continue
            old = ind["vals"].get(col)
            if old is None or old != row["value"]:
                changed += 1
            ind["vals"][col] = row["value"]
            stats["cells"] += 1
        stats["files"] += 1
        processed_periods.add(period)
        logs.append([src.name, region, period,
                     "[数据更新]" if changed else "[数据导入]", datetime.now()])

    # ---- 不应有数校验（纯内存） ----
    for rg in regions:
        if not rg["no_data"] or rg["name"] not in models:
            continue
        rcols, rmodel, _oc, _ov, _nr = models[rg["name"]]
        for code, ind in rmodel.items():
            for c, period in rcols.items():
                v = _num(ind["vals"].get(c))
                if abs(v) > tol:
                    stats["no_data_bad"] += 1
                    issues.append([period, rg["name"], code, ind["name"], "不应有数",
                                   v, 0, "", v, v, "国库校验", ts_path.name,
                                   datetime.now()])

    warnings: List[str] = []
    for region, (cols, indicators, orig_cols, orig_vals, new_rows) in models.items():
        _write_back(ts, region, indicators, cols, orig_cols, orig_vals, new_rows,
                    warnings)
    stats["dedup_sheets"] = _merge_duplicate_rows(ts, models, warnings)
    stats["dedup_warnings"] = warnings
    _normalize_code_column(ts)
    if "log" in ts.sheetnames:
        del ts["log"]
    with _stage_timeseries(ts, ts_path, original_rows) as saved_ts:
        try:
            issues.extend(_verify_written_values(
                saved_ts, expected_writes, tol, "国库校验", ts_path.name))
            total_issues, stats["total_bad"], stats["wl_hit"] = _check_saved_totals(
                saved_ts, base, regions, processed_periods, tol, wl,
                "国库校验", ts_path.name)
            issues.extend(total_issues)
        finally:
            saved_ts.close()
        _write_result_sheet(ts, issues, "国库校验")
    stats["write_checks"] = len(expected_writes)
    stats["write_mismatches"] = sum(
        1 for issue in issues if str(issue[4]).startswith("写入核对不符"))
    stats["issues"] = len(issues)
    stats["rows"] = _issue_rows(issues, wl)
    stats["result_path"] = str(ts_path)
    return stats


def _issue_rows(issues: List[List[Any]], wl: set) -> List[Dict[str, Any]]:
    """校验结果行 → 界面明细（含是否白名单）。"""
    out = []
    for it in issues:
        detail = str(it[4] if len(it) > 4 else "")
        out.append({"period": str(it[0]), "region": str(it[1]),
                    "code": str(it[2]), "name": str(it[3]),
                    "detail": detail,
                    "v1": it[5] if len(it) > 5 else "",
                    "v2": it[6] if len(it) > 6 else "",
                    "v3": it[7] if len(it) > 7 else "",
                    "wl": "白名单" in detail})
    return out


# ---------------------------------------------------------------- 会计补录（阶段二）
def _fee_period(ws) -> str:
    """余额表 A2 形如 `2026年9月…` → `YYYY-MM`（VBA GetFeePeriod 口径）。"""
    raw = str(ws.cell(2, 1).value or "").strip()
    m = re.search(r"(\d{4})年(\d{1,2})月", raw)
    if not m:
        return "ERR"
    return "%s-%02d" % (m.group(1), int(m.group(2)))


def _read_fee_values(fee_path: Path, bmap: List[Any]) -> Dict[str, float]:
    """余额表：A 列找余额表代码，值在映射指定的 1 基列号 → {指标代码: 值}。"""
    wb = read_workbook(fee_path)
    ws = wb.worksheets[0] if wb.worksheets else FastWorksheet("空")
    return _fee_values_from_sheet(ws, bmap)


def _fee_values_from_sheet(ws: FastWorksheet, bmap: List[Any]) -> Dict[str, float]:
    out: Dict[str, float] = {}
    for code_m, code_f, col_f in bmap:
        for r in range(ws.max_row):
            if _code_text(ws.cell(r + 1, 1).value) == code_f:
                out[code_m] = _num(ws.cell(r + 1, col_f).value)
                break
    return out


def _needs_adjustment(rows: List[Dict[str, Any]]) -> bool:
    codes = {"11367", "11368", "11369", "11370", "11631"}
    return sum(abs(r["value"]) for r in rows if r["code"] in codes) < 0.01


def _save_xls_copy(src: Path, overrides: Dict[Tuple[int, int], Any]) -> Path:
    """另存 *_已补录.xlsx* 值副本，覆盖 0 基 (行, 列) 指定的补录值。"""
    wb = read_workbook(src)
    if not wb.worksheets:
        raise RuntimeError(f"源文件没有工作表：{src.name}")
    ws = wb.worksheets[0]
    for (r0, c0), value in overrides.items():
        ws.cell(r0 + 1, c0 + 1, value)

    out = src.parent / f"{src.stem}_已补录.xlsx"
    i = 1
    while out.exists():
        out = src.parent / f"{src.stem}_已补录_{i}.xlsx"
        i += 1
    wb.save(out)
    return out


def run_accounting(timeseries_path: Path, source_paths: List[Path],
                   config_xlsx: Path, fee_path: Path,
                   do_backfill: bool, *, preserve_format: bool = False) -> Dict[str, Any]:
    """会计链路：费用及父项调整 → 写回 → 回读核对和时序总分校验。"""
    cfg = load_config(config_xlsx)
    tol = cfg["tolerance"]
    base = cfg["base_region"]
    regions = cfg["regions"]
    wl = cfg["whitelist"].get("会计", set())
    bmap = cfg["backfill_map"]
    parents = [x for x in str(cfg["backfill_parents"]).split(";") if x]
    fee_codes = {c for c, _f, _col in bmap}
    zero_watch = fee_codes | set(parents)
    ts_path = Path(timeseries_path)
    # 必须带 include_metadata：时序表是用户自己的簿，整本重建时不能把
    # 其中的公式/命名区域/条件格式降级成静态值。
    ts = (read_workbook(ts_path, include_metadata=True)
          if ts_path.is_file() else FastWorkbook())
    original_rows = _original_rows(ts, preserve_format)

    issues: List[List[Any]] = []
    logs: List[List[Any]] = []
    processed_periods: set = set()
    expected_writes: Dict[Tuple[str, str, str], Tuple[str, float, str]] = {}
    stats: Dict[str, Any] = {"files": 0, "regions_new": [], "cells": 0,
                             "total_bad": 0, "no_data_bad": 0, "wl_hit": 0,
                             "backfilled": 0, "copies": []}
    adjustments: Dict[str, float] = {}
    pre_adjust: Dict[str, float] = {}

    fee_vals: Dict[str, float] = {}
    fee_period = ""
    if do_backfill:
        fp = Path(fee_path) if fee_path else None
        if not fp or not fp.is_file():
            raise RuntimeError("请先选择费用余额表")
        fwb = read_workbook(fp)
        if not fwb.worksheets:
            raise RuntimeError(f"费用余额表没有工作表：{fp.name}")
        fws = fwb.worksheets[0]
        fee_period = _fee_period(fws)
        fee_vals = _fee_values_from_sheet(fws, bmap)

    def add_issue(period: str, region: str, code: str, name: str, detail: str,
                  v1: Any, v2: Any, v3: Any, src: str) -> None:
        issues.append([period, region, code, name, detail, v1, v2, v3,
                       _num(v1) - _num(v2), _num(v1) - _num(v3),
                       "会计校验", src, datetime.now()])

    models: Dict[str, Tuple[Dict[int, str], Dict[str, Dict[str, Any]],
                            Dict[int, str], Dict[str, Dict[int, Any]], List[str]]] = {}

    def model_for(region: str):
        if region in models:
            return models[region]
        ws = ts[region] if region in ts.sheetnames else None
        cols, indicators = _snapshot(ws) if ws is not None else ({}, {})
        orig_cols = dict(cols)
        # 首行实际值（不是合并值）：合并副本带来的月份值必须真正写到首行。
        orig_vals = {code: dict(ind.get("own", ind["vals"]))
                     for code, ind in indicators.items()}
        new_rows: List[str] = []
        if ws is None:
            stats["regions_new"].append(region)
        models[region] = (cols, indicators, orig_cols, orig_vals, new_rows)
        return models[region]

    for src in map(Path, source_paths):
        if not src.is_file():
            continue
        info = parse_file_name(src.name, regions)
        period, region = info["period"], info["region"]
        if not period or region == "未知区域":
            logs.append([src.name, region or "?", period,
                         "[跳过] 文件名无法解析地区/月份", datetime.now()])
            continue
        rows = read_source_table(src, cfg["value_col"])

        if do_backfill and region in cfg["backfill_regions"] and _needs_adjustment(rows):
            if fee_period != period.replace(".", "-"):
                logs.append([src.name, region, period,
                             f"[余额表日期不符未补录] 余额表 {fee_period}",
                             datetime.now()])
            else:
                by_code = {r["code"]: r for r in rows}
                overrides: Dict[Tuple[int, int], Any] = {}
                deltas = {"11364": 0.0, "11628": 0.0}   # 费用组/增加值组
                for code_m, code_f, col_f in bmap:
                    if code_m not in by_code or code_m not in fee_vals:
                        continue
                    row = by_code[code_m]
                    old = row["value"]
                    val_f = fee_vals[code_m]
                    pre_adjust[f"{period}|{code_m}"] = old
                    adjustments[f"{period}|{code_m}"] = adjustments.get(
                        f"{period}|{code_m}", 0.0) + (val_f - old)
                    row["value"] = val_f
                    overrides[(row["src_row"], 3)] = val_f
                    grp = "11628" if code_m == "11631" else "11364"
                    deltas[grp] += (val_f - old)
                    add_issue(period, "会计补录", code_m, row["name"],
                              "已补录费用数据", val_f, old, 0, src.name)
                # 符合校验：11367+11368+11369+11370 应等于 11631（增加值）
                s4 = sum(by_code.get(x, {}).get("value", 0.0)
                         for x in ("11367", "11368", "11369", "11370") if x in by_code)
                drow11631 = by_code.get("11631")
                v11631 = drow11631["value"] if drow11631 else 0.0
                if abs(s4 - v11631) > cfg["tolerance"]:
                    add_issue(period, base, "11631",
                              (drow11631 or {}).get("name", ""),
                              "增加值(11631)与四项费用(11367~11370)之和不符",
                              v11631, s4, "", src.name)
                # 父项联动：11364/11001 ← 四项费用差额；11628/11371 ← 11631 差额
                for pcode in parents:
                    prow = by_code.get(pcode)
                    if prow is None:
                        continue
                    diff = deltas.get("11364", 0.0) if pcode in ("11364", "11001") \
                        else deltas.get("11628", 0.0)
                    if abs(diff) < 0.01:
                        continue
                    old = prow["value"]
                    pre_adjust[f"{period}|{pcode}"] = old
                    adjustments[f"{period}|{pcode}"] = adjustments.get(
                        f"{period}|{pcode}", 0.0) + diff
                    prow["value"] = old + diff
                    overrides[(prow["src_row"], 3)] = prow["value"]
                    add_issue(period, "会计父项补录", pcode, prow["name"],
                              "父项已同步补录", prow["value"], old, 0, src.name)
                stats["copies"].append(str(_save_xls_copy(src, overrides)))
                stats["backfilled"] += 1

        cols, indicators, orig_cols, orig_vals, new_rows = model_for(region)
        col = next((c for c, p in cols.items() if p == period), None)
        if col is None:
            col = max(cols, default=3) + 1
            cols[col] = period
        changed = 0
        for row in rows:
            expected_writes[(region, period, row["code"])] = (
                row["name"], _num(row["value"]), src.name)
            ind = indicators.get(row["code"])
            if ind is None:
                indicators[row["code"]] = {"row": None, "name": row["name"],
                                           "rowidx": row["rowidx"],
                                           "vals": {col: row["value"]}}
                new_rows.append(row["code"])
                changed += 1
                stats["cells"] += 1
                continue
            old = ind["vals"].get(col)
            if old is None or old != row["value"]:
                changed += 1
            ind["vals"][col] = row["value"]
            stats["cells"] += 1
            if region == base and row["code"] in zero_watch and abs(row["value"]) < 0.01:
                add_issue(period, region, row["code"], row["name"],
                          "未调整或调整后仍为0", row["value"],
                          row["value"] - adjustments.get(f"{period}|{row['code']}", 0.0),
                          "", src.name)
        if region in ("惠阳区", "博罗县", "龙门县"):
            for row in rows:
                if abs(row["value"]) > tol:
                    stats["no_data_bad"] += 1
                    add_issue(period, region, row["code"], row["name"],
                              "不应有数", row["value"], 0, "", src.name)
        stats["files"] += 1
        processed_periods.add(period)
        logs.append([src.name, region, period,
                     "[数据更新]" if changed else "[数据导入]", datetime.now()])

    # ---- 不应有数校验（按地区规则表） ----
    for rg in regions:
        if not rg["no_data"] or rg["name"] not in models:
            continue
        rcols, rmodel, _oc, _ov, _nr = models[rg["name"]]
        for code, ind in rmodel.items():
            for c, period in rcols.items():
                v = _num(ind["vals"].get(c))
                if abs(v) > tol:
                    stats["no_data_bad"] += 1
                    issues.append([period, rg["name"], code, ind["name"], "不应有数",
                                   v, 0, "", v, v, "会计校验", ts_path.name,
                                   datetime.now()])

    warnings: List[str] = []
    for region, (cols, indicators, orig_cols, orig_vals, new_rows) in models.items():
        _write_back(ts, region, indicators, cols, orig_cols, orig_vals, new_rows,
                    warnings)
    stats["dedup_sheets"] = _merge_duplicate_rows(ts, models, warnings)
    stats["dedup_warnings"] = warnings
    tracked_codes = fee_codes | set(parents)
    marked_codes = 0
    for region in cfg["backfill_regions"]:
        if region not in models:
            continue
        ws = ts[region]
        _, codes = _snapshot(ws)
        for code in tracked_codes & codes.keys():
            row = codes[code]["row"]
            ws.yellow_cells.update(((row, 1), (row, 2)))
            marked_codes += 1
    stats["highlighted"] = marked_codes
    _normalize_code_column(ts)
    if "log" in ts.sheetnames:
        del ts["log"]
    with _stage_timeseries(ts, ts_path, original_rows) as saved_ts:
        try:
            issues.extend(_verify_written_values(
                saved_ts, expected_writes, tol, "会计校验", ts_path.name))
            total_issues, stats["total_bad"], stats["wl_hit"] = _check_saved_totals(
                saved_ts, base, regions, processed_periods, tol, wl,
                "会计校验", ts_path.name, pre_adjust)
            issues.extend(total_issues)
            logic_issues = _check_accounting_relationships(
                saved_ts, base, processed_periods, config_xlsx, ts_path.name)
            issues.extend(logic_issues)
            stats["logic_bad"] = len(logic_issues)
        finally:
            saved_ts.close()
        _write_result_sheet(ts, issues, "会计校验")
    stats["write_checks"] = len(expected_writes)
    stats["write_mismatches"] = sum(
        1 for issue in issues if str(issue[4]).startswith("写入核对不符"))
    stats["issues"] = len(issues)
    stats["rows"] = _issue_rows(issues, wl)
    stats["result_path"] = str(ts_path)
    stats["fee_period"] = fee_period
    return stats


def _fee_names(fee_path: Path) -> Dict[str, str]:
    """余额表：代码 → 科目名称（B 列），供补录预览显示。"""
    wb = read_workbook(fee_path)
    if not wb.worksheets:
        return {}
    ws = wb.worksheets[0]
    out: Dict[str, str] = {}
    for r in range(2, ws.max_row + 1):
        code = _code_text(ws.cell(r, 1).value)
        if code:
            out[code] = _cell_text(ws.cell(r, 2).value)
    return out
