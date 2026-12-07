# -*- coding: utf-8 -*-
"""时序表重复指标行合并：旧版数字代码 11001.0 ≠ 11001 造成整块副本追加。"""
from __future__ import annotations

import sys
import tempfile
from shutil import copy2
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "core" / "src"))

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

from scan2excel.fast_excel import FastWorkbook, FastWorksheet, read_workbook, write_workbook
from scan2excel.timeseries import (_code_text, _merge_duplicate_rows, _normalize_code_column,
                                   _snapshot, _write_back, load_config, run_accounting,
                                   run_treasury, restore_treasury_carryover,
                                   restore_accounting_carryover, carryover_to_timeseries, carryover_batch)


def _book(rows_by_sheet):
    book = FastWorkbook()
    for title, rows in rows_by_sheet.items():
        book.add_sheet(FastWorksheet(title, rows))
    return book


def _check_write_mode_switch(root: Path) -> None:
    region = "惠州市"
    config = root / "missing-config.xlsx"
    for runner in (run_treasury, run_accounting):
        outcomes = {}
        for modes in ((False, True), (True, False)):
            workdir = root / f"{runner.__name__}-{modes[0]}"
            workdir.mkdir()
            target = workdir / "时序.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = region
            sheet.append(["指标代码", "指标名称", "行次号", "2026.02", "2026.01"])
            sheet.append([11001, "指标", 1, None, 100])
            sheet.append(["11001.0", "重复指标", 1, 200, None])
            sheet.append(["0011001", "带前导零的指标", 2, None, 50])
            book.save(target)

            for preserve, period, code, amount in zip(
                    modes, ("2026.03", "2026.04"), ("11001.0", 11001), (300, 400)):
                source = root / f"{period} {region}.xlsx"
                book = Workbook()
                book.active.append(["指标代码", "指标名称", "行序号", "余额"])
                book.active.append([code, "指标", 1, amount])
                book.save(source)

                member_source = root / f"{period} 市本部.xlsx"
                book = Workbook()
                book.active.append(["指标代码", "指标名称", "行序号", "余额"])
                book.active.append(["11001", "指标", 1, amount - 20])
                book.save(member_source)

                args = (None, False) if runner is run_accounting else ()
                stats = runner(target, [source, member_source], config, *args,
                               preserve_format=preserve)
                assert (stats["write_checks"], stats["write_mismatches"]) == (2, 0), stats
                assert stats["total_bad"] == 1, stats
                saved = load_workbook(target)
                try:
                    sheet = saved[region]
                    assert sheet.max_row == 3
                    assert sheet.sheet_view.showZeros is False
                    assert sheet["A2"].value == "11001" and sheet["A2"].data_type == "s"
                    assert sheet["A3"].value == "0011001" and sheet["A3"].data_type == "s"
                    assert [cell.value for cell in sheet[1]][3:5] == ["2026.01.31", "2026.02"]
                    assert sheet["D2"].value == 100 and sheet["E2"].value == 200
                    assert sheet["F2"].value == 300
                    if period == "2026.04":
                        assert sheet["G2"].value == 400
                    if preserve:
                        assert sheet["A2"].number_format == sheet["A3"].number_format == "@"
                    result = saved["校验结果"]
                    assert result.max_row > 1
                    # 第 13 列是执行时间，其他业务字段逐行比较。
                    details = {
                        name: list(saved[name].values)
                        for name in (region, "市本部")
                    }
                    issues = list(result.iter_rows(max_col=12, values_only=True))
                    counts = tuple(stats[name] for name in (
                        "issues", "total_bad", "no_data_bad", "wl_hit",
                        "write_checks", "write_mismatches"))
                    outcome = (details, issues, counts)
                    if period in outcomes:
                        assert outcome == outcomes[period], (runner.__name__, period, outcome)
                    else:
                        outcomes[period] = outcome
                finally:
                    saved.close()


def _check_treasury_carryover(root: Path) -> None:
    path = root / "carryover.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["指标代码", "指标名称", "行次号", "1月1日", "11月30日"])
    sheet.append([11345, "", 1, 0, 42])
    sheet.append([11346, "", 2, 0, 83])
    sheet.append([11601, "", 3, 0, 21])
    sheet.append([11602, "", 4, 0, 15])
    sheet.append(["11348.0", "", 5, "1,100.25", 1000])
    sheet.append([11349, "", 6, 30, 50])
    sheet.append([11604, "", 7, 10, 10])
    sheet.append([11605, "", 8, 75, 60])
    book.save(path)
    book.close()

    for _ in range(2):
        report = restore_treasury_carryover(path)
        assert report["column"] == "F"
        assert len(report["rows"]) == 3
    saved = load_workbook(path)
    sheet = saved.active
    assert sheet.max_column == 6
    assert [sheet.cell(row, 6).value for row in range(2, 6)] == [100.25, -20, None, 15]
    assert (sheet["D6"].value, sheet["E6"].value) == ("1,100.25", 1000)
    sheet["E6"] = None
    saved.save(path)
    saved.close()
    original = path.read_bytes()
    try:
        restore_treasury_carryover(path)
    except ValueError as exc:
        assert "E6" in str(exc)
    else:
        raise AssertionError("空余额应报告错误")
    assert path.read_bytes() == original

    saved = load_workbook(path)
    sheet = saved.active
    sheet.delete_cols(6)
    for row in range(6, 10):
        sheet.cell(row, 5).value = sheet.cell(row, 4).value
    saved.save(path)
    saved.close()
    original = path.read_bytes()
    assert restore_treasury_carryover(path)["rows"] == []
    assert path.read_bytes() == original

    saved = load_workbook(path)
    saved.active["D6"] = 1100
    saved.active["E6"] = 1000
    saved.active.append([11901, "测试收入", 9, 0, 42])
    saved.active.append([11902, "测试支出", 10, 0, 15])
    saved.active.append([11364, "财务支出", 11, 0, 57])
    saved.active.append([11001, "资产合计", 12, 200, 200])
    saved.active.append([11623, "本年利润", 13, 40, 7])
    saved.save(path)
    saved.close()
    config = root / "carryover-config.xlsx"
    book = Workbook()
    book.active.title = "会计损益映射"
    book.active.append(["名称", "目标代码"])
    book.active.append(["测试收入", 11901])
    book.active.append(["测试支出", "11902.0", None, "C"])
    book.active["F1"] = "本年利润取数单元格"
    book.active["F2"] = "D4"
    sums = book.create_sheet("会计结转加总")
    sums.append(["母项", "子项", "系数", None, None, "关系"])
    sums.append(["11001", "11364", 1])
    sums.append(["11001", "11345", 1])
    sums.append(["11001", "11348", 1])
    sums.append(["11364", "11901", 1])
    sums.append(["11364", "11902", 1])
    sums.append(["11001", "11901", None, None, None, "其中"])

    book.save(config)
    book.close()
    profit = root / "profit.xlsx"
    book = Workbook()
    book.active.append(["测试支出", 999, -12.50])
    book.active.append(["测试收入", 30.25])
    book.active.append(["未配置名称", 99])
    book.active.append(["利润（亏损）", 999, None, 40])
    book.save(profit)
    book.close()
    report = restore_accounting_carryover(path, profit, config)
    assert len(report["rows"]) == 7
    assert report["profit_check"]["status"] == "ok" and report["profit_check"]["cell"] == "D4"
    assert report["recalculated"] == ["11364", "11001"]
    assert report["checks"] == [
        {"parent": "11001", "difference": "0", "ok": True},
        {"parent": "11364", "difference": "0", "ok": True},
        {"parent": "11001 ≥ 11901（其中）", "difference": "1087.5", "ok": True},
    ], report
    saved = load_workbook(path)
    assert saved.active["F2"].value == 100
    assert saved.active["F10"].value == 30.25
    assert saved.active["F11"].value == -12.5
    assert saved.active["D10"].value == 0
    assert saved.active["F6"].value == 1000
    assert saved.active["F12"].value == 17.75
    assert saved.active["F13"].value == 1117.75
    assert saved.active["F14"].value == 0
    saved.active["E14"] = 0
    saved.save(path)
    saved.close()
    book = load_workbook(profit)
    book.active.delete_rows(2)
    book.save(profit)
    book.close()
    original = path.read_bytes()
    try:
        restore_accounting_carryover(path, profit, config)
    except ValueError as exc:
        assert "测试收入" in str(exc)
    else:
        raise AssertionError("已配置的损益指标缺失应报告错误")
    assert path.read_bytes() == original

    book = load_workbook(profit)
    book.active.append(["测试收入", 30.25])
    book.save(profit)
    book.close()
    for accounting in (False, True):
        target = root / f"carryover-history-{accounting}.xlsx"
        book = Workbook()
        ws = book.active
        ws.title = "惠州市"
        ws.append(["指标代码", "指标名称", "行次", "2026.11", "2027.01", "2026.12", "2027-01-01"])
        source_book = load_workbook(path, data_only=True)
        for code, name, rowidx, _, november in source_book.active.iter_rows(
                min_row=2, max_col=5, values_only=True):
            ws.append([code, name, rowidx, november, 123, 456])
        source_book.close()
        ws["E2"].fill = PatternFill("solid", fgColor="FFFF00")
        ws.column_dimensions["E"].width = 22
        book.save(target)
        book.close()
        original = target.read_bytes()
        args = (path, target, 2026, "惠州市", config, profit if accounting else None)
        preview = carryover_to_timeseries(*args)
        assert not preview["written"] and target.read_bytes() == original
        assert preview["carryover_indicators"] == (["11348", "11623"] if accounting else ["11348"])
        if accounting:
            closing = {item["parent"]: item for item in preview["checks"]}
            opening = {item["parent"]: item for item in preview["opening_checks"]}
            assert closing.keys() == opening.keys()
            assert closing["11001"]["ok"] and not opening["11001"]["ok"]

        assert any(item["code"] == "11345" and item["period"] == "2026.12"
                   for item in preview["overwrite"])
        assert carryover_to_timeseries(*args, confirmation=preview["confirmation"])["written"]
        try:
            carryover_to_timeseries(*args, confirmation=preview["confirmation"])
        except ValueError as exc:
            assert "重新预览" in str(exc)
        else:
            raise AssertionError("旧预览不应允许写入")
        saved = load_workbook(target)
        ws = saved["惠州市"]
        assert [cell.value for cell in ws[1]][3:] == ["2026.11", "2026.12", "2027.01.01", "2027.01.31"]
        assert ws["E2"].value == 100 and ws["F2"].value == 0 and ws["G2"].value == 123
        assert ws["G2"].fill.fgColor.rgb == "00FFFF00" and ws.column_dimensions["G"].width == 22
        assert ws["E2"].fill.fgColor.rgb == "FFFFFF00"
        assert ws["F2"].fill.patternType is None
        assert ws.sheet_view.showZeros is False
        if accounting:
            assert ws["E6"].value == 1000 and ws["F6"].value == 1100
            assert ws["E13"].value == 1117.75 and ws["F13"].value == 200
            assert ws["E14"].value == 0 and ws["F14"].value == 40
            ws["D14"] = 7
            saved.save(target)
        saved.close()
        if accounting:
            decision = carryover_to_timeseries(*args)
            assert decision["requires_profit_choice"] and float(decision["previous_profit"]) == 7
            chosen = carryover_to_timeseries(*args, profit_choice="3.25")
            assert any(row["code"] == "11623" and row["value"] == "3.25" for row in chosen["rows"])
            assert carryover_to_timeseries(
                *args, confirmation=chosen["confirmation"], profit_choice="3.25")["written"]
            refreshed = load_workbook(target)
            assert refreshed["惠州市"]["E14"].value == 3.25
            assert refreshed["惠州市"]["F14"].value == 40
            refreshed.close()

    city = root / "2026.12 惠州市.xlsx"
    copy2(path, city)
    county = root / "2026.12 市本部.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["指标代码", "名称", "行序号", "余额"])
    for code in (11345, 11346, 11601, 11602, 11348, 11349, 11604, 11605):
        sheet.append([code, str(code), code, 0])
    sheet.append([11001, "资产合计", 1, 7])
    book.save(county)
    book.close()
    book = load_workbook(config)
    rules = book.create_sheet("地区规则")
    rules.append(["地区", "关键词", "角色", "不应有数"])
    rules.append(["惠州市", "惠州市", "base", "否"])
    rules.append(["市本部", "市本部", "member", "否"])
    white = book.create_sheet("白名单")
    white.append(["分类", "国库", "", "分类", "会计", "国库结转还原白名单", "会计结转还原白名单"])
    white.append(["", 99999, "", "", 99999, "11001.0", 11001])
    book.save(config)
    book.close()
    cfg = load_config(config)
    assert cfg["whitelist"] == {"国库": {"99999"}, "会计": {"99999"}}
    assert cfg["carryover_whitelist"] == {"国库": {"11001"}, "会计": {"11001"}}

    for accounting in (False, True):
        target = root / f"batch-{accounting}.xlsx"
        book = Workbook()
        county_sheet = book.active
        county_sheet.title = "市本部"
        county_sheet.append(["指标代码", "名称", "行序号", "2026.11"])
        for code in (11345, 11346, 11601, 11602, 11348, 11349, 11604, 11605, 11001):
            county_sheet.append([code, str(code), code, 0])
        city_sheet = book.create_sheet("惠州市")
        city_sheet.append(["指标代码", "名称", "行序号", "2026.11"])
        city_book = load_workbook(city, read_only=True)
        for code, name, seq, _, prior in city_book.active.iter_rows(min_row=2, max_col=5, values_only=True):
            city_sheet.append([code, name, seq, prior])
        city_book.close()
        book.save(target)
        book.close()

        args = ([city, county], target, 2026, "惠州市", config,
                profit if accounting else None, ["惠州市"])
        original = target.read_bytes()
        preview = carryover_batch(*args)
        assert target.read_bytes() == original
        assert [source["validation_only"] for source in preview["sources"]] == [False, True]
        assert all(total["checked"] and total["whitelist_hits"] == 1
                   for total in preview["regional_totals"]), preview["regional_totals"]
        assert carryover_batch(*args, confirmation=preview["confirmation"])["written"]
        final = load_workbook(target, read_only=True)
        assert ["2026.11", "2026.12", "2027.01.01"] == list(next(final["惠州市"].values))[3:6]
        assert ["2026.11"] == list(next(final["市本部"].values))[3:]
        final.close()


def _check_monthly_backfill_highlighting(root: Path) -> None:
    def save(path, rows):
        book = Workbook()
        for row in rows:
            book.active.append(row)
        book.save(path)
        book.close()

    for preserve in (False, True):
        directory = root / f"highlight-{preserve}"
        directory.mkdir()
        target = directory / "时序.xlsx"
        config = directory / "missing-config.xlsx"
        fee = directory / "费用表.xlsx"
        source = directory / "2026.02 惠州市.xlsx"
        save(fee, [
            ["费用"], ["2026年2月"],
            [512, None, None, None, None, None, 12],
            [513, None, None, None, None, None, 0],
        ])
        rows = [["指标代码", "名称", "行序号", "余额"],
                [11367, "人员经费支出", 1, 0],
                [11368, "公用经费支出", 2, 0],
                [11364, "财务支出", 3, 20],
                [11001, "资产合计", 4, 100],
                [11002, "贵金属", 5, 5]]
        save(source, rows)
        stats = run_accounting(target, [source], config, fee, True, preserve_format=preserve)
        assert stats["highlighted"] == 4

        older = directory / "2026.01 惠州市.xlsx"
        save(older, rows)
        run_accounting(target, [older], config, None, False, preserve_format=preserve)
        output = load_workbook(target)
        try:
            sheet = output["惠州市"]
            assert (sheet["D1"].value, sheet["E1"].value) == ("2026.01.31", "2026.02")
            assert [sheet[f"E{row}"].value for row in range(2, 7)] == [12, 0, 32, 112, 5]
            for col in ("A", "B"):
                marked = {row for row in range(2, 7) if sheet[f"{col}{row}"].fill.fgColor.rgb == "FFFFFF00"}
                assert marked == {2, 3, 4, 5}, (preserve, col, marked)
            assert all(sheet[f"{col}{row}"].fill.patternType is None
                       for col in ("D", "E") for row in range(2, 7))
        finally:
            output.close()


def main() -> int:
    with tempfile.TemporaryDirectory() as td:
        root = Path(td)

        # 首行 1-3 月有数，表尾副本行只有 2026.10（旧版追加的形态）
        rows = [["指标代码", "指标名称", "行次号", "2026.01", "2026.02", "2026.03", "2026.10"],
                [11001, "一、资产合计", 1, 100.0, 200.0, 300.0, None],
                [11002, "（一）贵金属", 2, 0, 0, 0, None],
                ["1123P", "7.中央应急流动性借款", 227, 0, 0, 0, None],
                ["11001", "一、资产合计", "1", None, None, None, 999.0],
                ["11002", "（一）贵金属", "2", None, None, None, 0],
                ["1123P", "7.中央应急流动性借款", "227", None, None, None, 0],
                ["11632", "（二十六）调平项（县级专用）", "1159", None, None, None, 0]]
        book = _book({"惠州市": rows, "校验结果": [["月份"], ["2026.10"]]})

        ws = book["惠州市"]
        cols, indicators = _snapshot(ws)
        assert len(indicators) == 4, indicators.keys()
        assert indicators["11001"]["dups"] == [5]
        assert indicators["11001"]["vals"][7] == 999.0
        assert indicators["11001"]["own"][4] == 100.0
        assert indicators["11001"]["name"] == "一、资产合计"

        orig_vals = {c: dict(i.get("own", i["vals"])) for c, i in indicators.items()}
        _write_back(book, "惠州市", indicators, cols, dict(cols), orig_vals, [])

        assert book["惠州市"].max_row == 5, book["惠州市"].rows
        merged = book["惠州市"].rows
        # 已有行的代码统一成文本（补录后代码不再变数值），副本行的非空格合并进来
        assert merged[1] == ["11001", "一、资产合计", 1, 100.0, 200.0, 300.0, 999.0], merged[1]
        assert merged[2] == ["11002", "（一）贵金属", 2, 0, 0, 0, 0], merged[2]
        assert merged[3] == ["1123P", "7.中央应急流动性借款", 227, 0, 0, 0, 0], merged[3]
        assert merged[4][0] == "11632" and merged[4][3:] == [None, None, None, 0], merged[4]

        # 未参与本次归集的 sheet 也要清理（只给了一个地区源文件的情况）
        book2 = _book({"惠州市": [["指标代码", "指标名称", "行次号", "2026.01"]],
                       "市本部": [["指标代码", "指标名称", "行次号", "2026.01", "2026.10"],
                                 [11001, "一、资产合计", 1, 5.0, None],
                                 ["11001", "一、资产合计", "1", None, 7.0]],
                       "校验结果": [["月份"]]})
        cleaned = _merge_duplicate_rows(book2, {})
        assert cleaned == ["市本部"], cleaned
        assert book2["市本部"].max_row == 2
        assert book2["市本部"].rows[1] == ["11001", "一、资产合计", 1, 5.0, 7.0]

        # 落盘后读回：代码是文本、无重复、值不变（两种引擎各验一次）
        out = root / "dedup.xlsx"
        write_workbook(out, book, backend="compat")
        for backend in ("compat", "fast"):
            try:
                saved = read_workbook(out, backend=backend)
            except Exception as exc:  # fast 引擎需要 calamine 元数据，缺失时跳过
                print(f"skip {backend}: {exc}")
                continue
            saved_rows = list(saved["惠州市"].iter_rows(values_only=True))
            codes = [str(row[0]).strip() for row in saved_rows[1:]]
            assert len(codes) == len(set(codes)), codes
            assert saved_rows[1][6] == 999.0, saved_rows[1]

        # 指标代码列：补录/归集后必须仍是文本，并挂 "@" 列格式
        text_book = _book({"惠州市": [["指标代码", "指标名称", "行次号", "2026.10"],
                                     [11001, "一、资产合计", 1, 5.0],
                                     ["1123P", "7.中央应急流动性借款", 227, 0]]})
        done = _normalize_code_column(text_book)
        assert done == ["惠州市"], done
        assert text_book["惠州市"].text_columns == {1}
        assert all(isinstance(text_book["惠州市"].cell(r, 1).value, str)
                   for r in (2, 3))

        text_out = root / "text_codes.xlsx"
        for backend in ("compat", "fast"):
            write_workbook(text_out, text_book, backend=backend)
            from python_calamine import CalamineWorkbook
            with CalamineWorkbook.from_path(text_out) as raw:
                raw_rows = raw.get_sheet_by_name("惠州市").to_python(skip_empty_area=False)
            assert raw_rows[1][0] == "11001", raw_rows[1]
            assert raw_rows[2][0] == "1123P", raw_rows[2]

        # 配置表里的代码被用户设成数值时，白名单/补录映射/父项都要照样命中
        cfg_book = FastWorkbook()
        cfg_book.add_sheet(FastWorksheet("归集配置", [
            ["配置项", "值"], ["容差", 0.01], ["补录父项", "11364;11001"]]))
        cfg_book.add_sheet(FastWorksheet("补录映射", [
            ["指标代码", "余额表代码", "取数列"], [11367, 512, 7]]))
        cfg_book.add_sheet(FastWorksheet("白名单", [
            ["国库配置项", "国库白名单", "", "会计配置项", "会计白名单"],
            ["", 11600, "", "", 11348],
            ["", "11362", "", "", 11001]]))
        cfg_path = root / "config_numeric.xlsx"
        write_workbook(cfg_path, cfg_book, backend="compat")
        cfg = load_config(cfg_path)
        assert cfg["whitelist"]["国库"] == {"11600", "11362"}, cfg["whitelist"]["国库"]
        assert cfg["whitelist"]["会计"] == {"11348", "11001"}, cfg["whitelist"]["会计"]
        assert cfg["backfill_map"] == [("11367", "512", 7)], cfg["backfill_map"]
        assert cfg["backfill_parents"] == "11364;11001", cfg["backfill_parents"]

        for raw, want in ((11600, "11600"), (11600.0, "11600"), ("11600", "11600"),
                          ("11600.0", "11600"), (" 11600 ", "11600"),
                          (None, ""), ("1123P", "1123P")):
            assert _code_text(raw) == want, (raw, _code_text(raw))

        _check_write_mode_switch(root)
        _check_treasury_carryover(root)
        _check_monthly_backfill_highlighting(root)

    print("test_timeseries_dedup OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
