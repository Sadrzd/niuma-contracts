# -*- coding: utf-8 -*-
from datetime import date

from core import reader

COST_TEXT = (
    "工程施工费用核算表\n"
    "工程名称：景观河道绿化管护项目\n"
    "不含税金额：16745.28元\n"
    "税率：6%\n"
    "含税合计：17750元\n"
    "施工内容：含公共卫生间维修及篮球场地翻新等工程范围内全部工作内容"
    "且包含施工所需全部安措费。"
)


def test_cost_amount_prefers_tax_included():
    info = reader.extract_cost_sheet_info(COST_TEXT)
    assert info["amount"] == 17750.0, "取成了不含税金额：%r" % (info["amount"],)


def test_cost_tax_rate():
    assert reader.extract_cost_sheet_info(COST_TEXT)["tax"] == "6"


def test_cost_content_not_swallow_from_tax_line():
    content = reader.extract_cost_sheet_info(COST_TEXT)["content"]
    assert content.startswith("含"), content
    assert "含税合计" not in content, "工程内容把含税合计那行吞进来了"


def test_cost_parent_without_label():
    parent = reader.extract_cost_sheet_info(COST_TEXT)["parent"]
    assert parent == "景观河道绿化管护项目", repr(parent)


def test_paren_dash_fixed():
    assert reader._fix_paren_dash("（振华桥一京津高速）") == "（振华桥-京津高速）"


def test_paren_dash_keeps_normal_words():
    assert reader._fix_paren_dash("（第一排污口）") == "（第一排污口）"
    assert reader._fix_paren_dash("（统一管理）") == "（统一管理）"


def test_clean_ocr_dead_code():
    assert reader._clean_ocr("丨程") == "工程"


def test_award_amount_wan():
    r = reader.parse_award("中标通知书\n某某有限公司：\n含税合计：12.5万元")
    assert r["amount"] == 125000.0, r


def test_award_basic_fields():
    r = reader.parse_award(
        "中标通知书\n天津市佳亿恒科技有限公司：\n"
        "含税合计：17750元\n税率：6%\n日期：2026年11月25日")
    assert r["contractor"] == "天津市佳亿恒科技有限公司"
    assert r["amount"] == 17750.0
    assert r["tax"] == "6"
    assert r["date"] == date(2026, 11, 25)


def test_paren_dash_halfwidth_keeps_normal_words():
    assert reader._fix_paren_dash("(第一排污口)") == "(第一排污口)"
    assert reader._fix_paren_dash("(统一管理)") == "(统一管理)"
    assert reader._fix_paren_dash("(振华桥-京津高速)") == "(振华桥-京津高速)"
    assert reader._fix_paren_dash("(振华桥一京津高速)") == "(振华桥-京津高速)"


def test_clean_ocr_year_and_spaced_num():
    assert reader._clean_ocr("2O26年 含税合汁：17 750. 00元") == "2026年 含税合计：17750.00元"
    assert reader._clean_ocr("2o26年 北运问") == "2026年 北运河"


def test_award_prefers_last_date():
    r = reader.parse_award(
        "中标通知书\n招标日期：2026年11月1日\n"
        "天津市佳亿恒科技有限公司：\n含税合计：17750元\n"
        "日期：2026年11月25日")
    assert r["date"] == date(2026, 11, 25), "应取文末落款日而非正文招标日：%r" % (r["date"],)


def test_award_amount_out_of_range_filtered():
    r = reader.parse_award("中标通知书\n某某有限公司：\n含税合计：999999999元")
    assert r["amount"] is None, "超过 1e8 的金额应被过滤：%r" % (r["amount"],)


def test_cost_amount_fallback_from_excl_tax():
    text = ("工程施工费用核算表\n"
            "工程名称：景观河道绿化管护项目\n"
            "不含税金额：16745.28元\n"
            "税率：6%\n"
            "施工内容：含公共卫生间维修等工程范围内全部工作内容且包含施工所需全部安措费。")
    info = reader.extract_cost_sheet_info(text)
    assert info.get("amount") == 17750.0, "不含税+税率齐全时应兜底推算含税合计：%r" % (info.get("amount"),)


def test_parse_number_variants():
    assert reader.parse_number("1489099，08") == 1489099.08
    assert reader.parse_number("1,489,099.08") == 1489099.08
    assert reader.parse_number("1623") == 1623.0
    assert reader.parse_number("") is None


def test_amount_mismatch_detected():
    bad, exp = reader.amount_mismatch(1623, 1489099.08, "9")
    assert bad is True
    assert exp == 1623118.0


def test_amount_consistent_when_numbers_agree():
    bad, exp = reader.amount_mismatch(17750, 16745.28, "6")
    assert bad is False
    assert exp == 17750.0


def test_award_reads_untaxed():
    r = reader.parse_award(
        "中标通知书\n天津中洋建设工程有限公司：\n"
        "不含税金额：1489099，08 元\n税率：9％\n含税合计：1623H8 元")
    assert r["untaxed"] == 1489099.08
    assert reader.amount_mismatch(r["amount"], r["untaxed"], r["tax"])[0] is True


# 一个工作簿里三张清单：以前只取行数最多的一张
TABLE1 = [["序号", "设施类别", "单位", "工程量", "单价", "金额"],
          ["1", "木栈桥防护栏杆", "m", "311.6", "285", "88806"],
          ["2", "木栈桥防护栏杆", "m", "104.8", "285", "29868"],
          ["", "", "", "", "", ""],
          ["", "", "", "", "770434.5", "770434.5"]]
TABLE2 = [["序号", "设施类别", "单位", "工程量", "单价", "金额"],
          ["1", "木栈桥及平台地面", "㎡", "481", "158", "75998"],
          ["2", "木栈桥及平台地面", "㎡", "333.2", "158", "52645.6"]]
TABLE3 = [["序号", "设施类别", "单位", "工程量", "单价", "金额"],
          ["1", "观景亭", "㎡", "80", "49.21875", "3937.5"],
          ["2", "木栈桥及平台地面", "㎡", "216.2", "20", "4324"]]


def test_multi_sheet_rows_merged():
    rows, how = reader.parse_price_table([TABLE1, TABLE2, TABLE3])
    assert len(rows) == 6, "三张表应该合并成 6 行，实际 %d 行" % len(rows)
    assert "3 个表合并" in how, how


def test_multi_sheet_total_recomputed():
    import os as _os, tempfile
    rows, how = reader.parse_price_table([TABLE1, TABLE2, TABLE3])
    expect = round(311.6 * 285 + 104.8 * 285 + 481 * 158 + 333.2 * 158
                   + 80 * 49.21875 + 216.2 * 20, 2)
    got = round(sum(float(r["qty"]) * float(r["price"]) for r in rows), 2)
    assert got == expect, (got, expect)


def test_duplicate_rows_within_one_sheet_kept():
    tb = [["序号", "设施类别", "单位", "工程量", "单价", "金额"],
          ["1", "木栈桥防护栏杆", "m", "72.6", "280", "20328"],
          ["2", "木栈桥防护栏杆", "m", "72.6", "280", "20328"]]
    rows, _ = reader.parse_price_table([tb])
    assert len(rows) == 2, "同规格不同位置的两行不该被合并，实际 %d 行" % len(rows)
