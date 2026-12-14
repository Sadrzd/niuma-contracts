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


AWARD_TEXT = (
    "中标通知书\n天津中洋建设工程有限公司：\n"
    "我们荣幸的通知贵单位，在天津市隆旭建设工程项目管理咨询有限公司举办的"
    "平台木栈道设施维修招标活动中，经过邀请比价方式，贵方被招标小组定为中标单位。\n"
    "不含税金额：148909.08元\n税率：9%\n含税合计：162388元\n"
    "施工工期：签订合同后45天内完工。\n日期：2026年12月10日"
)


def test_detect_kind_award():
    assert reader.detect_kind(AWARD_TEXT) == "award"


def test_detect_kind_cost_sheet():
    assert reader.detect_kind(COST_TEXT) == "cost_sheet"


def test_award_sentence_not_taken_as_project_name():
    parent = reader.extract_cost_sheet_info(AWARD_TEXT)["parent"]
    assert parent == "", "把“在天津市隆旭建设工程项目”这种句子残片当成工程名称了：%r" % (parent,)


def test_award_parse_fields():
    r = reader.parse_award(AWARD_TEXT)
    assert r["contractor"] == "天津中洋建设工程有限公司", r["contractor"]
    assert r["tax"] == "9"
    assert r["date"].isoformat() == "2026-12-10"
    assert "45" in (r["duration"] or "")
