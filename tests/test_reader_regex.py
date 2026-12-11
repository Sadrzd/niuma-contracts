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
