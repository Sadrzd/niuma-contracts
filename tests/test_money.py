# -*- coding: utf-8 -*-
from core.money import fmt_amount, rmb_upper


def test_zero():
    assert rmb_upper(0) == "零元整"


def test_fen_only():
    assert rmb_upper(0.05) == "伍分", "0.05 应该是伍分"


def test_jiao_only():
    assert rmb_upper(0.5) == "伍角整"


def test_jiao_and_fen():
    assert rmb_upper(0.56) == "伍角陆分"


def test_normal_integer():
    assert rmb_upper(6630) == "陆仟陆佰叁拾元整"


def test_hundred():
    assert rmb_upper(100) == "壹佰元整"


def test_with_decimals():
    assert rmb_upper(1234.56) == "壹仟贰佰叁拾肆元伍角陆分"


def test_negative():
    assert rmb_upper(-100).startswith("负")


def test_fmt_amount():
    assert fmt_amount(6630) == "6630"
    assert fmt_amount(17750.0) == "17750"
    assert fmt_amount(1.5) == "1.5"
    assert fmt_amount(1.25) == "1.25"
