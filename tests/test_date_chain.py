# -*- coding: utf-8 -*-
"""日期链边界。"""
from datetime import date, datetime

from core.models import ProjectData, duration_days, parse_date, to_workday


def test_parse_date_returns_date_when_given_datetime():
    d = parse_date(datetime(2026, 12, 1, 9, 30))
    assert type(d) is date, "应返回 date，实际 %r" % (type(d),)


def test_parse_date_strings():
    assert parse_date("2026-12-01") == date(2026, 12, 1)
    assert parse_date("2026/12/01") == date(2026, 12, 1)
    assert parse_date("2026年12月1日") == date(2026, 12, 1)
    assert parse_date("") is None
    assert parse_date("不是日期") is None


def test_duration_days_variants():
    assert duration_days("签订合同后10天内完工") == 10
    assert duration_days("15个工作日") == 15
    assert duration_days("2周") == 14
    assert duration_days("1个月") == 30
    assert duration_days("二十天") == 20
    assert duration_days("0天") == 0
    assert duration_days("尽快") is None
    assert duration_days("") is None


def test_duration_days_prefers_number_near_finish():
    assert duration_days("签后5天进场，30天内完工") == 30


def test_chain_happy_path():
    p = ProjectData(project_name="x", seal_bid_date=date(2026, 11, 25),
                    sign_date=date(2026, 12, 1), duration="签订合同后10天内完工")
    assert p.chain_apply == date(2026, 11, 26)
    assert p.chain_start == date(2026, 12, 2)
    assert p.chain_end == date(2026, 12, 11)


def test_chain_award_same_day_mode():
    p = ProjectData(project_name="x", seal_bid_date=date(2026, 11, 25),
                    apply_date_mode="award")
    assert p.chain_apply == date(2026, 11, 25)


def test_chain_manual_empty_returns_none():
    p = ProjectData(project_name="x", seal_bid_date=date(2026, 11, 25),
                    apply_date_mode="manual", seal_date=None)
    assert p.chain_apply is None, "手动模式清空后不该偷偷算日期"


def test_chain_manual_value_kept_as_is():
    p = ProjectData(project_name="x", seal_bid_date=date(2026, 11, 25),
                    apply_date_mode="manual", seal_date=date(2026, 12, 8))
    assert p.chain_apply == date(2026, 12, 8)


def test_manual_start_date_wins():
    p = ProjectData(project_name="x", seal_bid_date=date(2026, 11, 25),
                    sign_date=date(2026, 12, 1), start_date=date(2027, 1, 20),
                    manual_fields=["start_date"])
    assert p.chain_start == date(2027, 1, 20), "手改的开工日期被覆盖了"


def test_manual_end_date_wins():
    p = ProjectData(project_name="x", seal_bid_date=date(2026, 11, 25),
                    sign_date=date(2026, 12, 1), end_date=date(2027, 2, 1),
                    manual_fields=["end_date"])
    assert p.chain_end == date(2027, 2, 1)


def test_sign_not_after_award_falls_back():
    p = ProjectData(project_name="x", seal_bid_date=date(2026, 11, 25),
                    sign_date=date(2026, 11, 25), start_date=date(2026, 12, 5))
    assert p.chain_start == date(2026, 12, 5), "签订日早于中标日时应退回手填开工日"


def test_weekend_shifts_forward():
    assert to_workday(date(2026, 11, 28)) == date(2026, 11, 30)
    assert to_workday(date(2026, 11, 29)) == date(2026, 11, 30)


def test_weekend_sign_start_is_workday():
    p = ProjectData(project_name="x", seal_bid_date=date(2026, 11, 20),
                    sign_date=date(2026, 11, 28))
    st = p.chain_start
    assert st.weekday() < 5, "开工日期不该落在周末"
    assert st == date(2026, 11, 30)


def test_unknown_duration_does_not_force_ten_days():
    p = ProjectData(project_name="x", seal_bid_date=date(2026, 11, 25),
                    sign_date=date(2026, 12, 1), duration="尽快",
                    end_date=date(2027, 3, 1))
    assert p.chain_end == date(2027, 3, 1), "工期认不出来时不能硬塞 10 天"


def test_service_period_uses_chain_dates():
    p = ProjectData(sign_date=date(2026, 12, 1), duration="签订合同后5天内完工")
    assert p.tokens()["服务期间"] == "2026年12月2日 至 2026年12月6日"


def test_service_period_empty_without_sign():
    p = ProjectData(duration="签订合同后5天内完工")
    assert p.tokens()["服务期间"] == "", "没签合同就没法推服务期间"
