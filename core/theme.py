# -*- coding: utf-8 -*-
"""按当地日出/日落自动切换浅色/深色配色（KernelSU 那种观感）。"""
import math
from datetime import date, datetime, timedelta

# 天津武清
LAT, LON, TZ = 39.38, 117.05, 8.0

LIGHT = {
    "name": "light",
    "BG": "#F6F8FB",
    "CARD": "#E3EDFB",
    "CARD2": "#EEF3FB",
    "SURFACE": "#FFFFFF",
    "TEXT": "#1B1C1E",
    "HINT": "#6B7280",
    "BORDER": "#D6DFEC",
    "PRIMARY": "#3B6FC4",
    "PRIMARY_D": "#2E5CA6",
    "NAV_ON_BG": "#D8E6FA",
    "NAV_ON_FG": "#1F4B8F",
    "NAV_FG": "#4B5563",
    "NAV_HOVER": "#E7EFFA",
    "HEAD": "#EDF3FB",
    "HEAD_FG": "#4B5563",
    "SEL": "#CFE1F9",
    "BTN": "#EEF2F8",
    "BTN_HOVER": "#E2E9F3",
    "ACCENT_FG": "#FFFFFF",
    "SCROLL": "#C9D3E0",
    "TROUGH": "#EEF1F5",
}

DARK = {
    "name": "dark",
    "BG": "#101214",
    "CARD": "#1F2429",
    "CARD2": "#262C33",
    "SURFACE": "#171B1F",
    "TEXT": "#E4E7EA",
    "HINT": "#9AA3AD",
    "BORDER": "#2C333A",
    "PRIMARY": "#A8C7FA",
    "PRIMARY_D": "#8FB4F0",
    "NAV_ON_BG": "#2A3440",
    "NAV_ON_FG": "#A8C7FA",
    "NAV_FG": "#AEB6BF",
    "NAV_HOVER": "#232A31",
    "HEAD": "#232A31",
    "HEAD_FG": "#B7BFC8",
    "SEL": "#33465F",
    "BTN": "#242A30",
    "BTN_HOVER": "#2E353C",
    "ACCENT_FG": "#0B1B2B",
    "SCROLL": "#3A424A",
    "TROUGH": "#14181C",
}


def _sun_times(day=None, lat=LAT, lon=LON, tz=TZ):
    """返回 (日出, 日落) 的小时数（本地时间）；极昼/极夜返回 (0, 24)。"""
    day = day or date.today()
    n = day.timetuple().tm_yday
    lng_hour = lon / 15.0

    def event(rising):
        t = n + ((6 if rising else 18) - lng_hour) / 24.0
        m = 0.9856 * t - 3.289
        l = (m + 1.916 * math.sin(math.radians(m))
             + 0.020 * math.sin(math.radians(2 * m)) + 282.634) % 360
        ra = math.degrees(math.atan(0.91764 * math.tan(math.radians(l)))) % 360
        lq = (math.floor(l / 90)) * 90
        raq = (math.floor(ra / 90)) * 90
        ra = (ra + (lq - raq)) / 15.0
        sin_dec = 0.39782 * math.sin(math.radians(l))
        cos_dec = math.cos(math.asin(sin_dec))
        cos_h = ((math.cos(math.radians(90.833)) - sin_dec * math.sin(math.radians(lat)))
                 / (cos_dec * math.cos(math.radians(lat))))
        if cos_h > 1:
            return 0.0 if rising else 24.0
        if cos_h < -1:
            return 0.0
        h = (360 - math.degrees(math.acos(cos_h))) if rising else math.degrees(math.acos(cos_h))
        h /= 15.0
        tt = h + ra - 0.06571 * t - 6.622
        ut = (tt - lng_hour) % 24
        return (ut + tz) % 24

    return event(True), event(False)


def is_night(now=None):
    now = now or datetime.now()
    rise, set_ = _sun_times(now.date())
    h = now.hour + now.minute / 60.0
    return h < rise or h >= set_


def palette(now=None, mode="auto"):
    """mode: auto / light / dark"""
    if mode == "light":
        return dict(LIGHT)
    if mode == "dark":
        return dict(DARK)
    return dict(DARK if is_night(now) else LIGHT)


def current_sun_info():
    rise, set_ = _sun_times()
    def fmt(h):
        hh = int(h)
        mm = int(round((h - hh) * 60))
        if mm == 60:
            hh, mm = (hh + 1) % 24, 0
        return f"{hh:02d}:{mm:02d}"
    return fmt(rise), fmt(set_)
