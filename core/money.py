# -*- coding: utf-8 -*-
"""人民币金额大写转换。"""
from decimal import Decimal, ROUND_HALF_UP

DIGITS = "零壹贰叁肆伍陆柒捌玖"
UNITS = ["", "拾", "佰", "仟"]
BIG = ["", "万", "亿", "万亿", "兆"]


def _four(n: int) -> str:
    """0 < n < 10000 的四位节大写。"""
    s = str(n)
    L = len(s)
    out = []
    zero_flag = False
    for i, ch in enumerate(s):
        d = int(ch)
        pos = L - 1 - i
        if d == 0:
            zero_flag = True
            continue
        if zero_flag and out:
            out.append("零")
        zero_flag = False
        out.append(DIGITS[d])
        out.append(UNITS[pos])
    return "".join(out)


def _int_upper(n: int) -> str:
    """非负整数部分大写（不含'元'）。"""
    if n == 0:
        return "零"
    s = str(n)
    # 从右往左每 4 位一节
    groups = []
    while s:
        groups.append(int(s[-4:]))
        s = s[:-4]
    out = []
    prev_low_digit = None
    for idx in range(len(groups) - 1, -1, -1):
        g = groups[idx]
        if g == 0:
            if prev_low_digit is not None:
                prev_low_digit = 0
            continue
        if out and (g < 1000 or prev_low_digit == 0):
            if out[-1] != "零":
                out.append("零")
        out.append(_four(g))
        out.append(BIG[idx])
        prev_low_digit = g % 10
    if not out:
        return "零"
    return "".join(out)


def rmb_upper(value) -> str:
    """把金额转成中文大写，如 6630 -> 陆仟陆佰叁拾元整。"""
    try:
        d = Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    except Exception:
        return ""
    sign = ""
    if d < 0:
        sign = "负"
        d = -d
    int_part = int(d)
    cents = int((d - int_part) * 100 + Decimal("0.5"))
    jiao, fen = divmod(cents, 10)

    if int_part == 0 and jiao == 0 and fen == 0:
        return "零元整"

    res = sign
    if int_part > 0:
        res += _int_upper(int_part) + "元"

    if jiao == 0 and fen == 0:
        return res + "整"

    if jiao > 0:
        res += DIGITS[jiao] + "角"
    elif int_part > 0:
        res += "零"

    if fen > 0:
        res += DIGITS[fen] + "分"
    else:
        res += "整"
    return res


def fmt_amount(value, decimals=2) -> str:
    """金额数字格式化：整数不显示小数，有小数保留两位并去掉多余的 0。"""
    try:
        d = Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    except Exception:
        return str(value)
    if d == d.to_integral_value():
        return str(int(d))
    return f"{d:.{decimals}f}".rstrip("0").rstrip(".")


if __name__ == "__main__":
    cases = [
        (6630, "陆仟陆佰叁拾元整"),
        (4800, "肆仟捌佰元整"),
        (206370, "贰拾万零陆仟叁佰柒拾元整"),
        (851230, "捌拾伍万壹仟贰佰叁拾元整"),
        (256684, "贰拾伍万陆仟陆佰捌拾肆元整"),
        (37500, "叁万柒仟伍佰元整"),
        (10001, "壹万零壹元整"),
        (100010000, "壹亿零壹万元整"),
        (222200, "贰拾贰万贰仟贰佰元整"),
        (40471.7, "肆万零肆佰柒拾壹元柒角整"),
        (0.5, "伍角整"),
        (1.23, "壹元贰角叁分"),
        (101, "壹佰零壹元整"),
        (1100, "壹仟壹佰元整"),
        (100000001, "壹亿零壹元整"),
        (1002000, "壹佰万零贰仟元整"),
        (1000, "壹仟元整"),
        (100, "壹佰元整"),
        (1000000, "壹佰万元整"),
        (12345, "壹万贰仟叁佰肆拾伍元整"),
        (80000, "捌万元整"),
        (8008, "捌仟零捌元整"),
    ]
    ok = True
    for v, want in cases:
        got = rmb_upper(v)
        if got != want:
            ok = False
        print(("OK " if got == want else "BAD") + f" {v:>12}  got={got}  want={want}")
    print("ALL OK" if ok else "SOME FAILED")
