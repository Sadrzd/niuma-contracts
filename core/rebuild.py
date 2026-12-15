# -*- coding: utf-8 -*-
"""把用户原始的工程量清单改造成“后附清单”。

原始表通常长这样（现场用的表）：

    r1  标题（合并）
    r2  序号 | 位置 | 设施类别 | 问题描述 | 单位 | 工程量 | 维修内容 | 现场照片
    r3+ 数据，现场照片是插进去的图片

后附清单要的是干净的表：

    序号 | 名称(=设施类别) | 规格型号(=维修内容) | 单位 | 数量(=工程量) | 备注(=位置)

要求：
· 原文件有几张工作表，输出就有几张（表名照搬）
· 不要任何图片
· 不要“现场照片”列
· 不要“问题描述”
"""
import os

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

HEAD = ["序号", "名称", "规格型号", "单位", "数量", "备注"]
WIDTHS = [6, 22, 60, 8, 10, 34]

_THIN = Side(style="thin", color="999999")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _text(v):
    if v is None:
        return ""
    s = str(v).strip()
    return s


def _num(v):
    if v is None or v == "":
        return ""
    try:
        f = float(v)
        return int(f) if f == int(f) else round(f, 4)
    except (TypeError, ValueError):
        return _text(v)


def _header_map(header_row):
    """按表头文字定位列（从 1 开始），认不出来就用默认位置。"""
    pos = {}
    for idx, cell in enumerate(header_row, 1):
        name = _text(cell)
        if not name:
            continue
        pos[name] = idx
    return pos


def _pick(pos, *names, default=None):
    for n in names:
        if n in pos:
            return pos[n]
    return default


def rebuild_attachment_list(src, dst):
    """把 src（原始清单）改造成后附清单写到 dst。返回生成的表名列表。"""
    wb = openpyxl.load_workbook(src, data_only=True)
    out = openpyxl.Workbook()
    out.remove(out.active)
    made = []

    for name in wb.sheetnames:
        ws = wb[name]
        # 1) 找表头行（前 5 行里第一个含“序号”的行）
        hidx = None
        for r in range(1, min(6, ws.max_row) + 1):
            for c in range(1, min(ws.max_column, 12) + 1):
                if _text(ws.cell(r, c).value) in ("序号", "序 号"):
                    hidx = r
                    break
            if hidx:
                break
        if not hidx:
            continue

        title = _text(ws.cell(1, 1).value) or name
        header_row = [ws.cell(hidx, c).value for c in range(1, ws.max_column + 1)]
        pos = _header_map(header_row)
        c_seq = _pick(pos, "序号", default=1)
        c_loc = _pick(pos, "位置", "所在位置", "路段", default=2)
        c_kind = _pick(pos, "设施类别", "名称", "项目名称", default=3)
        c_unit = _pick(pos, "单位", default=5)
        c_qty = _pick(pos, "工程量", "数量", default=6)
        c_work = _pick(pos, "维修内容", "规格型号", "型号", default=7)

        rows = []
        empty_streak = 0
        for r in range(hidx + 1, ws.max_row + 1):
            kind = _text(ws.cell(r, c_kind).value)
            qty = ws.cell(r, c_qty).value
            work = _text(ws.cell(r, c_work).value)
            if not kind and qty in (None, "") and not work:
                empty_streak += 1
                if empty_streak >= 3:
                    break
                continue
            empty_streak = 0
            rows.append([
                _num(ws.cell(r, c_seq).value),
                kind,
                work,
                _text(ws.cell(r, c_unit).value),
                _num(qty),
                _text(ws.cell(r, c_loc).value),
            ])
        if not rows:
            continue

        nws = out.create_sheet(title=name[:31])
        # 标题行
        nws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(HEAD))
        tcell = nws.cell(1, 1, title)
        tcell.font = Font(size=12, bold=True)
        tcell.alignment = Alignment(horizontal="center", vertical="center")
        nws.row_dimensions[1].height = 24
        # 表头
        for i, h in enumerate(HEAD, 1):
            c = nws.cell(2, i, h)
            c.font = Font(bold=True)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = _BORDER
        # 数据
        for ri, row in enumerate(rows, 3):
            for ci, val in enumerate(row, 1):
                c = nws.cell(ri, ci, val)
                c.border = _BORDER
                c.alignment = Alignment(
                    vertical="center", wrap_text=ci in (3, 6),
                    horizontal="center" if ci in (1, 4, 5) else "left")
        for i, w in enumerate(WIDTHS, 1):
            nws.column_dimensions[get_column_letter(i)].width = w
        nws.freeze_panes = "A3"
        made.append(name)

    if not made:
        raise ValueError("原始表里没找到可用的清单内容")

    d = os.path.dirname(os.path.abspath(dst))
    if d:
        os.makedirs(d, exist_ok=True)
    out.save(dst)
    return made
