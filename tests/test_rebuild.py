# -*- coding: utf-8 -*-
"""后附清单改造：原表 → 六列干净表（去图片、去现场照片）。"""
import os
import tempfile

import openpyxl

from core.rebuild import rebuild_attachment_list

HEADER = ["序号", "位置", "设施类别", "问题描述", "单位", "工程量", "维修内容", "现场照片"]


def _make_src(path, sheets=2, rows=3):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for s in range(sheets):
        ws = wb.create_sheet("表%d" % (s + 1))
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
        ws.cell(1, 1, "测试标题%d" % (s + 1))
        for i, h in enumerate(HEADER, 1):
            ws.cell(2, i, h)
        for r in range(rows):
            ws.cell(3 + r, 1, r + 1)
            ws.cell(3 + r, 2, "位置%d" % (r + 1))
            ws.cell(3 + r, 3, "设施%d" % (s + 1))
            ws.cell(3 + r, 4, "问题描述%d" % (r + 1))
            ws.cell(3 + r, 5, "m")
            ws.cell(3 + r, 6, 10 + r)
            ws.cell(3 + r, 7, "维修内容%d" % (r + 1))
    wb.save(path)
    return path


def test_sheet_count_preserved():
    tmp = tempfile.mkdtemp()
    src = _make_src(os.path.join(tmp, "src.xlsx"), sheets=3)
    dst = os.path.join(tmp, "out.xlsx")
    made = rebuild_attachment_list(src, dst)
    assert len(made) == 3, made
    assert len(openpyxl.load_workbook(dst).sheetnames) == 3


def test_six_columns_and_mapping():
    tmp = tempfile.mkdtemp()
    src = _make_src(os.path.join(tmp, "s.xlsx"), sheets=1, rows=2)
    dst = os.path.join(tmp, "o.xlsx")
    rebuild_attachment_list(src, dst)
    ws = openpyxl.load_workbook(dst)["表1"]
    header = [ws.cell(2, c).value for c in range(1, 7)]
    assert header == ["序号", "名称", "规格型号", "单位", "数量", "备注"], header
    # 名称 ← 设施类别，规格型号 ← 维修内容，备注 ← 位置
    assert ws.cell(3, 2).value == "设施1"
    assert ws.cell(3, 3).value == "维修内容1"
    assert ws.cell(3, 4).value == "m"
    assert ws.cell(3, 5).value == 10
    assert str(ws.cell(3, 6).value).startswith("位置1")


def test_no_photo_column_and_no_images():
    tmp = tempfile.mkdtemp()
    src = _make_src(os.path.join(tmp, "s2.xlsx"), sheets=2, rows=2)
    dst = os.path.join(tmp, "o2.xlsx")
    rebuild_attachment_list(src, dst)
    wb = openpyxl.load_workbook(dst)
    for name in wb.sheetnames:
        ws = wb[name]
        vals = [ws.cell(2, c).value for c in range(1, ws.max_column + 1)]
        assert "现场照片" not in vals
        assert "问题描述" not in vals
        assert ws.max_column == 6, (name, ws.max_column)
        assert len(getattr(ws, "_images", [])) == 0
