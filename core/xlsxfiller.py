# -*- coding: utf-8 -*-
"""xlsx 模板填充：合同用章申请、后附清单（工程量/单价表）。"""
import copy
import os

from openpyxl import load_workbook


def fill_cells(src, dst, cell_values, sheet_title=None):
    """直接给单元格赋值；cell_values: {'Sheet1!C3': 'xxx', ...} 或 {'C3': ...}（默认活动表）"""
    wb = load_workbook(src)
    for key, val in cell_values.items():
        if "!" in key:
            sheet, addr = key.split("!", 1)
            ws = wb[sheet]
        else:
            ws = wb.active
            addr = key
        ws[addr] = val
    if sheet_title:
        wb.active.title = sheet_title
    os.makedirs(os.path.dirname(os.path.abspath(dst)) or ".", exist_ok=True)
    wb.save(dst)
    return dst


def _snapshot_row(ws, row, max_col):
    styles = {}
    for col in range(1, max_col + 1):
        c = ws.cell(row=row, column=col)
        styles[col] = copy.copy(c._style)
    height = ws.row_dimensions[row].height
    return styles, height


def _apply_row(ws, row, styles, height, values, max_col):
    for col in range(1, max_col + 1):
        c = ws.cell(row=row, column=col)
        c._style = copy.copy(styles[col])
        c.value = values.get(col)
    if height:
        ws.row_dimensions[row].height = height


def fill_price_table(src, dst, title, sheet_name, items, total_label="合计"):
    """items: [{'no','name','model','unit','qty','note','price','amount'}]

    模板约定：第 1 行标题、第 2 行“附件一：”、第 3 行表头、第 4 行起数据，
    有单价列时最后一行是合计行（第 7 行）。
    """
    wb = load_workbook(src)
    ws = wb.active
    ws.title = sheet_name[:31]

    max_col = ws.max_column if ws.max_column >= 6 else 6
    has_price = max_col >= 8

    data_styles, data_h = _snapshot_row(ws, 4, max_col)
    total_styles, total_h = (None, None)
    total_row_tpl = None
    for r in range(4, ws.max_row + 1):
        if str(ws.cell(row=r, column=2).value or "").strip() == total_label:
            total_row_tpl = r
            total_styles, total_h = _snapshot_row(ws, r, max_col)
            break

    ws["A1"] = title

    # 清空模板数据区
    if ws.max_row >= 4:
        ws.delete_rows(4, ws.max_row - 3)

    row = 4
    total = 0
    for it in items:
        vals = {
            1: it.get("no"),
            2: it.get("name"),
            3: it.get("model"),
            4: it.get("unit"),
            5: it.get("qty"),
            6: it.get("note"),
        }
        if has_price:
            vals[7] = it.get("price")
            vals[8] = it.get("amount")
            try:
                total += float(it.get("amount") or 0)
            except (TypeError, ValueError):
                pass
        _apply_row(ws, row, data_styles, data_h, vals, max_col)
        row += 1

    if has_price and total_styles is not None:
        vals = {2: total_label, 8: round(total, 2)}
        _apply_row(ws, row, total_styles, total_h, vals, max_col)

    os.makedirs(os.path.dirname(os.path.abspath(dst)) or ".", exist_ok=True)
    wb.save(dst)
    return round(total, 2)
