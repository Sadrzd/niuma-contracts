# -*- coding: utf-8 -*-
"""从 Excel / 剪贴板导入工程量清单。

兼容几种常见的表头写法：
  · 序号 / 名称 / 型号 / 单位 / 数量 / 备注 / 单价 / 金额
  · 序号 / 位置 / 类别 / 单位 / 数量 / 备注          （服务类清单）
  · 序号 / 位置 / 设施类别 / 问题描述 / 单位 / 数量 / 维修内容 / 备注
  · 材料名称 / 规格 / 单位 / 数量 / 单价(元) / 合计(元) / 备注
数量允许是“8天”“3人/天”这种文字，会保留原文并把能认出来的数字用于算金额。
"""
import os
import re

from .models import Item

NAME_KEYS = ["材料名称", "子目名称", "清单名称", "项目名称", "设施类别", "维修项目",
             "工作内容", "服务内容", "名称", "类别", "工序", "项目", "品名"]
MODEL_KEYS = ["型号规格", "规格型号", "型号", "规格"]
UNIT_KEYS = ["计量单位", "单位"]
QTY_KEYS = ["数量", "工程量"]
NOTE_KEYS = ["备注", "说明"]
PRICE_KEYS = ["综合单价", "单价（元）", "单价(元)", "单价"]
AMOUNT_KEYS = ["合计（元）", "合计(元)", "金额（元）", "金额(元)", "金额", "合计"]
NO_KEYS = ["序号"]
DESC_KEYS = ["问题描述", "维修内容", "位置", "地点", "部位", "路段"]

SKIP_TOTAL = ("合计", "小计", "总计")


def _norm(v) -> str:
    if v is None:
        return ""
    return str(v).replace("\u3000", " ").strip()


def _num(v):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = _norm(v).replace(",", "")
    m = re.search(r"-?\d+(\.\d+)?", s)
    return float(m.group()) if m else 0.0


def _qty_of(cell):
    """返回 (数值, 原始文字)。文字型的“8天”保留原文，数值取 8。"""
    if cell is None:
        return 0.0, ""
    if isinstance(cell, (int, float)):
        return float(cell), ""
    s = _norm(cell)
    if not s:
        return 0.0, ""
    try:
        return float(s), ""
    except ValueError:
        pass
    m = re.search(r"\d+(\.\d+)?", s)
    return (float(m.group()) if m else 1.0), s


def _match_key(text, keys):
    t = _norm(text)
    if not t:
        return None
    for k in keys:
        if k == t or t == k + "（元）" or t == k + "(元)":
            return k
    for k in keys:
        if k in t:
            return k
    return None


def _header_map(row):
    """判断一行是否表头，返回 {字段: 列号}，desc 为列号列表。"""
    mapping = {}
    desc = []
    for idx, cell in enumerate(row):
        t = _norm(cell)
        if not t or len(t) > 12:
            continue
        if _match_key(t, DESC_KEYS):
            desc.append(idx)
            continue
        for field, keys in (
            ("no", NO_KEYS), ("name", NAME_KEYS), ("model", MODEL_KEYS),
            ("unit", UNIT_KEYS), ("qty", QTY_KEYS), ("note", NOTE_KEYS),
            ("price", PRICE_KEYS), ("amount", AMOUNT_KEYS),
        ):
            if field in mapping:
                continue
            if _match_key(t, keys):
                mapping[field] = idx
                break
    if desc:
        mapping["desc"] = desc
    return mapping


def _score(mapping):
    if "name" not in mapping:
        return -1
    core = sum(1 for k in ("name", "unit", "qty") if k in mapping)
    return core * 10 + len(mapping)


FIELD_LABEL = {"no": "序号", "name": "名称", "model": "型号", "unit": "单位",
               "qty": "数量", "note": "备注", "price": "单价",
               "amount": "金额", "desc": "位置/描述"}


def describe_mapping(mapping, header_cells):
    parts = []
    for f in ("no", "name", "model", "unit", "qty", "note", "price", "amount", "desc"):
        if f not in mapping:
            continue
        idxs = mapping[f] if isinstance(mapping[f], list) else [mapping[f]]
        names = []
        for i in idxs:
            cell = _norm(header_cells[i]) if i < len(header_cells) else ""
            names.append(cell or chr(65 + i))
        parts.append(f"{FIELD_LABEL[f]}→{'、'.join(names)}")
    return "，".join(parts)


def sheet_to_items(rows):
    """rows: 二维列表。返回 (items, 表头行下标, 映射说明)"""
    best = (None, -1, -10)
    for i, row in enumerate(rows[:15]):
        m = _header_map(row)
        s = _score(m)
        if s > best[2]:
            best = (m, i, s)
    mapping, hidx, score = best
    if not mapping or "name" not in mapping:
        return [], None, ""

    def cell(row, field):
        if field not in mapping:
            return None
        idxs = mapping[field] if isinstance(mapping[field], list) else [mapping[field]]
        vals = []
        for i in idxs:
            if i < len(row):
                v = _norm(row[i])
                if v:
                    vals.append(v)
        if not vals:
            return None
        return "；".join(vals)

    items = []
    for row in rows[hidx + 1:]:
        if not any(_norm(c) for c in row):
            continue
        name = cell(row, "name") or ""
        if not name or name in SKIP_TOTAL:
            continue
        if any(_norm(c) in SKIP_TOTAL for c in row[:2]):
            continue
        qty, qty_text = _qty_of(row[mapping["qty"]]) if "qty" in mapping and mapping["qty"] < len(row) else (0.0, "")
        item = Item(
            name=name,
            model=cell(row, "model") or "",
            unit=cell(row, "unit") or "",
            qty=qty,
            qty_text=qty_text,
            note=cell(row, "note") or "",
            price=_num(row[mapping["price"]]) if "price" in mapping and mapping["price"] < len(row) else 0.0,
        )
        extra = cell(row, "desc")
        if extra:
            item.note = f"{extra}；{item.note}" if item.note else extra
        items.append(item)
    return items, hidx, describe_mapping(mapping, rows[hidx] if hidx >= 0 else [])


def _load_sheets(path):
    """返回 [(工作表名, 二维列表), ...]"""
    ext = os.path.splitext(path)[1].lower()
    out = []
    if ext == ".xls":
        try:
            import xlrd
        except ImportError:
            raise RuntimeError("读取 .xls 需要 xlrd，请先把文件另存为 .xlsx")
        book = xlrd.open_workbook(path)
        for sh in book.sheets():
            out.append((sh.name, [[sh.cell_value(r, c) for c in range(sh.ncols)]
                                  for r in range(sh.nrows)]))
    else:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True)
        for ws in wb.worksheets:
            out.append((ws.title, [list(r) for r in ws.iter_rows(values_only=True)]))
        wb.close()
    return out


_NOISE = re.compile(r"^(附件\s*\d+\s*[:：]?|附件[一二三四五六七八九十]+\s*[:：]?|附表\s*\d*\s*[:：]?)\s*$")
_LEAD_NO = re.compile(r"^\s*(\d+(\.\d+)*[.、\)）]\s*|[一二三四五六七八九十]+[、.]\s*)")


_TITLE_HINT = re.compile(r"(工程|项目|服务|维修|养护|改造|采购|建设)")


def read_title(path):
    """从清单前两行里猜“施工项目全称”。

    规则：只看标题行/表头行；跳过带分号的备注单元格；优先第 1 行、
    含“工程/项目/服务…”字样的短文本；实在没有就用文件名。
    """
    base = os.path.splitext(os.path.basename(path or ""))[0]
    try:
        sheets = _load_sheets(path)
    except Exception:
        return _LEAD_NO.sub("", base).strip()
    for _, rows in sheets:
        cands = []
        for ri, row in enumerate(rows[:2]):
            for cell in row:
                s = _norm(cell)
                if not s or len(s) < 6 or len(s) > 60:
                    continue
                if _NOISE.match(s):
                    continue
                if "；" in s or ";" in s or "，" in s:
                    continue                    # 数据行的备注，不是标题
                if not _TITLE_HINT.search(s):
                    continue
                cands.append((ri, len(s), s))
        if cands:
            cands.sort()
            return _LEAD_NO.sub("", cands[0][2]).strip(" ：:-—")
    return _LEAD_NO.sub("", base).strip()


def guess_short(path, title=""):
    """猜一个简短的“项目简称”，用作文件夹名。"""
    base = os.path.splitext(os.path.basename(path or ""))[0]
    s = _LEAD_NO.sub("", base)
    s = re.sub(r"^\s*\d{2,4}\s*[.\-_年]\s*\d{0,2}\s*[.\-_月]?\s*\d{0,2}\s*日?\s*", "", s)
    s = re.sub(r"(工程量清单|综合单价清单|工程量|清单|报价单|报价|综合单价表|综合单价|单价表|单价)$", "", s)
    s = s.strip(" -_()（）[]【】")
    if s:
        return s
    if title:
        t = re.sub(r"^\s*\d{2,4}\s*年\s*", "", title)
        return t.strip()
    return ""


def guess_date_from_name(filename):
    """从文件名里找日期，如 2026.10.27堰桥灯维修 / 26.9.28郊野公园展牌。"""
    from datetime import date as _date

    s = os.path.splitext(os.path.basename(filename or ""))[0]

    def _mk(y, m, d):
        try:
            return _date(int(y), int(m), int(d))
        except ValueError:
            return None

    m = re.search(r"(20\d{2})\s*[.\-/_年]\s*(\d{1,2})\s*[.\-/_月]\s*(\d{1,2})", s)
    if m:
        return _mk(m.group(1), m.group(2), m.group(3))
    m = re.search(r"(?<!\d)(\d{2})\s*[.\-/_]\s*(\d{1,2})\s*[.\-/_]\s*(\d{1,2})(?!\d)", s)
    if m:
        return _mk(2000 + int(m.group(1)), m.group(2), m.group(3))
    return None


def import_list_file(path):
    """一次拿到：清单行、识别说明、标题。"""
    items, info = import_xlsx(path)
    return items, info, read_title(path)


def import_xlsx(path):
    """返回 (items, 说明文字)"""
    best = ([], "")
    for name, rows in _load_sheets(path):
        items, hidx, desc = sheet_to_items(rows)
        if len(items) > len(best[0]):
            best = (items, f"{name} 第{hidx + 1}行表头：{desc}" if hidx is not None else "")
    return best


def parse_tsv(text):
    """解析从 Excel 复制出来的制表符文本。"""
    rows = []
    for line in (text or "").replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if not line.strip():
            continue
        rows.append(line.split("\t"))
    items, hidx, desc = sheet_to_items(rows)
    return items, desc
