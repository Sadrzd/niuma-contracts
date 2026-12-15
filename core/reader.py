# -*- coding: utf-8 -*-
"""从 PDF / 图片 / Word / Excel 里读出核算单价表和中标通知书的信息。

原则：能读多少读多少，读不准的一律交给界面上的“核对”窗口让人改，
绝不让猜出来的数字直接进正式文件。
"""
import os
import re

IMAGE_EXT = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}


def kind_of(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        return "pdf"
    if ext in IMAGE_EXT:
        return "image"
    if ext in (".docx", ".doc"):
        return "word"
    if ext in (".xlsx", ".xls"):
        return "excel"
    return "other"


# --------------------------------------------------------------------------
# 取文本 / 表格
# --------------------------------------------------------------------------
def _read_pdf_pypdf(path):
    try:
        from pypdf import PdfReader
    except ImportError:
        raise RuntimeError("缺少 PDF 解析组件（pdfplumber / pypdf），无法读取 PDF。")
    reader = PdfReader(path)
    parts = []
    for page in reader.pages:
        try:
            parts.append(page.extract_text() or "")
        except Exception:
            pass
    return "\n".join(parts), []


_RE_PRICE = re.compile(r"单价|金额|合价|综合单价")
_RE_NAME = re.compile(r"名称|材料|项目名|类别|品名|工序|内容")


def _merge_tables(tables):
    """宽表常被拆成左右两块或前后两页，这里按“行数相同 + 一块有名称、一块有单价”拼回去。"""
    result = [list(t) for t in tables]
    changed = True
    while changed:
        changed = False
        for i in range(len(result)):
            for j in range(len(result)):
                if i == j:
                    continue
                a, b = result[i], result[j]
                if len(a) != len(b) or not a:
                    continue
                ha = "".join(str(c) for c in a[0])
                hb = "".join(str(c) for c in b[0])
                if _RE_NAME.search(ha) and _RE_PRICE.search(hb) and not _RE_PRICE.search(ha):
                    merged = [a[k] + b[k] for k in range(len(a))]
                    rest = [x for k, x in enumerate(result) if k not in (i, j)]
                    rest.append(merged)
                    result = rest
                    changed = True
                    break
            if changed:
                break
    return result


def read_pdf(path):
    """返回 (整页文本, 所有表格)。没有 pdfplumber 时退回 pypdf（只有文字）。"""
    try:
        import pdfplumber
    except ImportError:
        return _read_pdf_pypdf(path)
    text_parts, tables = [], []
    try:
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                try:
                    text_parts.append(page.extract_text() or "")
                except Exception:
                    pass
                try:
                    for t in page.extract_tables() or []:
                        if t and len(t) >= 2:
                            tables.append([[_s(c) for c in row] for row in t])
                except Exception:
                    pass
    except Exception:
        return _read_pdf_pypdf(path)
    return "\n".join(text_parts), _merge_tables(tables)


def _s(c):
    return "" if c is None else str(c).strip()


def read_docx(path):
    try:
        from docx import Document
    except ImportError:
        return "", []
    doc = Document(path)
    lines = [p.text for p in doc.paragraphs]
    tables = []
    for t in doc.tables:
        rows = []
        for row in t.rows:
            seen, vals = set(), []
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                vals.append(c.text.strip())
            rows.append(vals)
        if len(rows) >= 2:
            tables.append(rows)
    return "\n".join(lines), tables


def read_excel(path):
    from .importers import _load_sheets
    text_parts, tables = [], []
    for name, rows in _load_sheets(path):
        tables.append([["" if c is None else str(c).strip() for c in r] for r in rows])
        text_parts.append(name)
    return "\n".join(text_parts), tables


_CACHE = {}


def read_any(path):
    """带缓存的 read_any —— 同一张图不会重复 OCR。"""
    try:
        key = (os.path.abspath(path), os.path.getmtime(path))
    except OSError:
        key = (os.path.abspath(path or ""), 0)
    if key in _CACHE:
        return _CACHE[key]
    res = _read_any_impl(path)
    _CACHE.clear()
    _CACHE[key] = res
    return res


def _read_any_impl(path):
    """返回 (kind, 文本, 表格列表)。图片和扫描版 PDF 会走 OCR。"""
    k = kind_of(path)
    try:
        if k == "pdf":
            t, tb = read_pdf(path)
            if not (t or "").strip() and not tb:
                t2, tb2 = _ocr_pdf(path)
                if t2 or tb2:
                    return "pdf-ocr", t2, tb2
            return k, t, tb
        if k == "word":
            t, tb = read_docx(path)
            return k, t, tb
        if k == "excel":
            t, tb = read_excel(path)
            return k, t, tb
        if k == "image":
            return _ocr_image_file(path)
    except Exception:
        return k, "", []
    return k, "", []


def _ocr_image_file(path):
    from . import ocr
    data = ocr.ocr_image_auto(path)
    if not data.get("ok"):
        return "image", "", []
    words = data.get("words") or []
    text = "\n".join(data.get("lines") or [])
    tables = []
    tb = ocr.reconstruct_table(words)
    if tb:
        tables.append(tb)
    return "image-ocr", text, tables


def _ocr_pdf(path):
    """扫描版 PDF：把每页里的图片抠出来做 OCR。"""
    from . import ocr
    try:
        from pypdf import PdfReader
    except ImportError:
        return "", []
    try:
        reader = PdfReader(path)
    except Exception:
        return "", []
    import tempfile
    tmp = tempfile.mkdtemp(prefix="shuiwu_pdf_")
    texts, tables = [], []
    for i, page in enumerate(reader.pages[:8]):
        try:
            images = list(page.images)
        except Exception:
            images = []
        for j, im in enumerate(images[:1]):
            try:
                p = os.path.join(tmp, f"p{i}_{j}.png")
                with open(p, "wb") as f:
                    f.write(im.data)
                _, t, tb = _ocr_image_file(p)
                if t:
                    texts.append(t)
                tables.extend(tb)
            except Exception:
                continue
    return "\n".join(texts), tables


def despace_cjk(text):
    """OCR 出来的中文常常一个字一个空格，这里去掉中文字之间的空格（不动换行）。"""
    return re.sub(r"(?<=[\u4e00-\u9fa5])[ \t\u3000]+(?=[\u4e00-\u9fa5])", "", text or "")


# --------------------------------------------------------------------------
# 解析：综合单价 / 工程量
# --------------------------------------------------------------------------
_NUM = re.compile(r"-?\d+(?:\.\d+)?")


def _num(s):
    if s is None:
        return None
    s = str(s).replace(",", "").replace("，", "").strip()
    m = _NUM.search(s)
    return float(m.group()) if m else None


def parse_price_table(tables):
    """从表格里抽 名称/单位/数量/单价/金额。返回 (行, 说明)。行是 dict。"""
    from .importers import sheet_to_items

    # 每个表单独解析，然后全部合并（一个工作簿里常有好几张清单，
    # 以前只留分数最高的那一张，会把别的表整张丢掉）
    _SKIP_NAME = ("合计", "小计", "总计", "总合计")
    merged, descs, table_sigs = [], [], set()
    for tb in tables:
        try:
            items, hidx, desc = sheet_to_items(tb)
        except Exception:
            continue
        if not items:
            continue
        rows_this = []
        for it in items:
            name = (it.name or "").strip()
            if not name or any(k in name for k in _SKIP_NAME):
                continue
            rows_this.append({"name": it.name, "model": it.model, "unit": it.unit,
                              "qty": it.qty, "note": it.note, "price": it.price})
        if not rows_this:
            continue
        # 只有“整张表完全重复”才跳过；表内同规格不同位置的行要保留
        sig = tuple((r["name"], r["unit"], round(float(r["qty"] or 0), 3),
                     round(float(r["price"] or 0), 4)) for r in rows_this)
        if sig in table_sigs:
            continue
        table_sigs.add(sig)
        descs.append(desc)
        merged.extend(rows_this)
    if merged:
        head = descs[0] if descs else ""
        tag = ("表格 %d 个表合并，" % len(descs)) if len(descs) > 1 else "表格 "
        return merged, (tag + head if head else tag.strip("，"))

    # 没有规范表头时，按“有名字又有数字”的行硬凑
    out = []
    for tb in tables:
        for row in tb:
            cells = [(c or "").strip() for c in row]
            texts = [c for c in cells if c and not _NUM.fullmatch(c)]
            nums = [_num(c) for c in cells if c and _NUM.fullmatch(c)]
            if len(texts) >= 1 and len(nums) >= 1:
                name = max(texts, key=len)
                if len(name) >= 2:
                    out.append({"name": name, "model": "", "unit": "",
                                "qty": nums[0] if nums else 0,
                                "price": nums[-1] if len(nums) >= 2 else 0})
    return out, ("按行猜的" if out else "")


_LINE_ROW = re.compile(
    r"^\s*(?:\d+[.、\s]+)?(?P<name>[\u4e00-\u9fa5A-Za-z（）()\-\s]{2,30}?)\s+"
    r"(?P<unit>[\u4e00-\u9fa5/三个项块米平方]{0,4})\s+"
    r"(?P<qty>\d+(?:\.\d+)?)\s+"
    r"(?P<price>\d+(?:\.\d+)?)(?:\s+(?P<amount>\d+(?:\.\d+)?))?\s*$")


def parse_price_text(text):
    """纯文本兜底：找“名称 单位 数量 单价 [金额]”这种行。"""
    out = []
    for line in (text or "").splitlines():
        line = line.strip()
        if not line or len(line) < 6:
            continue
        m = _LINE_ROW.match(line)
        if not m:
            continue
        name = m.group("name").strip(" .、")
        if not name:
            continue
        out.append({"name": name, "unit": (m.group("unit") or "").strip(),
                    "qty": float(m.group("qty")),
                    "price": float(m.group("price"))})
    return out


def total_from_tables(tables):
    """从表格里找“合计/总计”那一行的金额。"""
    for tb in tables:
        for row in tb:
            cells = [_s(c) for c in row]
            if not any(c in ("合计", "总计", "小计", "总价", "合 计") for c in cells):
                continue
            nums = [_num(c) for c in cells if _num(c) is not None]
            if nums:
                return nums[-1]
    return None


def total_from_text(text):
    """找“合计/总计/总价”后面的金额。只在同一行里找，避免把年份当金额。"""
    pat = re.compile(r"^\s*(?:合\s*计|总\s*计|总\s*价|小\s*计)[^\d]{0,8}([\d,，]+(?:\.\d+)?)\s*(元)?\s*$")
    for line in (text or "").splitlines():
        m = pat.match(line.strip())
        if m:
            v = _num(m.group(1))
            if v:
                return v
    return None


# --------------------------------------------------------------------------
# 解析：中标通知书
# --------------------------------------------------------------------------
AWARD_UNIT_PATTERNS = [
    # “确定 XXX 为中标人 / 中标单位”
    r"([\u4e00-\u9fa5（）()A-Za-z·]{4,40}?)\s*(?:为|是)\s*(?:本项目|本工程|该项目|该工程)?\s*中\s*标\s*(?:人|单位)",
    # “中标人：XXX” / “中标单位 XXX”
    r"中\s*标\s*(?:人|单位)\s*[：:]\s*([\u4e00-\u9fa5（）()A-Za-z·]{3,40})",
    r"([\u4e00-\u9fa5（）()A-Za-z·]{4,40}?)\s*(?:为|是)\s*(?:本项目|本工程)?\s*成\s*交\s*(?:人|单位)",
    r"成\s*交\s*(?:人|单位)\s*[：:]\s*([\u4e00-\u9fa5（）()A-Za-z·]{3,40})",
]
# 抬头式：“天津XX有限公司：”（OCR 可能把冒号认成 · 或 .）
AWARD_ADDRESSEE = re.compile(
    r"^\s*([\u4e00-\u9fa5（）()A-Za-z·]{4,40}?(?:公司|集团|工作室|事务所|中心|厂|店))"
    r"\s*[：:·.。*，,]*\s*$")
# 这些是代词/泛称，不能当承包方
_NOT_A_NAME = ("你单位", "我单位", "贵单位", "该公司", "中标人", "中标单位",
               "成交人", "投标人", "承包方", "甲方", "乙方")
AWARD_AMOUNT_PATTERNS = [
    r"中\s*标\s*(?:价|金\s*额|价\s*款|总\s*价)[^\d]{0,10}([\d,，]+(?:\.\d+)?)\s*元?",
    r"成\s*交\s*(?:价|金\s*额)[^\d]{0,10}([\d,，]+(?:\.\d+)?)\s*元?",
    r"合同\s*(?:价|金\s*额|总\s*价)[^\d]{0,10}([\d,，]+(?:\.\d+)?)\s*元?",
    r"人\s*民\s*币[^\d]{0,6}([\d,，]+(?:\.\d+)?)\s*元?",
]
AWARD_DATE = re.compile(r"(20\d{2})\s*[年.\-/]\s*(\d{1,2})\s*[月.\-/]\s*(\d{1,2})")


def _clean_company(s):
    s = re.sub(r"\s+", "", s or "")
    for tail in ("为中标人", "为中标单位", "为成交人", "中标人", "中标单位", "的", "："):
        if s.endswith(tail):
            s = s[: -len(tail)]
    return s.strip()


def parse_award(text):
    """返回 {'contractor','amount','date','tax','duration'}"""
    t = despace_cjk(text or "")
    flat = re.sub(r"\s+", "", t)
    res = {"contractor": "", "amount": None, "date": None, "tax": "",
           "duration": "", "untaxed": None}

    # 抬头：前几行里顶格的公司名（中标通知书一般第一行就是中标单位）
    for line in t.splitlines()[:8]:
        s = line.strip().strip("：:").strip()
        m = re.match(r"^([\u4e00-\u9fa5A-Za-z0-9（）()]{4,30}"
                     r"(?:有限公司|有限责任公司|公司|集团|中心|厂|合作社|事务所))$", s)
        if m:
            res["contractor"] = m.group(1)
            break

    # 金额：含税合计优先，其次中标价/含税/金额
    for pat in (r"含税合计[^\d]{0,10}([\d,，]+(?:\.\d+)?)",
                r"中标价[^\d]{0,10}([\d,，]+(?:\.\d+)?)",
                r"含税[^\d]{0,8}([\d,，]+(?:\.\d+)?)元",
                r"金额[^\d]{0,10}([\d,，]+(?:\.\d+)?)元"):
        m = re.search(pat, flat)
        if m:
            v = parse_number(m.group(1))
            if v:
                if "万" in flat[m.end():m.end() + 2]:
                    v *= 10000
                res["amount"] = v
                break

    # 不含税金额：用于和含税合计交叉校验
    m = re.search(r"不含税(?:金额|价)?[^\d]{0,12}([\d,，]+(?:\.\d+)?)", flat)
    if m:
        v = parse_number(m.group(1))
        if v:
            res["untaxed"] = v

    # 只有不含税+税率、没有含税合计时，按税率推算
    if not res["amount"] and res.get("untaxed") and res.get("tax"):
        exp = expected_with_tax(res["untaxed"], res["tax"])
        if exp:
            res["amount"] = exp
            res["amount_from_tax"] = True
    if not res["amount"]:
        for pat in AWARD_AMOUNT_PATTERNS:
            m = re.search(pat, t)
            if m:
                v = _num(m.group(1))
                if v:
                    res["amount"] = v
                    break

    # 金额合理性：过滤明显异常的值
    if res["amount"] is not None and (res["amount"] <= 0 or res["amount"] > 1e8):
        res["amount"] = None

    # 税率
    m = re.search(r"税率[^\d]{0,4}(\d+(?:\.\d+)?)\s*[%％]", flat)
    if m:
        res["tax"] = m.group(1)

    # 工期/服务周期
    m = re.search(r"(?:服务周期|施工工期|供货周期|养护周期)[：:]?([^\n。]{2,40})", t)
    if m:
        res["duration"] = m.group(1).strip().lstrip("：: 　")

    # 单位兜底：找抬头“某某公司：”
    if not res["contractor"]:
        for line in t.splitlines()[:15]:
            m = AWARD_ADDRESSEE.match(line)
            if m:
                name = _clean_company(m.group(1))
                if name and not any(bad in name for bad in _NOT_A_NAME):
                    res["contractor"] = name
                    break
    for pat in AWARD_UNIT_PATTERNS:
        if res["contractor"]:
            break
        m = re.search(pat, t)
        if m:
            name = _clean_company(m.group(1))
            if len(name) >= 4 and not any(bad in name for bad in _NOT_A_NAME):
                res["contractor"] = name

    # 落款日期通常在文末：取全文最后一个合法年份（2020–2035）的日期
    from datetime import date as _date
    all_dates = []
    for m in AWARD_DATE.finditer(flat):
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 2020 <= y <= 2035:
            try:
                all_dates.append(_date(y, mo, d))
            except ValueError:
                pass
    if all_dates:
        res["date"] = all_dates[-1]
    return res


# --------------------------------------------------------------------------
# 主入口
# --------------------------------------------------------------------------
def read_price_file(path):
    """读核算部给的综合单价文件。返回 (行列表, 合计, 说明, 类型, 文本)"""
    kind, text, tables = read_any(path)
    if kind == "image" and not text:
        return [], None, "图片没能识别出文字（检查系统中文 OCR 语言包）", kind, ""

    rows, how = parse_price_table(tables)
    if not rows:
        rows = parse_price_text(despace_cjk(text))
        how = "按文本行认的" if rows else ""

    total = total_from_text(text)
    if total is None:
        total = total_from_tables(tables)
    # 多张表合并时，表里的“合计”只覆盖其中一张，改成按合并后的明细重算
    if len(tables) > 1 and rows:
        _s = 0.0
        for r in rows:
            _s += float(r.get("qty") or 0) * float(r.get("price") or 0)
        if _s > 0:
            total = round(_s, 2)
    if total is None and rows:
        s = 0.0
        for r in rows:
            q = float(r.get("qty") or 0)
            p = float(r.get("price") or 0)
            s += q * p
        total = round(s, 2) if s else None

    label = {"pdf-ocr": "PDF扫描件OCR", "image-ocr": "图片OCR"}.get(kind, kind.upper())
    if rows:
        how = f"{label} · {how}：认出 {len(rows)} 行"
    else:
        how = f"{label} 里没认出表格行"
    return rows, total, how, kind, text


def classify(path):
    """猜这个文件是什么：list / price / award。返回 (类型, 依据)。"""
    name = os.path.basename(path or "")
    for kind, words in (("award", ("中标", "通知书", "成交")),
                        ("price", ("单价", "报价", "核算", "成本", "结算")),
                        ("list", ("清单", "工程量", "需求单"))):
        if any(w in name for w in words):
            return kind, "按文件名判断"
    kind, text, tables = read_any(path)
    t = text or ""
    t = despace_cjk(t)
    if any(w in t for w in ("中标通知书", "中标人", "中标单位", "成交通知书", "成交人")):
        return "award", "按内容判断"
    if tables:
        rows, _ = parse_price_table(tables)
        if rows and any((r.get("price") or 0) > 0 for r in rows):
            return "price", "按内容判断"
        if rows:
            return "list", "按内容判断"
    if any(w in t for w in ("单价", "报价", "核算")):
        return "price", "按内容判断"
    if t.strip():
        return "list", "按内容判断"
    return "unknown", "认不出来"


def read_award_file(path):
    """读中标通知书。返回 (dict, 说明, 类型, 文本)"""
    kind, text, tables = read_any(path)
    if not text and tables:
        text = "\n".join(" ".join(r) for tb in tables for r in tb)
    if kind == "image" and not text:
        return {"contractor": "", "amount": None, "date": None}, \
               "图片没能识别出文字（检查系统中文 OCR 语言包）", kind, ""
    res = parse_award(text)
    got = []
    if res["contractor"]:
        got.append("中标单位")
    if res["amount"]:
        got.append("中标价")
    if res["date"]:
        got.append("日期")
    label = {"pdf-ocr": "PDF扫描件OCR", "image-ocr": "图片OCR"}.get(kind, kind.upper())
    how = f"{label}：" + ("认出 " + "、".join(got) if got else "没认出内容")
    return res, how, kind, text

# --------------------------------------------------------------------------
# 解析：工程施工费用核算表（扫描件 OCR 出来的一堆字）
# --------------------------------------------------------------------------
def _fix_paren_dash(s):
    """括号里地名之间的“一/—/–”统一成半角 -，保护“第一/统一”等正常词。"""
    def _fix_inner(inner):
        if re.match(r"^(第|统一|唯一|十一|二十|一|二)", inner):
            return inner
        return re.sub(r"(?<=[\u4e00-\u9fa5])\s*[一—–－]\s*(?=[\u4e00-\u9fa5])", "-", inner)

    s = re.sub(r"（([^（）]{2,40})）", lambda m: "（" + _fix_inner(m.group(1)) + "）", s)
    s = re.sub(r"\(([^()]{2,40})\)", lambda m: "(" + _fix_inner(m.group(1)) + ")", s)
    return s


def _clean_ocr(s):
    s = s or ""
    for a, b in (
        ("《匚", "工"), ("匚", "工"), ("丨", "工"), ("㈠", "一"),
        ("〔", "（"), ("〕", "）"), ("％", "%"),
        ("含税合汁", "含税合计"), ("安措赀", "安措费"),
        ("北运问", "北运河"), ("雍阳园休", "雍阳园林"),
    ):
        s = s.replace(a, b)
    # 修正年份里的 O/o -> 0（如 2O26年 -> 2026年）
    s = re.sub(r"2[0Oo](\d{2})\s*年", lambda m: f"20{m.group(1)}年", s)
    # 合并数字内部被 OCR 拆开的空格（如 "17 750. 00" -> "17750.00"）
    s = re.sub(r"(?<=\d)[ \t]+(?=\d)", "", s)
    s = re.sub(r"(?<=\d)[ \t]*\.[ \t]*(?=\d)", ".", s)
    return _fix_paren_dash(s)


def _strip_lead(s):
    """去掉行首的“一、”“1.”这类序号（只在后面紧跟年份时才去）。"""
    s = (s or "").strip()
    for _ in range(3):
        m = re.match(r"^(?:[一二三四五六七八九十]+|\d+)[、.．)）]?\s*[-—–－]?\s*(20\d{2}年.*)$", s)
        if m:
            s = m.group(1)
            continue
        break
    return s


def parse_number(s):
    """把 OCR 出来的数字串转成 float，兼容千分位和全角逗号当小数点。

    1,489,099.08 -> 1489099.08
    1489099，08  -> 1489099.08
    1623         -> 1623.0
    """
    s = (s or "").strip().replace(" ", "").replace("\u3000", "")
    if not s:
        return None
    if re.fullmatch(r"\d{1,3}([,，]\d{3})+(\.\d+)?", s):
        s = re.sub(r"[,，]", "", s)
    elif re.fullmatch(r"\d+[,，]\d{2}", s):
        s = s.replace("，", ".").replace(",", ".")
    else:
        s = s.replace(",", "").replace("，", "")
    try:
        return float(s)
    except ValueError:
        return None


def expected_with_tax(untaxed, tax):
    """不含税 × (1 + 税率%) 应等于含税合计。"""
    try:
        return round(float(untaxed) * (1 + float(tax) / 100.0), 2)
    except Exception:
        return None


def amount_mismatch(amount, untaxed, tax, tol=1.0):
    """含税合计与推算值是否对不上。返回 (是否不一致, 推算值)。"""
    exp = expected_with_tax(untaxed, tax)
    if not amount or not exp:
        return False, None
    return abs(float(amount) - exp) > tol, exp


def extract_cost_sheet_info(text):
    """从核算表里抠出三层信息：
        parent  —— 工程名称（大项目），如“景观河道绿化养管及水面保洁项目”
        project —— 施工内容（项目全称），如“2026年北运河（…）监控排查服务”
        content —— 详细工作内容，即“含……安措费”那一整句
    """
    t = _clean_ocr(despace_cjk(text or ""))
    info = {"parent": "", "project": "", "content": ""}
    lines = [x.strip() for x in t.splitlines() if x.strip()]

    # 1) 大项目：第一条以“项目”结尾、且不是“核算表/费用”的行
    parent_idx = -1
    for i, ln in enumerate(lines[:12]):
        ln2 = re.sub(r"\s+", "", ln)
        if "核算表" in ln2 or "费用" in ln2:
            continue
        ln2 = re.sub(r"^(工程名称|项目名称|工程)[：:]", "", ln2)
        if len(ln2) >= 6 and ln2.endswith("项目"):
            info["parent"] = ln2
            parent_idx = i
            break
    if not info["parent"]:
        m = re.search(r"([\u4e00-\u9fa5（）()]{5,40}?项目)", t)
        if m and "核算表" not in m.group(1):
            info["parent"] = re.sub(r"\s+", "", m.group(1))

    # 2) 施工内容（短行）：挨着大项目后面那条，通常以年份开头
    if parent_idx >= 0:
        for ln in lines[parent_idx + 1: parent_idx + 4]:
            ln2 = _strip_lead(re.sub(r"\s+", "", ln))
            if re.match(r"^20\d{2}年", ln2) and len(ln2) >= 8:
                info["project"] = ln2
                break
    if not info["project"]:
        m = re.search(r"(20\d{2}年[\u4e00-\u9fa5（）()A-Za-z0-9\-—－]{4,60}?(?:服务|维修|工程|采购|施工))", t)
        if m:
            info["project"] = re.sub(r"\s+", "", m.group(1))

    # 3) 详细工作内容：从“含”到“安措费”
    flat = t.replace("\n", "")
    m = re.search(r"含(?!税).{4,300}?(?:安措费|安全文明施工费|安全措施费|全部工作内容)", flat)
    if m:
        s = re.sub(r"\s+", "", m.group(0))
        for junk in ("《", "》", "〈", "〉"):
            s = s.replace(junk, "")
        info["content"] = s

    # 金额：优先“：17750元”，其次“合计…元”
    # 金额优先级：含税合计 > 含税金额/总价 > 核算金额 > 合计；
    # 明确排除“不含税”“税额”“安措费”这类干扰项
    def _amt(pat):
        mm = re.search(pat, t)
        if not mm:
            return None
        try:
            return float(mm.group(1).replace(",", "").replace("，", ""))
        except ValueError:
            return None

    m = None
    for pat in (r"(?<!不)含\s*税\s*合\s*计[^\d]{0,12}([\d,，]+(?:\.\d+)?)",
                r"(?<!不)含\s*税\s*(?:总价|金额|价)[^\d]{0,12}([\d,，]+(?:\.\d+)?)",
                r"(?<!不)合\s*税\s*总\s*价[^\d]{0,12}([\d,，]+(?:\.\d+)?)",
                r"核\s*算\s*金\s*额[^\d]{0,12}([\d,，]+(?:\.\d+)?)",
                r"总\s*金\s*额[^\d]{0,12}([\d,，]+(?:\.\d+)?)"):
        v = _amt(pat)
        if v:
            m = (pat, v)
            break
    if not m:
        # 通用“：数字元”兜底，但跳过“不含税金额：…”——那是不含税价，
        # 不是含税合计，留给后面的不含税×(1+税率）兜底推算
        for mm in re.finditer(r"[：:]\s*([\d,，]+(?:\.\d+)?)\s*元", t):
            if "不含税" in t[max(0, mm.start() - 8):mm.start()]:
                continue
            try:
                v = float(mm.group(1).replace(",", "").replace("，", ""))
            except ValueError:
                continue
            if v:
                m = ("", v)
                break
    if not m:
        mm = re.search(r"合\s*计[^\d]{0,8}([\d,，]+(?:\.\d+)?)", t)
        m = (mm.group(1), None) if mm else None
    if m:
        v = m[1] if isinstance(m, tuple) and len(m) == 2 else None
        if v is None:
            try:
                v = float(str(m.group(1) if hasattr(m, "group") else m[0])
                          .replace(",", "").replace("，", ""))
            except Exception:
                v = None
        if v:
            info["amount"] = v

    # 不含税金额（用于和含税合计交叉校验）
    m = re.search(r"不\s*含\s*税[^\d]{0,12}([\d,，]+(?:\.\d+)?)", t)
    if m:
        v = parse_number(m.group(1))
        if v:
            info["untaxed"] = v

    # 税率：如“税率6%”“税率：6％”
    m = re.search(r"税\s*率[^\d]{0,6}(\d+(?:\.\d+)?)\s*[%％]", t)
    if m:
        info["tax"] = m.group(1)

    # 金额合理性：过滤明显异常的值；不含税+税率齐全但缺含税合计时兜底推算
    amt = info.get("amount")
    if amt is not None and (amt <= 0 or amt > 1e8):
        info.pop("amount", None)
        amt = None
    if amt is None and info.get("tax"):
        m2 = re.search(r"不含税(?:金额|价)?[^\d]{0,12}([\d,，]+(?:\.\d+)?)", t)
        if m2:
            try:
                excl = float(m2.group(1).replace(",", "").replace("，", ""))
                if 0 < excl <= 1e8:
                    info["amount"] = round(excl * (1 + float(info["tax"]) / 100), 2)
            except ValueError:
                pass
    return info