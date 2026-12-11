# -*- coding: utf-8 -*-
"""docx 模板填充引擎。

要点：
1. Word 常把一句话拆成多个 run，替换必须跨 run 进行，并保留第一个 run 的格式；
2. 原文里的空白（半角/全角/多个）很随意，因此替换支持“空白宽松匹配”：
   规则里的空白当作 \\s* 处理，避免因为多打了一个空格就漏替换。
"""
import copy
import os
import re
import shutil
import zipfile

from docx import Document
from docx.oxml.ns import qn

TOKEN_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
_WS_RUN = re.compile(r"([ \u3000\t\r\n]+)")


def _set_t(t_el, text):
    t_el.text = text
    if text != text.strip():
        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    elif t_el.get("{http://www.w3.org/XML/1998/namespace}space") is not None:
        del t_el.attrib["{http://www.w3.org/XML/1998/namespace}space"]


def _owner_p(t_el):
    node = t_el.getparent()
    while node is not None and node.tag != qn("w:p"):
        node = node.getparent()
    return node


def _t_children(p_el):
    return [t for t in p_el.iter(qn("w:t")) if _owner_p(t) is p_el]


def _iter_paragraph_elements(container):
    for p in container.iter(qn("w:p")):
        yield p


def _flex_pattern(s):
    out = []
    for tk in _WS_RUN.split(s):
        if not tk:
            continue
        if tk.strip() == "":
            out.append(r"\s*")
        else:
            out.append(re.escape(tk))
    pat = "".join(out)
    # 占位符花括号前后允许随意空格：{{ 工程名称 }}
    pat = pat.replace(r"\{\{", r"\{\{\s*", 1)
    if pat.endswith(r"\}\}"):
        pat = pat[:-4] + r"\s*\}\}"
    return pat


def _apply_span(ts, texts, starts, s, e, new):
    """把拼接文本中的 [s, e) 换成 new，保持 run 结构。"""
    si = max(j for j in range(len(starts)) if starts[j] <= s)
    ej = max(j for j in range(len(starts)) if starts[j] < e)
    if si == ej:
        off = s - starts[si]
        texts[si] = texts[si][:off] + new + texts[si][off + (e - s):]
    else:
        texts[si] = texts[si][: s - starts[si]] + new
        for j in range(si + 1, ej):
            texts[j] = ""
        texts[ej] = texts[ej][e - starts[ej]:]
    for t, tx in zip(ts, texts):
        if (t.text or "") != tx:
            _set_t(t, tx)


def replace_in_paragraph(p_el, mapping, flexible=True, max_rounds=60):
    """在单个段落 XML 内做替换。mapping: {old_text: new_text}。"""
    if not mapping:
        return 0
    keys = sorted(mapping.keys(), key=len, reverse=True)
    if flexible:
        patterns = [(k, re.compile(_flex_pattern(k))) for k in keys]
    else:
        patterns = [(k, None) for k in keys]
    count = 0
    for _ in range(max_rounds):
        ts = _t_children(p_el)
        if not ts:
            return count
        texts = [t.text or "" for t in ts]
        starts, pos = [], 0
        for tx in texts:
            starts.append(pos)
            pos += len(tx)
        full = "".join(texts)
        hit = None
        for k, pat in patterns:
            if pat is None:
                i = full.find(k)
                if i != -1:
                    hit = (k, i, i + len(k))
                    break
            else:
                m = pat.search(full)
                if m:
                    hit = (k, m.start(), m.end())
                    break
        if hit is None:
            return count
        k, s, e = hit
        if s == e:  # 空匹配，跳过防止死循环
            return count
        _apply_span(ts, texts, starts, s, e, str(mapping[k]))
        count += 1
    return count


def set_paragraph_text(p_el, text):
    ts = _t_children(p_el)
    if not ts:
        return
    _set_t(ts[0], text)
    for t in ts[1:]:
        _set_t(t, "")


def make_run(text, rpr_source=None, like_run=None):
    """造一个新 run：文字为 text，字符格式取自 rpr_source（或复制 like_run）。"""
    from docx.oxml import OxmlElement

    r = OxmlElement("w:r")
    src_rpr = None
    if rpr_source is not None:
        src_rpr = rpr_source.find(qn("w:rPr"))
    elif like_run is not None:
        src_rpr = like_run.find(qn("w:rPr"))
    if src_rpr is not None:
        r.append(copy.deepcopy(src_rpr))
    t = OxmlElement("w:t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)
    return r


def insert_run_at(p_el, pos, text, rpr_source=None):
    """在段落第 pos 个字符处插入一个新 run（保留原 run 的文字，只是切开）。

    rpr_source：格式模板 run（元素）。下划线、字体、字号都跟着它走。
    """
    ts = _t_children(p_el)
    if not ts:
        return False
    texts = [t.text or "" for t in ts]
    starts, acc = [], 0
    for tx in texts:
        starts.append(acc)
        acc += len(tx)
    si = max(j for j in range(len(starts)) if starts[j] <= pos)
    t_el = ts[si]
    r_el = t_el.getparent()
    off = pos - starts[si]
    original = texts[si]

    _set_t(t_el, original[:off])
    new_r = make_run(text, rpr_source=rpr_source, like_run=r_el)
    rest = original[off:]
    if rest:
        tail_r = make_run(rest, like_run=r_el)
        r_el.addnext(tail_r)
        r_el.addnext(new_r)
    else:
        r_el.addnext(new_r)
    return True


def _containers(doc):
    yield doc.element.body
    for section in doc.sections:
        for part in (section.header, section.footer,
                     section.first_page_header, section.first_page_footer,
                     section.even_page_header, section.even_page_footer):
            try:
                if part is not None and not part.is_linked_to_previous:
                    yield part._element
            except Exception:
                continue


def accept_tracked_changes(doc):
    """接受全部修订（把 w:ins 的内容保留、w:del 的内容删掉、格式修订清除）。

    参考文件里常有未接受的修订，若不清掉，生成的文件在 Word/WPS 里会显示修订痕迹。
    返回处理的修订数量。
    """
    n = 0
    roots = list(_containers(doc))
    for root in roots:
        for tag in ("w:del", "w:moveFrom"):
            for el in list(root.iter(qn(tag))):
                if el.getparent() is not None:
                    el.getparent().remove(el)
                    n += 1
        for tag in ("w:ins", "w:moveTo"):
            for el in list(root.iter(qn(tag))):
                parent = el.getparent()
                if parent is None:
                    continue
                idx = list(parent).index(el)
                for child in list(el):
                    parent.insert(idx, child)
                    idx += 1
                parent.remove(el)
                n += 1
        for tag in ("w:rPrChange", "w:pPrChange", "w:tblPrChange", "w:trPrChange",
                    "w:tcPrChange", "w:sectPrChange", "w:numberingChange"):
            for el in list(root.iter(qn(tag))):
                if el.getparent() is not None:
                    el.getparent().remove(el)
                    n += 1
    return n


def replace_in_doc(doc, mapping, flexible=True):
    total = 0
    if not mapping:
        return total
    for root in _containers(doc):
        for p_el in _iter_paragraph_elements(root):
            total += replace_in_paragraph(p_el, mapping, flexible=flexible)
    return total


def _clear_missing_tokens(doc, values):
    for root in _containers(doc):
        for p_el in _iter_paragraph_elements(root):
            ts = _t_children(p_el)
            if not ts:
                continue
            full = "".join(t.text or "" for t in ts)
            if "{{" not in full:
                continue
            for m in sorted(set(TOKEN_RE.findall(full)), key=len, reverse=True):
                if m not in values:
                    # 连花括号一起清掉，避免留下 {{}}
                    replace_in_paragraph(p_el, {"{{%s}}" % m: ""}, flexible=True)


def token_values(values):
    return {f"{{{{{k}}}}}": str(v) for k, v in values.items() if v is not None}


TAXPAYER_CHOICES = ["一般纳税人", "小规模纳税人", "其他"]


def apply_taxpayer_boxes(doc, choice):
    """把合同里"一般纳税人□ 小规模纳税人□ 其他□"的方框按选择打勾。

    这些框是 Wingdings 符号：00FE=☑ 00A8=☐。
    """
    if choice not in TAXPAYER_CHOICES:
        return 0
    idx = TAXPAYER_CHOICES.index(choice)
    n = 0
    for root in _containers(doc):
        for p_el in _iter_paragraph_elements(root):
            ts = _t_children(p_el)
            if not ts:
                continue
            full = "".join(t.text or "" for t in ts)
            if "一般纳税人" not in full or "小规模纳税人" not in full:
                continue
            syms = p_el.findall(".//" + qn("w:sym"))
            if len(syms) < 3:
                continue
            for i, sym in enumerate(syms[:3]):
                sym.set(qn("w:font"), "Wingdings")
                sym.set(qn("w:char"), "00FE" if i == idx else "00A8")
            n += 1
    return n

def fill_docx(src, dst, values, tables=None, taxpayer=None):
    """按 {{TOKEN}} 填充；tables 可按需重建表格。"""
    doc = Document(src)
    accept_tracked_changes(doc)
    _clear_missing_tokens(doc, values)
    replace_in_doc(doc, token_values(values), flexible=True)
    if taxpayer:
        apply_taxpayer_boxes(doc, taxpayer)
    if tables:
        for idx, spec in tables.items():
            try:
                tbl = doc.tables[idx]
            except IndexError:
                continue
            fill_table_rows(tbl, spec.get("rows") or [],
                            header_rows=spec.get("header_rows", 1))
    os.makedirs(os.path.dirname(os.path.abspath(dst)) or ".", exist_ok=True)
    doc.save(dst)
    return dst


def tokenize_docx(src, dst, mapping):
    """把具体文字换成 {{TOKEN}}，用于制作模板。mapping: {old_text: token}"""
    doc = Document(src)
    changed = accept_tracked_changes(doc)
    if changed:
        print(f"      （已接受 {changed} 处修订痕迹）")
    n = replace_in_doc(doc, mapping, flexible=True)
    os.makedirs(os.path.dirname(os.path.abspath(dst)) or ".", exist_ok=True)
    doc.save(dst)
    return n


def set_cell_text(cell, text):
    """改单元格文字但保留第一个 run 的格式。"""
    paras = cell.paragraphs
    if not paras:
        cell.text = str(text)
        return
    p = paras[0]
    runs = p.runs
    text = str(text)
    if not runs:
        p.add_run(text)
    else:
        runs[0].text = text
        for r in runs[1:]:
            r._element.getparent().remove(r._element)
    for extra in paras[1:]:
        extra._element.getparent().remove(extra._element)


def fill_table_rows(table, rows_data, header_rows=1):
    """保留表头，用 rows_data（二维列表）重建数据行，克隆首行数据行的格式。"""
    tbl = table._tbl
    trs = tbl.findall(qn("w:tr"))
    if not trs:
        return 0
    tpl_index = header_rows if len(trs) > header_rows else len(trs) - 1
    template_tr = trs[tpl_index]
    for tr in trs[header_rows:]:
        tbl.remove(tr)
    ncols = len(table.columns)
    for values in rows_data:
        new_tr = copy.deepcopy(template_tr)
        for tc in new_tr.findall(qn("w:tc")):
            tc_pr = tc.find(qn("w:tcPr"))
            if tc_pr is not None:
                for tag in ("w:gridSpan", "w:vMerge"):
                    el = tc_pr.find(qn(tag))
                    if el is not None:
                        tc_pr.remove(el)
        tbl.append(new_tr)
        row = table.rows[-1]
        cells = row.cells
        for i in range(min(ncols, len(cells))):
            set_cell_text(cells[i], values[i] if i < len(values) else "")
    return len(rows_data)


def dump_text(path):
    """调试用：导出段落与表格文字。"""
    doc = Document(path)
    out = []
    for p in doc.paragraphs:
        if p.text.strip():
            out.append(p.text)
    for t in doc.tables:
        for row in t.rows:
            seen = set()
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                if c.text.strip():
                    out.append(c.text)
    return out


def docx_has_macros(path):
    try:
        with zipfile.ZipFile(path) as z:
            return any(n.endswith("vbaProject.bin") for n in z.namelist())
    except Exception:
        return False


def copy_file(src, dst):
    os.makedirs(os.path.dirname(os.path.abspath(dst)) or ".", exist_ok=True)
    shutil.copyfile(src, dst)
