# -*- coding: utf-8 -*-
"""把公司 2026年3月定稿版 的空白合同范本，词条化成可自动填的模板。

空白范本的字段是“标签 + 一片空白”，所以按“标签后插入 {{TOKEN}}”的方式处理。
运行一次即可：python tools\\build_contracts.py
"""
import os
import re
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

from core.docxfiller import (  # noqa: E402
    _apply_span, _flex_pattern, _iter_paragraph_elements, _t_children,
    accept_tracked_changes, dump_text, insert_run_at)

SRC = os.path.join(ROOT, "_fanben")          # 已转好的 docx 空白范本
DST = os.path.join(ROOT, "templates", "docx")

# ---------------------------------------------------------------------------
# 规则：(标签, 标签后面的文字, 占位符, 是否连后面的文字一起替换)
#   after 为空 = 只把标签后面的空白换成占位符
#   需要整段替换示例文字的，consume=True
# ---------------------------------------------------------------------------
RULES = {
    "机械租赁合同样本.docx": [
        ("工程名称：", "", "工程名称"),
        ("租赁内容：", "", "采购内容"),
        ("签订日期：", "", "签订日期"),
        ("三、租赁期：", "", "工期说明"),
        ("合同金额（含税）：", "元", "合同金额"),
        ("元，税率", "%；", "税率"),
        ("金额大写：", "。", "金额大写"),
        ("项目经理姓名：", "，身份证号", "项目经理"),
        ("，身份证号：", "", "项目经理身份证"),
        ("乙方（出租方）：", "", "承包方"),
        ("乙方（盖章）：", "", "承包方"),
    ],
    "劳务合同.docx": [
        ("工程名称：", "", "工程名称"),
        ("分包内容：", "", "施工项目"),
        ("签订日期：", "", "签订日期"),
        ("甲方：", "", "甲方名称"),
        ("乙方：", "", "承包方"),
        ("3.2工程地点：", "", "工程地点"),
        ("3.4提供劳务内容：", "", "工程内容"),
        ("4.1开工日期：", "", "开工日期"),
        ("4.2竣工日期：", "", "竣工日期"),
        ("4.3养护/质保日期：", "", "质保期"),
        ("劳务费（含税）：", "元", "合同金额"),
        ("元，税率", "%；", "税率"),
        ("金额大写：", "。", "金额大写"),
        ("项目经理姓名：", "，身份证号", "项目经理"),
        ("，身份证号：", "", "项目经理身份证"),
    ],
    "养护分包合同.docx": [
        ("项目名称：", "", "工程名称"),
        ("养护内容：", "", "工程内容"),
        ("签订日期：", "", "签订日期"),
        ("甲方：", "", "甲方名称"),
        ("乙方：", "", "承包方"),
        ("3.2、养护地点：", "翠亨路（前进道-光明道）", "工程地点", True),
        ("3.3、养护内容：", "绿地养护涉及的全部内容。", "工程内容", True),
        ("2.8、乙方项目负责人：姓名", "身份证号：", "项目经理"),
        ("身份证号：", "", "项目经理身份证"),
        
        
    ],
    "养护合同范本.docx": [
        ("项目名称：", "", "工程名称"),
        ("养护内容：", "", "工程内容"),
        ("签订日期：", "", "签订日期"),
        ("1.1养护地点:", "", "工程地点"),
        ("1.2养护内容：", "", "工程内容"),
        ("合同金额（含税）：", "元", "合同金额"),
        ("元，税率", "%；", "税率"),
        ("金额大写：", "。", "金额大写"),
        ("项目经理姓名：", "，身份证号", "项目经理"),
        ("，身份证号：", "", "项目经理身份证"),
        ("10.1合同订立时间：", "年       月     日", "签约日期", True),
    ],
    "测绘踏勘合同.docx": [
        ("承揽方（乙方）：", "", "承包方"),
        ("承揽方测绘资质等级：", "", "服务资质"),
        ("签订时间：", "", "签订日期"),
        ("测绘位置：", "", "工程地点"),
        ("测绘内容：", "", "工程内容"),
    ],
    "绿植租摆服务合同.docx": [
        ("甲方：", "", "甲方名称"),
        ("乙方：", "", "承包方"),
        ("本合同总价款为人民币", "元", "合同金额"),
        ("（大写：", "元整", "金额大写", True),
        ("含税，税率", "%", "税率"),
        ("服务期间：", "202  年  月   日至202  年  月  日", "服务期间", True),
    ],
    "设计合同.docx": [
        ("工程名称：", "", "工程名称"),
        ("工程地点：", "", "工程地点"),
        ("工程规模：", "", "工程内容"),
        ("本合同的总设计费", "元", "合同金额"),
        ("大写人民币", "元整", "金额大写", True),
        ("以上价款均为含税价款，税率", "%", "税率"),
    ],
}


def _has_underline(r_el):
    rpr = r_el.find(qn("w:rPr"))
    if rpr is None:
        return False
    u = rpr.find(qn("w:u"))
    if u is None:
        return False
    return u.get(qn("w:val")) not in (None, "none")


def _insert(p_el, before, after, token, consume=False, rest=False, nth=0):
    """在段落里找到 before 后面的那一段空白（或示例文字），换成 {{token}}。

    rest=True   标签后面的内容整段换成占位符
    nth        同一条规则在一个段落里出现多次时，第几次（0 起）
    """
    ts = _t_children(p_el)
    if not ts:
        return False
    texts = [t.text or "" for t in ts]
    starts, pos = [], 0
    for tx in texts:
        starts.append(pos)
        pos += len(tx)
    full = "".join(texts)

    pat = re.compile(_flex_pattern(before))
    m = None
    for i, cand in enumerate(pat.finditer(full)):
        if i == nth:
            m = cand
            break
    if m is None:
        return False
    s = m.end()
    e = s
    while e < len(full) and full[e] in " \u3000\t":
        e += 1
    if rest:
        e = len(full)
    elif consume and after:
        if full[e:e + len(after)] != after:
            return False
        e += len(after)
    elif after:
        if full[e:e + len(after)] != after:
            return False
    if "{{" in full[s:e]:
        return False

    # 格式来源：这块空白所在的 run（保留下划线和字体）；没有空白就找旁边带下划线的
    si = max(j for j in range(len(starts)) if starts[j] <= s)
    rpr_src = ts[si].getparent()
    if not _has_underline(rpr_src):
        for k in (si + 1, si - 1):
            if 0 <= k < len(ts) and _has_underline(ts[k].getparent()):
                rpr_src = ts[k].getparent()
                break

    tok = "{{" + token + "}}"
    insert_run_at(p_el, s, tok, rpr_source=rpr_src)
    if e > s:
        ts2 = _t_children(p_el)
        texts2 = [t.text or "" for t in ts2]
        starts2, acc = [], 0
        for tx in texts2:
            starts2.append(acc)
            acc += len(tx)
        if acc >= e + len(tok):
            _apply_span(ts2, texts2, starts2, s + len(tok), e + len(tok), "")
    return True


def tokenize_blank(src, dst, rules):
    doc = Document(src)
    accept_tracked_changes(doc)
    n = 0
    for p_el in _iter_paragraph_elements(doc.element.body):
        for rule in rules:
            before, after, token = rule[0], rule[1], rule[2]
            consume = rule[3] if len(rule) > 3 else False
            if _insert(p_el, before, after, token, consume):
                n += 1
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    doc.save(dst)
    return n


def main():
    print("== 空白范本词条化 ==")
    for name, rules in RULES.items():
        src = os.path.join(SRC, name)
        dst = os.path.join(DST, name)
        if not os.path.exists(src):
            print("  !! 缺文件", src)
            continue
        n = tokenize_blank(src, dst, rules)
        need = sum(1 for _ in rules)
        flag = "" if n >= need else f"  （规则 {need} 条，命中 {n} 条）"
        print(f"  {name:<22} 插入 {n:>2} 处{flag}")

    # 把没被占用的“原始空白范本”留一份，方便以后重新生成
    orig = os.path.join(ROOT, "templates", "_source_blank")
    os.makedirs(orig, exist_ok=True)
    for name in RULES:
        s = os.path.join(SRC, name)
        if os.path.exists(s):
            shutil.copyfile(s, os.path.join(orig, name))
    print("原始空白范本已备份到 templates\\_source_blank")


if __name__ == "__main__":
    main()
