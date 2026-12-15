# -*- coding: utf-8 -*-
"""按步骤生成整套文件。"""
import os
import re
import shutil
from datetime import date

from .docxfiller import copy_file, fill_docx
from .models import ProjectData, dot_date
from .paths import tpl_docx, tpl_static, tpl_xlsx
from .xlsxfiller import fill_cells, fill_price_table


def safe_name(s: str) -> str:
    s = (s or "").strip()
    s = re.sub(r'[\\/:*?"<>|\r\n\t]', "", s)
    return s[:120]


def ensure_dir(p: str) -> str:
    os.makedirs(p, exist_ok=True)
    return p


def _sheet_date(p: ProjectData) -> str:
    if p.audit_date:
        return p.audit_date
    if p.sign_date:
        return dot_date(p.sign_date)
    return dot_date(date.today())


def project_dir(root: str, p: ProjectData) -> str:
    name = safe_name(p.folder_name) or safe_name(
        f"{p.audit_date or dot_date(date.today())}{p.short_name}")
    return os.path.join(root, name)


# --------------------------------------------------------------------------
# 各类清单（后附清单是合同/承诺书的附件，由你提供的清单转成统一格式）
# --------------------------------------------------------------------------
def write_item_list(p: ProjectData, dst: str, with_price: bool) -> str:
    src = tpl_xlsx("联合承诺后附清单.xlsx" if with_price else "合同与承诺书后附清单.xlsx")
    return fill_price_table(src, dst, p.project_name, _sheet_date(p),
                            p.price_rows(), total_label="合计")


# --------------------------------------------------------------------------
# 单份文件
# --------------------------------------------------------------------------
def gen_audit(p: ProjectData, out_dir: str) -> str:
    short = safe_name(p.short_name)
    dst = os.path.join(out_dir, f"2、核算申请单{short}.docx")
    fill_docx(tpl_docx("核算申请单.docx"), dst, p.tokens())
    return os.path.basename(dst)


def gen_bid_doc(p: ProjectData, out_dir: str) -> str:
    short = safe_name(p.short_name)
    dst = os.path.join(out_dir, f"3、招标任务书-河道养护-{short}.docx")
    fill_docx(tpl_docx("招标任务书.docx"), dst, p.tokens())
    return os.path.basename(dst)


def contract_filename(p: ProjectData) -> str:
    return f"{safe_name(p.short_name)}合同.docx"


def gen_contract(p: ProjectData, out_dir: str, filename: str = "") -> str:
    from .library import contract_file_for
    tpl_name = contract_file_for(p.contract_type)
    dst = os.path.join(out_dir, safe_name(filename) or contract_filename(p))
    tables = None
    if p.contract_type == "材料采购合同":
        tables = {0: {"header_rows": 1, "rows": p.material_rows()}}
    fill_docx(tpl_docx(tpl_name), dst, p.tokens(), tables=tables,
              taxpayer=getattr(p, "taxpayer", ""))
    return os.path.basename(dst)


def gen_commit6(p: ProjectData, out_dir: str) -> str:
    dst = os.path.join(out_dir, "6、承诺书.docx")
    fill_docx(tpl_docx("承诺书6.docx"), dst, p.tokens())
    return os.path.basename(dst)


def gen_safety(p: ProjectData, out_dir: str) -> str:
    dst = os.path.join(out_dir, "7、安全生产责任书.docx")
    copy_file(tpl_static("安全生产责任书.docx"), dst)
    return os.path.basename(dst)


def gen_commit7(p: ProjectData, out_dir: str) -> str:
    dst = os.path.join(out_dir, "7、承诺书.docx")
    fill_docx(tpl_docx("承诺书7.docx"), dst, p.tokens())
    return os.path.basename(dst)


def gen_joint8(p: ProjectData, out_dir: str) -> str:
    dst = os.path.join(out_dir, "8、联合承诺.docx")
    fill_docx(tpl_docx("联合承诺8.docx"), dst, p.tokens())
    return os.path.basename(dst)


def gen_supplement(p: ProjectData, out_dir: str) -> str:
    dst = os.path.join(out_dir, "补充协议.docx")
    fill_docx(tpl_docx("补充协议.docx"), dst, p.tokens())
    return os.path.basename(dst)


def gen_seal_contract(p: ProjectData, out_dir: str) -> str:
    dst = os.path.join(out_dir, "景观河道工程维护合同用章申请.xlsx")
    fill_cells(tpl_xlsx("合同用章申请.xlsx"), dst, p.seal_form_cells())
    return os.path.basename(dst)


def gen_seal_bid(p: ProjectData, out_dir: str) -> str:
    dst = os.path.join(out_dir, "景观河道招标文件盖章申请.docx")
    fill_docx(tpl_docx("招标文件盖章申请.docx"), dst, p.tokens())
    return os.path.basename(dst)


def gen_attached_lists(p: ProjectData, out_dir: str):
    made = []
    for name, wp in (("合同与承诺书后附清单.xlsx", False),
                     ("联合承诺后附清单.xlsx", True)):
        dst = os.path.join(out_dir, name)
        write_item_list(p, dst, wp)
        made.append(name)
    return made


def gen_others(p: ProjectData, out_dir: str, items=None) -> list:
    """按 templates\\others.json 的清单生成“其余文件”。"""
    from .library import load_others

    items = items if items is not None else load_others()
    ensure_dir(out_dir)
    made = []
    for it in items:
        if not it.get("on", True):
            continue
        name = safe_name(it.get("name") or "")
        if not name:
            continue
        kind = it.get("kind") or "docx"
        dst = os.path.join(out_dir, name)
        if kind == "docx":
            fill_docx(tpl_docx(it["tpl"]), dst, p.tokens(),
                      taxpayer=getattr(p, "taxpayer", ""))
        elif kind == "copy":
            src = tpl_docx(it["tpl"])
            if not os.path.exists(src):
                src = tpl_static(it["tpl"])
            copy_file(src, dst)
        elif kind == "seal_form":
            fill_cells(tpl_xlsx(it["tpl"]), dst, p.seal_form_cells())
        elif kind == "list_noprice":
            # 后附清单：拿第①步的原始清单改造成干净的表（去图片、去现场照片、
            # 维修内容→规格型号、位置→备注，几个表就出几个表）
            src = getattr(p, "list_file", "") or ""
            done = False
            if src and os.path.exists(src):
                try:
                    from .rebuild import rebuild_attachment_list
                    rebuild_attachment_list(src, dst)
                    done = True
                except Exception:
                    done = False
            if not done:
                write_item_list(p, dst, False)
        elif kind == "list_price":
            src = getattr(p, "price_file", "") or ""
            if src and os.path.exists(src):
                copy_file(src, dst)          # 综合单价表原件原样复制
            else:
                write_item_list(p, dst, True)
        else:
            continue
        made.append(name)
    return made


# --------------------------------------------------------------------------
# 分步 & 全部
# --------------------------------------------------------------------------
STEPS = [
    ("items", "① 工程量清单"),
    ("audit", "② 核算申请"),
    ("price", "③ 核算结果"),
    ("bid", "④ 招标任务书"),
    ("award", "⑤ 中标结果"),
    ("contract", "⑥ 合同"),
    ("rest", "⑦ 其余文件"),
]


def run_step(key: str, p: ProjectData, out_dir: str, extra=None) -> list:
    extra = extra or {}
    ensure_dir(out_dir)
    if key in ("items", "price"):
        return []          # 清单由你自己做，这里不生成文件
    if key == "audit":
        return [] if not p.need_audit else [gen_audit(p, out_dir)]
    if key == "bid":
        return [gen_bid_doc(p, out_dir)]
    if key == "award":
        return []      # 中标信息已在界面上记住；用章申请统一在第⑦步生成
    if key == "contract":
        return [gen_contract(p, out_dir, extra.get("contract_file", ""))]
    if key == "rest":
        return gen_others(p, out_dir, extra.get("items"))
    return []


def generate_all(p: ProjectData, out_dir: str, contract_file: str = "") -> list:
    ensure_dir(out_dir)
    made = []
    if p.need_audit:
        made.append(gen_audit(p, out_dir))
    made += [
        gen_bid_doc(p, out_dir),
        gen_contract(p, out_dir, contract_file),
    ]
    made += gen_others(p, out_dir)
    return made
