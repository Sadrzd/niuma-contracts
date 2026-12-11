# -*- coding: utf-8 -*-
"""合同类型库 & 其余文件清单（都存成 json，方便随公司模板一年一换）。"""
import json
import os

from .paths import (templates_root, writable_templates_root)

# ---------------------------------------------------------------------------
# 合同类型
# ---------------------------------------------------------------------------
DEFAULT_TYPES = [
    {"key": "施工合同", "name": "施工合同 · 园林绿化工程施工合同", "file": "施工合同.docx"},
    {"key": "材料采购合同", "name": "材料采购合同 · 园林绿化材料购销合同", "file": "材料采购合同.docx"},
    {"key": "服务合同", "name": "服务合同 · 园林绿化服务合同", "file": "服务合同.docx"},
    {"key": "机械租赁合同", "name": "机械租赁合同", "file": "机械租赁合同.docx"},
    {"key": "劳务合同", "name": "劳务分包合同 · 园林绿化劳务分包", "file": "劳务合同.docx"},
    {"key": "养护分包合同", "name": "养护分包合同 · 园林绿化养护合同", "file": "养护分包合同.docx"},
    {"key": "养护合同", "name": "养护合同 · 委托方/服务方版", "file": "养护合同范本.docx"},
    {"key": "测绘踏勘合同", "name": "测绘踏勘合同", "file": "测绘踏勘合同.docx"},
    {"key": "绿植租摆合同", "name": "绿植租摆服务合同", "file": "绿植租摆服务合同.docx"},
    {"key": "设计合同", "name": "建设工程设计合同", "file": "设计合同.docx"},
]


def _read_json(path, default):
    try:
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return default


def contracts_path():
    return os.path.join(writable_templates_root(), "contracts.json")


def load_contract_types():
    data = _read_json(contracts_path(), None)
    if not data:
        data = _read_json(os.path.join(templates_root(), "contracts.json"), None)
    if isinstance(data, dict):
        data = data.get("types")
    if not isinstance(data, list) or not data:
        data = DEFAULT_TYPES
    # 补齐：文件不存在就标出来
    out = []
    for t in data:
        if not isinstance(t, dict) or not t.get("key"):
            continue
        item = {"key": t["key"], "name": t.get("name") or t["key"],
                "file": t.get("file") or (t["key"] + ".docx")}
        item["exists"] = _contract_exists(item["file"])
        out.append(item)
    return out or [dict(t, exists=True) for t in DEFAULT_TYPES]


def _contract_exists(fn):
    for base in (writable_templates_root(), templates_root()):
        if os.path.exists(os.path.join(base, "docx", fn)):
            return True
    return False


def contract_file_for(key):
    for t in load_contract_types():
        if t["key"] == key:
            return t["file"]
    return "施工合同.docx"


def contract_keys():
    return [t["key"] for t in load_contract_types()]


def contract_names():
    return [t["name"] for t in load_contract_types()]


def key_of_name(name):
    for t in load_contract_types():
        if t["name"] == name:
            return t["key"]
    return name


def save_contract_types(types):
    p = contracts_path()
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "w", encoding="utf-8") as f:
        json.dump({"types": types}, f, ensure_ascii=False, indent=2)


# ---------------------------------------------------------------------------
# 其余文件
# ---------------------------------------------------------------------------
DEFAULT_OTHERS = [
    {"key": "commit6", "name": "6、承诺书.docx", "tpl": "承诺书6.docx", "kind": "docx", "on": True},
    {"key": "safety", "name": "7、安全生产责任书.docx", "tpl": "安全生产责任书.docx",
     "kind": "copy", "on": True},
    {"key": "commit7", "name": "7、承诺书.docx", "tpl": "承诺书7.docx", "kind": "docx", "on": True},
    {"key": "joint8", "name": "8、联合承诺.docx", "tpl": "联合承诺8.docx", "kind": "docx", "on": True},
    {"key": "supplement", "name": "补充协议.docx", "tpl": "补充协议.docx", "kind": "docx", "on": True},
    {"key": "seal_contract", "name": "景观河道工程维护合同用章申请.xlsx",
     "tpl": "合同用章申请.xlsx", "kind": "seal_form", "on": True},
    {"key": "seal_bid", "name": "景观河道招标文件盖章申请.docx",
     "tpl": "招标文件盖章申请.docx", "kind": "docx", "on": True},
    {"key": "list_noprice", "name": "合同与承诺书后附清单.xlsx", "tpl": "", "kind": "list_noprice", "on": True},
    {"key": "list_price", "name": "联合承诺后附清单.xlsx", "tpl": "", "kind": "list_price", "on": True},
]

KIND_LABEL = {
    "docx": "按占位符填（Word）",
    "copy": "原样复制",
    "seal_form": "合同用章申请（按单元格填）",
    "list_noprice": "后附清单（无单价）",
    "list_price": "后附清单（含单价）",
}


def others_path():
    return os.path.join(writable_templates_root(), "others.json")


def load_others():
    data = _read_json(others_path(), None)
    if not data:
        data = _read_json(os.path.join(templates_root(), "others.json"), None)
    if isinstance(data, dict):
        data = data.get("items")
    if not isinstance(data, list) or not data:
        data = DEFAULT_OTHERS
    out = []
    for it in data:
        if not isinstance(it, dict) or not it.get("name"):
            continue
        out.append({
            "key": it.get("key") or it["name"],
            "name": it["name"],
            "tpl": it.get("tpl") or "",
            "kind": it.get("kind") or "docx",
            "on": bool(it.get("on", True)),
        })
    return out


def save_others(items):
    p = others_path()
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "w", encoding="utf-8") as f:
        json.dump({"items": items}, f, ensure_ascii=False, indent=2)


def ensure_defaults():
    """第一次运行时，把默认配置写到 exe 旁边，方便用户直接改。"""
    base = writable_templates_root()
    cp = os.path.join(base, "contracts.json")
    op = os.path.join(base, "others.json")
    if not os.path.exists(cp):
        save_contract_types(DEFAULT_TYPES)
    if not os.path.exists(op):
        save_others(DEFAULT_OTHERS)
