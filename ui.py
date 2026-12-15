# -*- coding: utf-8 -*-
"""主界面：按“工程量 → 核算 → 招标 → 中标 → 合同 → 其余”七步走。"""
import json
import os
import re
import shutil
import subprocess
import sys
import tkinter as tk
import traceback
from datetime import date, datetime, timedelta
from tkinter import filedialog, messagebox, simpledialog, ttk

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _DND_BASE = TkinterDnD.Tk
    _DND_OK = True
except Exception:                       # 没有拖拽组件也能正常用
    DND_FILES = None
    _DND_BASE = tk.Tk
    _DND_OK = False

from core import generator
from core import library
from core import recycle
from core.importers import guess_date_from_name, import_list_file, parse_tsv
from core.models import (CONTRACT_TYPES, Item, ProjectData, cn_date, dot_date,
                         duration_days, guess_location, parse_date, to_workday,
                         strip_leading_year)
from core.money import rmb_upper
from core.paths import settings_path, templates_root, writable_templates_root
from core import reader

APP_TITLE = "牛马合同生成器 · 测试版 1.0"
DEFAULT_ROOT = r"G:\水务维修养护\维护"
CONTRACTORS = [
    "天津宇珂电力工程有限公司",
    "天津江河建设工程有限公司",
    "天津科鼎建筑工程有限公司",
    "天津盛大建筑工程有限公司",
    "天津鸿大建筑工程有限公司",
    "天津鸿盛基业建筑工程有限公司",
    "中行（天津）建设集团有限公司",
    "天津市旭鹏建筑工程有限公司",
    "天津市武清区天成彩苑图文工作室",
]
PM_DEFAULT = [{"name": "任杰", "phone": "13642101276", "id": "12022219920304751X"}]
PM_LIST = [(x["name"], x["id"], x["phone"]) for x in PM_DEFAULT]
PARENTS = ["景观河道绿化养管及水面保洁项目", "景观河道绿化管护项目"]
STEPS = [
    ("items", "① 我的清单", "选你自己做的工程量/综合单价清单，软件只读它"),
    ("audit", "② 核算申请", "生成《核算申请单》，报核算部"),
    ("price", "③ 工程施工费用核算表", "放入核算表，自动识别单价；原件会存进项目文件夹"),
    ("bid", "④ 招标任务书", "生成《招标任务书》，走招标程序"),
    ("award", "⑤ 中标结果", "确认中标单位与中标价"),
    ("contract", "⑥ 合同", "10 种合同任选（顶部合同类型里换）"),
    ("rest", "⑦ 其余文件", "承诺书、联合承诺、补充协议、用章申请等"),
]


def enable_dpi():
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


class ItemDialog(tk.Toplevel):
    FIELDS = [("name", "名称"), ("model", "型号/规格"), ("unit", "单位"),
              ("qty", "数量"), ("note", "备注"), ("price", "单价（元）")]

    def __init__(self, master, item: Item, title="编辑行"):
        super().__init__(master)
        self.title(title)
        self.resizable(False, False)
        self.item = item
        self.result = None
        self.vars = {}
        defaults = {"name": item.name, "model": item.model, "unit": item.unit,
                    "qty": item.qty_input, "note": item.note,
                    "price": self._num_str(item.price) if item.price else ""}
        for i, (key, label) in enumerate(self.FIELDS):
            ttk.Label(self, text=label).grid(row=i, column=0, sticky="e", padx=8, pady=5)
            v = tk.StringVar(value=defaults.get(key, ""))
            self.vars[key] = v
            ttk.Entry(self, textvariable=v, width=36).grid(row=i, column=1, sticky="we", padx=8, pady=5)
        ttk.Label(self, text="数量可以写“8天”“3人/天”这种文字，金额按其中认出的数字算。",
                  style="Hint.TLabel").grid(row=len(self.FIELDS), column=0, columnspan=2,
                                            sticky="w", padx=10)
        self.columnconfigure(1, weight=1)
        bar = ttk.Frame(self)
        bar.grid(row=len(self.FIELDS) + 1, column=0, columnspan=2, pady=10)
        ttk.Button(bar, text="确定", command=self._ok, width=10).pack(side="left", padx=6)
        ttk.Button(bar, text="取消", command=self.destroy, width=10).pack(side="left", padx=6)
        self.bind("<Return>", lambda e: self._ok())
        self.bind("<Escape>", lambda e: self.destroy())
        self.transient(master)
        self.grab_set()

    @staticmethod
    def _num_str(v):
        f = float(v)
        return str(int(f)) if f == int(f) else str(f)

    def _ok(self):
        qty_text, qty = "", 0.0
        raw = self.vars["qty"].get().strip()
        if raw:
            try:
                qty = float(raw)
            except ValueError:
                import re
                qty_text = raw
                m = re.search(r"\d+(\.\d+)?", raw)
                qty = float(m.group()) if m else 1.0
        try:
            price = float(self.vars["price"].get().strip() or 0)
        except ValueError:
            messagebox.showerror("提示", "单价请填数字", parent=self)
            return
        self.result = Item(
            name=self.vars["name"].get().strip(),
            model=self.vars["model"].get().strip(),
            unit=self.vars["unit"].get().strip(),
            qty=qty,
            qty_text=qty_text,
            note=self.vars["note"].get().strip(),
            price=price,
        )
        self.destroy()


TEMPLATE_FILES = {"施工合同": "施工合同.docx",
                  "材料采购合同": "材料采购合同.docx",
                  "服务合同": "服务合同.docx"}

TEMPLATE_TOKENS = [
    ("项目全称", "工程名称-施工项目全称"),
    ("工程名称", "大项目名称"),
    ("施工项目", "施工项目全称"),
    ("施工项目_无工程", "施工项目去掉“工程”"),
    ("承包方", "乙方 / 中标单位"),
    ("合同金额", "金额（只要数字）"),
    ("金额大写", "中文大写金额"),
    ("税率", "税率，如 9"),
    ("签订日期", "2026年11月13日"),
    ("开工日期", "2026年11月13日"),
    ("竣工日期", "2026年11月18日"),
    ("质保期", "无"),
    ("工期说明", "签订合同后5天内完工。"),
    ("工程地点", "……段。"),
    ("项目地点", "……"),
    ("工程内容", "含……安措费"),
    ("项目经理", "任杰"),
    ("项目经理电话", "13752520949"),
    ("项目经理身份证", "120222……"),
    ("付款方式", "……"),
    ("采购内容", "展牌"),
    ("交货开始", "2026年9月21日"),
    ("交货结束", "2026年9月22日"),
    ("质保天数", "365"),
    ("质保起算", "2026.9.23"),
    ("付款补充", "……"),
]


def _docx_has_token(path):
    try:
        from core.docxfiller import dump_text
        return any("{{" in t for t in dump_text(path))
    except Exception:
        return False


class TemplateImportDialog(tk.Toplevel):
    """导入 / 更换合同模板。"""

    def __init__(self, master, data: ProjectData):
        super().__init__(master)
        self.title("导入 / 更换合同模板")
        self.geometry("880x660")
        self.minsize(760, 520)
        self.data = data
        self.src = None
        self.entries = {}

        top = ttk.Frame(self)
        top.pack(fill="x", padx=14, pady=(12, 4))
        ttk.Label(top, text="要换哪个模板").pack(side="left")
        self._types = library.load_contract_types()
        self._tmap = {t["name"]: t for t in self._types}
        self.v_type = tk.StringVar(value=self._types[0]["name"] if self._types else "")
        cmb = ttk.Combobox(top, textvariable=self.v_type, values=list(self._tmap.keys()),
                           state="readonly", width=40)
        cmb.pack(side="left", padx=6)
        cmb.bind("<<ComboboxSelected>>", lambda e: self._show_current())
        ttk.Button(top, text="选择新模板文件（.docx）…",
                   command=self._pick).pack(side="left", padx=10)
        self.lbl_file = ttk.Label(top, text="未选择", style="Hint.TLabel")
        self.lbl_file.pack(side="left")

        ttk.Label(self, text="下面一栏填“新模板里现在写的是什么”，导入时会被换成左边的占位符。\n"
                             "已经是 {{…}} 占位符的模板，直接选文件导入就行，下面不用管。",
                  style="Hint.TLabel", justify="left").pack(anchor="w", padx=14)

        wrap = ttk.Frame(self)
        wrap.pack(fill="both", expand=True, padx=14, pady=8)
        canvas = tk.Canvas(wrap, highlightthickness=0)
        vs = ttk.Scrollbar(wrap, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=vs.set)
        canvas.pack(side="left", fill="both", expand=True)
        vs.pack(side="left", fill="y")
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-e.delta / 120), "units"))

        toks = self.data.tokens()
        for i, (key, desc) in enumerate(TEMPLATE_TOKENS):
            ttk.Label(inner, text=f"{{{{{key}}}}}", width=20).grid(
                row=i, column=0, sticky="w", padx=(4, 8), pady=3)
            ttk.Label(inner, text=desc, width=22, style="Hint.TLabel").grid(
                row=i, column=1, sticky="w", padx=(0, 8))
            e = ttk.Entry(inner, width=52)
            e.grid(row=i, column=2, sticky="we", padx=(0, 10), pady=3)
            val = toks.get(key, "")
            if val not in (None, ""):
                e.insert(0, str(val))
            self.entries[key] = e
        inner.columnconfigure(2, weight=1)

        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=14, pady=(0, 12))
        self.lbl_cur = ttk.Label(bar, text="", style="Hint.TLabel")
        self.lbl_cur.pack(side="left")
        ttk.Button(bar, text="导入并启用", style="Accent.TButton",
                   command=self._do_import).pack(side="right")
        ttk.Button(bar, text="取消", command=self.destroy).pack(side="right", padx=8)

        self._show_current()
        self.transient(master)
        self.grab_set()

    def _current_path(self):
        t = self._tmap.get(self.v_type.get()) or {}
        fn = t.get("file") or ((t.get("key") or "施工合同") + ".docx")
        return os.path.join(writable_templates_root(), "docx", fn)

    def _show_current(self):
        p = self._current_path()
        if os.path.exists(p):
            self.lbl_cur.configure(
                text="当前模板：" + os.path.basename(p) + "   "
                     + datetime.fromtimestamp(os.path.getmtime(p)).strftime("%Y-%m-%d %H:%M"))
        else:
            self.lbl_cur.configure(text="当前模板：不存在（生成时会用内置的）")

    def _pick(self):
        path = filedialog.askopenfilename(
            parent=self, title="选择新的合同模板",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")])
        if not path:
            return
        self.src = path
        self.lbl_file.configure(text=os.path.basename(path) + (
            "（含占位符，可直接导入）" if _docx_has_token(path) else ""))

    def _do_import(self):
        if not self.src:
            messagebox.showinfo("提示", "先点“选择新模板文件（.docx）…”。", parent=self)
            return
        t = self.v_type.get()
        dst = self._current_path()
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        try:
            from core.docxfiller import tokenize_docx
            bak = os.path.join(writable_templates_root(), "_backup")
            os.makedirs(bak, exist_ok=True)
            if os.path.exists(dst):
                shutil.copyfile(dst, os.path.join(
                    bak, f"{os.path.splitext(os.path.basename(dst))[0]}_"
                         f"{datetime.now():%Y%m%d_%H%M%S}.docx"))
            if _docx_has_token(self.src):
                shutil.copyfile(self.src, dst)
                n = -1
            else:
                mapping = {e.get().strip(): f"{{{{{k}}}}}"
                           for k, e in self.entries.items() if e.get().strip()}
                if not mapping:
                    messagebox.showwarning("没有可替换的文字",
                                           "下面一栏至少要填一项，否则新模板里的内容不会被替换。",
                                           parent=self)
                    return
                n = tokenize_docx(self.src, dst, mapping)
        except Exception as e:
            messagebox.showerror("导入失败", str(e), parent=self)
            return
        if n == 0:
            messagebox.showwarning(
                "一个字都没替换到",
                "你填的这些文字，在新模板里一个都没找到。\n\n"
                "请重新打开新模板，把里面的原文（比如那条具体的项目名、\n"
                "承包方、金额）原样抄到对应栏里再导入。", parent=self)
            try:
                os.remove(dst)
            except OSError:
                pass
            return
        messagebox.showinfo(
            "完成",
            f"「{t}」模板已更新" + ("（模板自带占位符，已直接启用）" if n < 0 else f"（替换了 {n} 处）") +
            "\n\n以后生成合同就用这个新模板。\n旧模板已备份到 templates\\_backup。",
            parent=self)
        self.destroy()


def list_projects(root):
    out = []
    if not root or not os.path.isdir(root):
        return out
    try:
        names = os.listdir(root)
    except OSError:
        return out
    for name in names:
        d = os.path.join(root, name)
        if not os.path.isdir(d) or name.startswith("."):
            continue
        j = os.path.join(d, "_项目数据.json")
        info = {"folder": name, "path": d, "json": j if os.path.exists(j) else "",
                "name": name, "ctype": "", "mtime": os.path.getmtime(d)}
        if info["json"]:
            try:
                with open(j, "r", encoding="utf-8") as f:
                    data = json.load(f)
                info["name"] = data.get("project_name") or name
                info["ctype"] = data.get("contract_type") or ""
                info["mtime"] = os.path.getmtime(j)
            except Exception:
                pass
        info["mtime_str"] = datetime.fromtimestamp(info["mtime"]).strftime("%Y-%m-%d %H:%M")
        out.append(info)
    out.sort(key=lambda x: x["mtime"], reverse=True)
    return out


class ProjectBrowser(tk.Toplevel):
    """可视化项目选择窗口。"""

    def __init__(self, master, root, on_open, on_deleted=None):
        super().__init__(master)
        self.title("我的项目")
        self.geometry("920x540")
        self.minsize(760, 420)
        self.root_dir = root
        self.on_open = on_open
        self.on_deleted = on_deleted
        self.rows = {}

        top = ttk.Frame(self)
        top.pack(fill="x", padx=14, pady=(12, 6))
        ttk.Label(top, text="我做过 / 做到一半的项目", style="H1.TLabel").pack(side="left")
        ttk.Button(top, text="刷新", command=self.reload).pack(side="right")
        ttk.Label(top, text=self.root_dir, style="Hint.TLabel").pack(side="right", padx=10)

        wrap = ttk.Frame(self)
        wrap.pack(fill="both", expand=True, padx=14)
        cols = ("name", "ctype", "folder", "mtime")
        heads = ("施工项目", "合同类型", "文件夹", "最后修改")
        widths = (340, 110, 300, 130)
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings")
        for c, h, w in zip(cols, heads, widths):
            self.tree.heading(c, text=h)
            self.tree.column(c, width=w, anchor="w" if c in ("name", "folder") else "center")
        vs = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vs.pack(side="left", fill="y")
        self.tree.bind("<Double-1>", lambda e: self._open())
        self.tree.bind("<Return>", lambda e: self._open())

        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=14, pady=12)
        ttk.Button(bar, text="打开选中项目", style="Accent.TButton",
                   command=self._open).pack(side="left")
        ttk.Button(bar, text="在资源管理器里打开",
                   command=self._reveal).pack(side="left", padx=8)
        ttk.Button(bar, text="🗑 删除选中项目",
                   command=self._delete).pack(side="left", padx=8)
        ttk.Button(bar, text="关闭", command=self.destroy).pack(side="right")
        self.lbl = ttk.Label(bar, text="", style="Hint.TLabel")
        self.lbl.pack(side="right", padx=12)

        self.transient(master)
        self.grab_set()
        self.reload()

    def reload(self):
        self.tree.delete(*self.tree.get_children())
        self.rows.clear()
        for p in list_projects(self.root_dir):
            iid = self.tree.insert("", "end", values=(
                p["name"], p["ctype"] or "—", p["folder"], p["mtime_str"]))
            self.rows[iid] = p
        n = len(self.rows)
        self.lbl.configure(text=f"共 {n} 个项目" if n else "这个目录下还没有项目")
        if n:
            first = self.tree.get_children()[0]
            self.tree.selection_set(first)
            self.tree.focus(first)

    def _sel(self):
        s = self.tree.selection()
        return self.rows.get(s[0]) if s else None

    def _open(self):
        p = self._sel()
        if not p:
            messagebox.showinfo("提示", "先在列表里选中一个项目", parent=self)
            return
        if not p["json"]:
            messagebox.showwarning(
                "不是软件建的项目",
                f"「{p['folder']}」里没有 _项目数据.json，\n"
                "可能是以前手工做的文件夹，读不出内容。", parent=self)
            return
        self.destroy()
        self.on_open(p)

    def _reveal(self):
        p = self._sel()
        if not p:
            return
        try:
            os.startfile(p["path"])
        except Exception:
            subprocess.Popen(["explorer", p["path"]])

    def _delete(self):
        p = self._sel()
        if not p:
            messagebox.showinfo("提示", "先在列表里选中一个项目", parent=self)
            return
        folder = p["path"]
        if not os.path.isdir(folder):
            messagebox.showwarning("提示", "这个文件夹已经不在了", parent=self)
            self.reload()
            return
        try:
            n, size = recycle.folder_stats(folder)
            detail = f"{n} 个文件，约 {size / 1024 / 1024:.1f} MB"
        except Exception:
            detail = ""
        msg = [
            "确定要删除这个项目吗？",
            "",
            "项目：" + (p["name"] or p["folder"]),
            "文件夹：" + folder,
        ]
        if detail:
            msg.append("内容：" + detail)
        msg += ["", "默认删到「回收站」，需要的话还能还原。"]
        if not messagebox.askyesno("删除项目", "\n".join(msg), parent=self, icon="warning"):
            return
        ok, info = recycle.send_to_recycle_bin(folder)
        if not ok:
            if not messagebox.askyesno(
                    "没能删到回收站",
                    f"{info}\n\n要永久删除吗？\n"
                    "永久删除后无法恢复！", parent=self, icon="warning"):
                return
            try:
                shutil.rmtree(folder)
                ok, info = True, "已永久删除"
            except Exception as e:
                messagebox.showerror("删除失败", str(e), parent=self)
                return
        if self.on_deleted:
            try:
                self.on_deleted(p)
            except Exception:
                pass
        self.reload()
        messagebox.showinfo("已删除", f"「{p['folder']}」{info}。", parent=self)


class App(_DND_BASE):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.minsize(1060, 660)
        self._place_window(1200, 780)
        self.data = ProjectData()
        self.items = []
        self.current_step = "items"
        self.vars = {}
        self.step_frames = {}
        self.nav_buttons = {}
        self.done_steps = set()
        self.project_file = None
        self.list_path = None
        self.source_files = []
        self._folder_auto = True
        self._short_auto = True
        self._content_auto = False

        self.manual = set()          # 用户手改过的字段，自动填充不覆盖
        self._load_settings()
        self._init_style()
        self._build_top()
        self._build_bottom()
        self._build_body()
        self._sync_ui_from_data()
        self._refresh_items()
        self._refresh_nav()
        self._show_step("items")
        self._on_contract_type()
        self._init_manual_traces()
        self._register_dnd()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---------------- 外观 ----------------
    def _place_window(self, w, h):
        try:
            sw = self.winfo_screenwidth()
            sh = self.winfo_screenheight()
            w = min(w, sw - 60)
            h = min(h, sh - 120)
            x = max(0, (sw - w) // 2)
            y = max(0, (sh - h) // 2 - 40)
            self.geometry(f"{int(w)}x{int(h)}+{int(x)}+{int(y)}")
        except Exception:
            self.geometry(f"{w}x{h}")

    def _init_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except Exception:
            pass
        base = ("Microsoft YaHei UI", 10)
        style.configure(".", font=base)
        style.configure("TLabel", font=base)
        style.configure("TButton", font=base)
        style.configure("TEntry", font=base)
        style.configure("TLabelframe.Label", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("H1.TLabel", font=("Microsoft YaHei UI", 13, "bold"))
        style.configure("Hint.TLabel", foreground="#666666")
        style.configure("Nav.TButton", anchor="w", padding=(10, 8))
        style.configure("Accent.TButton", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("Treeview", font=("Microsoft YaHei UI", 10), rowheight=26)
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 10, "bold"))

    # ---------------- 配置 ----------------
    MANUAL_KEYS = ("project_name", "short_name", "location_input", "content",
                   "contractor", "amount", "tax_rate", "duration", "payment",
                   "warranty", "sign_date", "start_date", "end_date")

    def _ask_weekend(self, key):
        if getattr(self, "_weekend_busy", False):
            return
        d = parse_date(self.v[key].get())
        if not d or d.weekday() < 5:
            return
        self._weekend_busy = True
        try:
            from core.models import to_workday
            wd = to_workday(d)
            if messagebox.askyesno(
                    "这天是周末",
                    f"{key}填的是 {d.isoformat()}（{'六日'[d.weekday() - 5]}），"
                    f"要不要顺延到 {wd.isoformat()}？\n\n点“否”就保持原样。"):
                self.v[key].set(wd.isoformat())
        finally:
            self.after(200, lambda: setattr(self, "_weekend_busy", False))

    def _init_manual_traces(self):
        def mark(key):
            def cb(*_a):
                if getattr(self, "_loading", False) or getattr(self, "_date_syncing", False):
                    return
                self.manual.add(key)
            return cb
        for k in self.MANUAL_KEYS:
            if k in self.v:
                self.v[k].trace_add("write", mark(k))
        for k in ("sign_date", "duration", "warranty"):
            if k in self.v:
                self.v[k].trace_add(
                    "write",
                    lambda *a: self.after(300, self._sync_chain_dates))
        for k in ("sign_date", "start_date"):
            if k in self.v:
                self.v[k].trace_add(
                    "write",
                    lambda *a, k=k: self.after(400, lambda: self._ask_weekend(k)))

    def _load_settings(self):
        self.settings = {"root": DEFAULT_ROOT, "parent": PARENTS[0], "tax": "9",
                         "contractor": CONTRACTORS[0], "pm_presets": [dict(x) for x in PM_DEFAULT], "pm_name": "",
                         "pm_phone": "", "pm_id": "", "payment": "",
                         "duration": "", "bid_method": "谈判"}
        path = settings_path()
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    self.settings.update(json.load(f) or {})
            except Exception:
                pass

    def _save_settings(self):
        try:
            for key in ("root", "parent_name", "tax_rate", "contractor", "pm_name",
                        "pm_phone", "pm_id", "payment", "duration", "bid_method"):
                if key in self.v:
                    self.settings[key] = self.v[key].get().strip()
            self.settings["parent"] = self.settings.get("parent_name", PARENTS[0])
            self.settings["tax"] = self.settings.get("tax_rate", "9")
            self.settings["pm_presets"] = self._pm_presets()
            with open(settings_path(), "w", encoding="utf-8") as f:
                json.dump(self.settings, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    # ---------------- 顶部：基本信息 ----------------
    def _build_top(self):
        self.v = {}
        box = ttk.LabelFrame(self, text=" 基本信息（每份文件都会用到） ")
        box.pack(fill="x", padx=12, pady=(10, 6))

        def entry(row, col, key, width=34):
            var = tk.StringVar()
            self.v[key] = var
            e = ttk.Entry(box, textvariable=var, width=width)
            e.grid(row=row, column=col, sticky="we", padx=(4, 14), pady=5)
            return e

        # 第 0 行：工程名称 + 施工项目全称 + 项目简称
        ttk.Label(box, text="工程名称（大项目）").grid(row=0, column=0, sticky="e", pady=5)
        self.cmb_parent = ttk.Combobox(box, textvariable=self.v.setdefault(
            "parent_name", tk.StringVar()), values=PARENTS, width=28)
        self.cmb_parent.grid(row=0, column=1, sticky="we", padx=(4, 12), pady=5)

        ttk.Label(box, text="施工项目全称").grid(row=0, column=2, sticky="e", pady=5)
        e_proj = entry(0, 3, "project_name", 40)
        e_proj.grid_configure(columnspan=4)
        e_proj.bind("<KeyRelease>", lambda e: self._on_project_name_change())
        e_proj.bind("<FocusOut>", lambda e: self._on_project_name_change())

        ttk.Label(box, text="项目简称").grid(row=0, column=7, sticky="e", pady=5)
        e_short = entry(0, 8, "short_name", 18)
        e_short.bind("<KeyRelease>", lambda e: setattr(self, "_short_auto", False))
        e_short.bind("<FocusOut>", lambda e: self._auto_folder())

        # 第 1 行：项目地点 + 输出根目录 + 文件夹名
        ttk.Label(box, text="项目地点").grid(row=1, column=0, sticky="e", pady=5)
        loc = entry(1, 1, "location_input", 26)
        loc.grid_configure(columnspan=2)
        loc.bind("<FocusOut>", lambda e: self._maybe_prefix_location())

        ttk.Label(box, text="输出根目录").grid(row=1, column=3, sticky="e", pady=5)
        ttk.Entry(box, textvariable=self.v.setdefault("root", tk.StringVar()),
                  width=34).grid(row=1, column=4, sticky="we", padx=(4, 4), pady=5)
        ttk.Button(box, text="浏览…", width=6, command=self._pick_root).grid(
            row=1, column=5, sticky="w", padx=(0, 10))

        ttk.Label(box, text="文件夹名").grid(row=1, column=6, sticky="e", pady=5)
        e_folder = ttk.Entry(box, textvariable=self.v.setdefault("folder_name", tk.StringVar()),
                             width=22)
        e_folder.grid(row=1, column=7, columnspan=2, sticky="we", padx=(4, 10), pady=5)
        e_folder.bind("<KeyRelease>", lambda e: setattr(self, "_folder_auto", False))

        # 第 2 行：工程内容
        ttk.Label(box, text="工程内容").grid(row=2, column=0, sticky="e", pady=5)
        e_content = ttk.Entry(box, textvariable=self.v.setdefault("content", tk.StringVar()),
                              width=60)
        e_content.grid(row=2, column=1, columnspan=7, sticky="we", padx=(4, 4), pady=5)
        e_content.bind("<KeyRelease>", lambda e: setattr(self, "_content_auto", False))
        ttk.Button(box, text="按清单自动生成", width=14,
                   command=self._auto_content).grid(row=2, column=8, sticky="we", padx=(0, 10), pady=5)
        ttk.Button(box, text="✦ AI 核对", width=10,
                   command=self._ai_review).grid(row=1, column=8, sticky="we", padx=(0, 10), pady=5)

        # 第 3 行：合同类型（提前选，决定用哪个合同模板）
        ttk.Label(box, text="合同类型").grid(row=3, column=0, sticky="e", pady=5)
        self._types = library.load_contract_types()
        self._ctype_map = {t["name"]: t["key"] for t in self._types}
        self.v.setdefault("contract_type", tk.StringVar(value=CONTRACT_TYPES[0]))
        self.cmb_ctype = ttk.Combobox(box, values=list(self._ctype_map.keys()),
                                      width=40, state="readonly")
        self.cmb_ctype.grid(row=3, column=1, columnspan=3, sticky="w", padx=(4, 10), pady=5)
        self.cmb_ctype.bind("<<ComboboxSelected>>", lambda e: self._on_ctype_pick())
        ttk.Button(box, text="⚙ 合同模板…", width=13,
                   command=self._open_template_import).grid(
            row=3, column=4, columnspan=2, sticky="w", padx=(0, 8))
        ttk.Label(box, text="（第⑥步按这个类型调用对应模板；公司换范本从这里换）",
                  style="Hint.TLabel").grid(row=3, column=6, columnspan=3, sticky="w")

        self.lbl_hint = ttk.Label(
            box, text="提示：项目地点只填“北运河（前进道-老米店闸）”就行，会自动补上“天津市武清区”；"
                      "工程内容留空时自动取清单里金额最大的 4 项（不足就全取）。",
            style="Hint.TLabel")
        self.lbl_hint.grid(row=4, column=0, columnspan=9, sticky="w", padx=6, pady=(0, 6))
        for c in (1, 3, 4, 7):
            box.columnconfigure(c, weight=1)

    def _maybe_prefix_location(self):
        raw = self.v["location_input"].get().strip()
        if not raw or "天津市" in raw:
            return
        p = self._ui_to_data()
        self.v["location_input"].set(p.short_location)

    def _on_project_name_change(self):
        """改名时，简称默认跟着走（用户手动改过简称就不再跟）。"""
        if getattr(self, "_short_auto", True):
            name = self.v["project_name"].get().strip()
            if name:
                self.v["short_name"].set(name)
        self._auto_folder()

    def _auto_content(self):
        p = self._ui_to_data()
        p.content = ""
        self.v["content"].set(p.auto_content)
        self._content_auto = True
        self.data.content_source = "auto"
        self._set_status("已取清单里金额最大的 4 项生成工程内容（可手工修改）")

    def _pick_root(self):
        d = filedialog.askdirectory(initialdir=self.v["root"].get() or DEFAULT_ROOT,
                                    title="选择输出根目录")
        if d:
            self.v["root"].set(os.path.normpath(d))

    def _auto_folder(self):
        """文件夹名 = 核算日期 + 项目简称（去掉开头的年份，避免重复）。"""
        if not self._folder_auto and self.v["folder_name"].get().strip():
            return
        name = self.v["short_name"].get().strip() or self.v["project_name"].get().strip()
        name = strip_leading_year(name)
        if not name:
            return
        prefix = self.v["audit_date"].get().strip() or dot_date(date.today())
        self.v["folder_name"].set(f"{prefix}{name}")

    # ---------------- 主体 ----------------
    def _build_body(self):
        body = ttk.Frame(self)
        body.pack(fill="both", expand=True, padx=12, pady=4)

        nav = ttk.Frame(body, width=210)
        nav.pack(side="left", fill="y")
        nav.pack_propagate(False)
        ttk.Label(nav, text="操作步骤", style="H1.TLabel").pack(anchor="w", padx=6, pady=(2, 8))
        for key, title, desc in STEPS:
            b = tk.Button(nav, text=title, anchor="w", relief="flat", bd=0,
                          highlightthickness=0, bg="#f2f2f2", fg="#333333",
                          activebackground="#e2e2e2", activeforeground="#1a1a1a",
                          font=("Microsoft YaHei UI", 10), cursor="hand2",
                          padx=10, pady=7,
                          command=lambda k=key: self._show_step(k))
            b.pack(fill="x", pady=2)
            self.nav_buttons[key] = b
        ttk.Label(nav, text="提示：每一步都可以单独生成，\n不必等前一步做完。",
                  style="Hint.TLabel", justify="left").pack(anchor="w", padx=6, pady=(14, 0))

        self.content = ttk.Frame(body)
        self.content.pack(side="left", fill="both", expand=True, padx=(14, 0))

        self._build_step_items()
        self._build_step_audit()
        self._build_step_price()
        self._build_step_bid()
        self._build_step_award()
        self._build_step_contract()
        self._build_step_rest()

    def _step_frame(self, key):
        if key not in self.step_frames:
            f = ttk.Frame(self.content)
            f.place(relx=0, rely=0, relwidth=1, relheight=1)
            self.step_frames[key] = f
        return self.step_frames[key]

    def _sync_chain_dates(self):
        """把日期链算出的开工/竣工写回界面（手改过的不覆盖）。"""
        if getattr(self, "_date_syncing", False):
            return
        try:
            p = self._ui_to_data()
        except Exception:
            return
        self._date_syncing = True
        try:
            if "start_date" not in self.manual and p.chain_start:
                self.v["start_date"].set(p.chain_start.isoformat())
            if "end_date" not in self.manual and p.chain_end:
                self.v["end_date"].set(p.chain_end.isoformat())
        finally:
            self._date_syncing = False

    def _show_step(self, key):
        self.current_step = key
        for k, f in self.step_frames.items():
            if k != key:
                f.place_forget()
        self._step_frame(key).place(relx=0, rely=0, relwidth=1, relheight=1)
        for k, b in self.nav_buttons.items():
            if k == key:
                b.configure(bg="#cfe6ff", fg="#1a1a1a",
                            activebackground="#cfe6ff", activeforeground="#1a1a1a")
            else:
                b.configure(bg="#f2f2f2", fg="#333333",
                            activebackground="#e2e2e2", activeforeground="#1a1a1a")
        if key == "price":
            self._refresh_items()
            self._refresh_price_tree()
        if key == "contract":
            self._on_contract_type()
            self._sync_chain_dates()
        self._refresh_nav()

    # ---------------- ① 我的清单 ----------------
    def _build_step_items(self):
        f = self._step_frame("items")
        head = ttk.Frame(f)
        head.pack(fill="x")
        ttk.Label(head, text="① 我的清单", style="H1.TLabel").pack(side="left")
        ttk.Label(head, text="   选你自己做的那份工程量/综合单价清单 —— 软件只读它，不会另外生成清单文件",
                  style="Hint.TLabel").pack(side="left")
        ttk.Label(head, text="   ｜ 也可以把文件直接从桌面、微信拖进窗口",
                  style="Hint.TLabel").pack(side="left")

        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=8)
        ttk.Button(bar, text="📂 选择我的清单文件…", command=self._pick_list_file).pack(side="left", padx=2)
        ttk.Button(bar, text="从剪贴板粘贴", command=self._paste_items).pack(side="left", padx=2)
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(bar, text="添加行", command=self._add_item).pack(side="left", padx=2)
        ttk.Button(bar, text="编辑行", command=self._edit_item).pack(side="left", padx=2)
        ttk.Button(bar, text="删除行", command=self._del_item).pack(side="left", padx=2)
        ttk.Button(bar, text="上移", command=lambda: self._move_item(-1)).pack(side="left", padx=2)
        ttk.Button(bar, text="下移", command=lambda: self._move_item(1)).pack(side="left", padx=2)
        ttk.Button(bar, text="清空", command=self._clear_items).pack(side="left", padx=2)

        self.lbl_src = ttk.Label(f, text="当前清单：未选择", style="Hint.TLabel")
        self.lbl_src.pack(anchor="w", pady=(0, 4), side="top")

        # 底部固定条先占位，避免被列表挤掉
        act = ttk.Frame(f)
        act.pack(fill="x", pady=(6, 2), side="bottom")
        ttk.Button(act, text="① 建立项目文件夹（把清单放进去）", style="Accent.TButton",
                   command=self._create_project_folder).pack(side="left")
        ttk.Label(act, text="   只建文件夹、把清单拷进去，不生成正文；正文从第②步开始生成。",
                  style="Hint.TLabel").pack(side="left")

        self.lbl_total = ttk.Label(f, text="共 0 项，合计 0 元", style="H1.TLabel")
        self.lbl_total.pack(anchor="w", pady=(6, 2), side="bottom")

        wrap = ttk.Frame(f)
        wrap.pack(fill="both", expand=True)
        cols = ("no", "name", "model", "unit", "qty", "note", "price", "amount")
        headers = ("序号", "名称", "型号/规格", "单位", "数量", "备注", "单价", "金额")
        widths = (50, 200, 180, 60, 70, 200, 80, 90)
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", height=12)
        for c, h, w in zip(cols, headers, widths):
            self.tree.heading(c, text=h)
            self.tree.column(c, width=w, anchor="center" if c != "name" and c != "note" else "w")
        vs = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vs.pack(side="left", fill="y")
        self.tree.bind("<Double-1>", lambda e: self._edit_item())


    def _refresh_items(self):
        if not hasattr(self, "tree"):
            return
        self.tree.delete(*self.tree.get_children())
        total = 0.0
        for i, it in enumerate(self.items):
            amt = it.amount
            total += amt
            self.tree.insert("", "end", iid=str(i), values=(
                i + 1, it.name, it.model, it.unit,
                str(it.qty_display), it.note,
                self._fmtnum(it.price) if it.price else "",
                self._fmtnum(amt) if it.price else "",
            ))
        self.lbl_total.configure(text=f"共 {len(self.items)} 项，合计 {self._fmtnum(round(total, 2))} 元")
        if hasattr(self, "lbl_price_total"):
            self.lbl_price_total.configure(text=f"共 {len(self.items)} 项，合计 {self._fmtnum(round(total, 2))} 元")

    @staticmethod
    def _fmtnum(v):
        try:
            f = float(v)
        except (TypeError, ValueError):
            return str(v)
        return str(int(f)) if f == int(f) else f"{f:g}"

    def _sel_index(self):
        s = self.tree.selection()
        return int(s[0]) if s else None

    def _add_item(self):
        dlg = ItemDialog(self, Item(), "添加一行")
        self.wait_window(dlg)
        if dlg.result:
            self.items.append(dlg.result)
            self._refresh_items()

    def _edit_item(self):
        idx = self._sel_index()
        if idx is None:
            messagebox.showinfo("提示", "请先在表格里选中一行")
            return
        dlg = ItemDialog(self, self.items[idx], "编辑第 %d 行" % (idx + 1))
        self.wait_window(dlg)
        if dlg.result:
            self.items[idx] = dlg.result
            self._refresh_items()

    def _del_item(self):
        idx = self._sel_index()
        if idx is None:
            return
        del self.items[idx]
        self._refresh_items()

    def _move_item(self, delta):
        idx = self._sel_index()
        if idx is None:
            return
        j = idx + delta
        if 0 <= j < len(self.items):
            self.items[idx], self.items[j] = self.items[j], self.items[idx]
            self._refresh_items()
            if self.tree.exists(str(j)):
                self.tree.selection_set(str(j))

    def _clear_items(self):
        if self.items and messagebox.askyesno("确认", "确定清空全部工程量？"):
            self.items = []
            self._refresh_items()

    def _pick_list_file(self):
        root = self.v["root"].get().strip() or DEFAULT_ROOT
        path = filedialog.askopenfilename(
            title="选择你的工程量 / 综合单价清单",
            initialdir=root if os.path.isdir(root) else None,
            filetypes=[("Excel 文件", "*.xlsx *.xls"), ("所有文件", "*.*")])
        if path:
            self._load_list_file(path)

    def _load_list_file(self, path):
        if reader.kind_of(path) == "image":
            messagebox.showwarning(
                "这是图片，不是 Excel 清单",
                "清单请用 Excel（.xlsx）。\n\n"
                "如果这是中标通知书或单价表照片，请到第③步或第⑤步再放进来。")
            return
        try:
            items, info, title = import_list_file(path)
        except Exception as e:
            messagebox.showerror("读取失败", f"{e}")
            return
        if not items:
            messagebox.showwarning(
                "没识别到清单内容",
                "没找到「序号 / 名称 / 单位 / 数量」这样的表头行。\n\n"
                "可以在 Excel 里选中整个区域复制，再用“从剪贴板粘贴”。")
            return
        if self.items and not messagebox.askyesno(
                "确认", f"识别到 {len(items)} 行：\n{info}\n\n是否替换当前清单？"):
            return
        self.items = items
        self.list_path = path
        if path not in self.source_files:
            self.source_files.append(path)
        self.lbl_src.configure(text=f"当前清单：{os.path.basename(path)}（{len(items)} 行）")
        self._refresh_items()
        self._refresh_price_tree()
        self._autofill_from_list(path, title)
        self._set_status(f"已读取清单 {len(items)} 行 —— {info}")

    def _autofill_from_list(self, path, title):
        """按清单文件把能推的都推出来。"""
        today = date.today()
        name = (title or "").strip() or os.path.splitext(os.path.basename(path))[0]
        if not self.v["project_name"].get().strip():
            self.v["project_name"].set(name)
        self._on_project_name_change()

        # 项目地点：优先从标题猜；标题里没有就不填，等手填
        # （路段列是每行不同的作业点，不能拿第一行当整个工程地点）
        if not self.v["location_input"].get().strip():
            loc = guess_location(self.v["project_name"].get())
            if loc:
                self.v["location_input"].set(loc)

        d = guess_date_from_name(os.path.basename(path))
        if d:
            self.v["audit_date"].set(dot_date(d))
        elif not self.v["audit_date"].get().strip():
            self.v["audit_date"].set(dot_date(today))

        self._fill_defaults()
        # 工程内容：核算表说了算；没有核算表时才按清单重算
        if getattr(self.data, "content_source", "auto") != "cost_sheet":
            p = self._ui_to_data()
            p.content = ""
            self.v["content"].set(p.auto_content)
            self._content_auto = True
            self.data.content_source = "auto"
        self._auto_folder()

    def _fill_defaults(self):
        """把还没填的日期、金额、工程内容按默认值补齐。"""
        today = date.today()
        total = sum(it.amount for it in self.items)
        if total > 0 and not self.v["amount"].get().strip():
            self.v["amount"].set(self._fmtnum(round(total, 2)))
        if not self.v["sign_date"].get().strip():
            self.v["sign_date"].set(today.isoformat())
        if not self.v["start_date"].get().strip():
            self.v["start_date"].set(self.v["sign_date"].get())
        if not self.v["end_date"].get().strip():
            sd = parse_date(self.v["start_date"].get())
            days = duration_days(self.v["duration"].get())
            if sd and days:
                self.v["end_date"].set((sd + timedelta(days=max(0, days - 1))).isoformat())
        if not self.v["cost_date"].get().strip():
            self.v["cost_date"].set(today.isoformat())
        if not self.v["seal_date"].get().strip():
            self.v["seal_date"].set(today.isoformat())
        if not self.v["content"].get().strip():
            p = self._ui_to_data()
            p.content = ""
            self.v["content"].set(p.auto_content)
            self._content_auto = True
        if not self.v["location_input"].get().strip():
            loc = guess_location(self.v["project_name"].get())
            if loc:
                self.v["location_input"].set(loc)
        self._update_upper()

    def _create_project_folder(self):
        """第①步：建项目文件夹，把清单原样拷进去，并保存项目数据。"""
        if not self._check_base():
            return
        self._fill_defaults()
        p = self._ui_to_data()
        root, out = self._out_dir()
        try:
            os.makedirs(out, exist_ok=True)
            copied = []
            for src in self.source_files:
                if not os.path.exists(src):
                    continue
                name = os.path.basename(src)
                dst = os.path.join(out, name)
                if os.path.abspath(src) == os.path.abspath(dst):
                    copied.append(name + "（已在本目录）")
                    continue
                if os.path.exists(dst):
                    base, ext = os.path.splitext(name)
                    dst = os.path.join(out, f"{base}_{datetime.now():%H%M%S}{ext}")
                shutil.copyfile(src, dst)
                copied.append(os.path.basename(dst))
            self._save_project(silent=True)
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("建立文件夹失败", str(e))
            return
        self._created_dir = out
        self.done_steps.add("items")
        self._refresh_nav()
        lines = [f"文件夹：{out}", ""]
        if copied:
            lines.append("已把清单放进去：")
            lines += ["   · " + c for c in copied]
        else:
            lines.append("（这次没有选清单文件，只建了文件夹）")
        lines += ["", "接下来：② 核算申请 → … → ⑦ 其余文件，按需要生成正文。"]
        messagebox.showinfo("① 完成", "\n".join(lines))
        self._open_folder(quiet=True)

    def _quick_generate(self):
        """（保留）一次把所有正文都生成出来。"""
        if not self.items:
            messagebox.showwarning("还没有清单",
                                   "先点“选择我的清单文件…”，把你自己做的那份清单读进来。")
            return
        if not self._check_base():
            return
        self._fill_defaults()
        p = self._ui_to_data()
        root, out = self._out_dir()
        todo = []
        if not p.contractor:
            todo.append("中标单位（承包方）")
        if not p.pm_name:
            todo.append("项目经理")
        lines = [
            "施工项目：" + (p.project_name or "（没填）"),
            "项目简称：" + (p.short_name or "（没填）"),
            "合同类型：" + p.contract_type,
            "合同金额：" + (f"{self._fmtnum(p.amount)} 元（{rmb_upper(p.amount)}）"
                            if p.amount else "（清单里没有单价，先空着）"),
            "承包方：" + (p.contractor or "（没填）"),
            "签订日期：" + (cn_date(p.sign_date) or "（没填）"),
            "开竣工：" + f"{cn_date(p.start_date)} ~ {cn_date(p.end_date)}",
            "项目地点：" + (p.full_location or "（没填）"),
            "清单：" + f"{len(p.items)} 项",
            "",
            "生成到：" + out,
        ]
        if todo:
            lines += ["", "⚠ 这几项还没填：" + "、".join(todo)]
        if not messagebox.askyesno("确认生成全部文件", "\n".join(lines) + "\n\n现在生成？"):
            return
        try:
            extra_file = self.v["contract_file"].get().strip() if "contract_file" in self.v else ""
            made = generator.generate_all(p, out, extra_file)
            self._after_gen(p, out, made)
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("生成失败", str(e))

    def _paste_items(self):
        try:
            text = self.clipboard_get()
        except tk.TclError:
            messagebox.showinfo("提示", "剪贴板是空的。先在 Excel 里选中区域复制（Ctrl+C）")
            return
        items, desc = parse_tsv(text)
        if not items:
            messagebox.showwarning("没识别到", "没找到「名称/单位/数量」这样的表头行。\n"
                                              "建议在 Excel 里连表头一起复制。")
            return
        if self.items and not messagebox.askyesno(
                "确认", f"识别到 {len(items)} 行，是否替换当前清单？"):
            return
        self.items = items
        self.lbl_src.configure(text=f"当前清单：粘贴自剪贴板（{len(items)} 行）")
        self._refresh_items()
        self._set_status(f"已粘贴 {len(items)} 行")

    # ---------------- ② 核算申请 ----------------
    def _build_step_audit(self):
        f = self._step_frame("audit")
        ttk.Label(f, text="② 核算申请", style="H1.TLabel").pack(anchor="w")
        self.lbl_audit_hint = ttk.Label(
            f, text="   要报核算申请，填好下面两项生成；核算部直接出核算表的，把上面的勾打上跳过。",
            style="Hint.TLabel")
        self.lbl_audit_hint.pack(anchor="w")

        self.v.setdefault("skip_audit", tk.BooleanVar(value=False))
        chk = ttk.Checkbutton(
            f, text="本工程不用报核算申请（核算部直接出《工程施工费用核算表》）",
            variable=self.v["skip_audit"], command=self._on_need_audit)
        chk.pack(anchor="w", pady=(10, 2))

        box = ttk.LabelFrame(f, text=" 核算申请单 ")
        box.pack(fill="x", pady=12)
        inner = ttk.Frame(box)
        inner.pack(fill="x", padx=12, pady=10)

        def row(r, label, key, width=40, hint=""):
            ttk.Label(inner, text=label).grid(row=r, column=0, sticky="e", padx=(0, 8), pady=6)
            e = ttk.Entry(inner, textvariable=self.v.setdefault(key, tk.StringVar()), width=width)
            e.grid(row=r, column=1, sticky="w", pady=6)
            if hint:
                ttk.Label(inner, text=hint, style="Hint.TLabel").grid(row=r, column=2, sticky="w", padx=8)
            return e

        row(0, "工期说明", "duration", 46, "例：签订合同后5天内完工。")
        row(1, "核算申请日期", "audit_date", 22, "例：2026.10.27（也用作文件夹名前缀）")
        self.v["audit_date"].trace_add("write", lambda *a: self._auto_folder())

        act = ttk.Frame(f)
        act.pack(fill="x")
        self.btn_audit = ttk.Button(act, text="② 生成核算申请单",
                                    command=lambda: self._gen("audit"))
        self.btn_audit.pack(side="left")
        ttk.Label(act, text="  生成：2、核算申请单{简称}.docx", style="Hint.TLabel").pack(side="left")

    def _on_need_audit(self):
        need = not bool(self.v["skip_audit"].get())
        try:
            self.btn_audit.configure(state="normal" if need else "disabled")
        except Exception:
            pass
        if hasattr(self, "lbl_audit_hint"):
            self.lbl_audit_hint.configure(
                text="   要报核算申请，填好下面两项生成；核算部直接出核算表的，把上面的勾打上跳过。"
                if need else
                "   已设为跳过：不生成核算申请单，第③步直接放核算部的《工程施工费用核算表》。")
        if hasattr(self, "lbl_price_hint"):
            self.lbl_price_hint.configure(
                text="   核算部给出总价和综合单价后，把单价填进下表。"
                if need else
                "   把核算部的《工程施工费用核算表》放进来，自动识别单价；也可以手填。")
        if hasattr(self, "lbl_price_src") and not need:
            self.lbl_price_src.configure(text="本工程跳过核算申请，这里放核算表就行")
        self._refresh_nav()

    # ---------------- ③ 核算结果 ----------------
    def _build_step_price(self):
        f = self._step_frame("price")
        ttk.Label(f, text="③ 工程施工费用核算表", style="H1.TLabel").pack(anchor="w")
        self.lbl_price_hint = ttk.Label(
            f, text="   把核算部的综合单价表 / 工程施工费用核算表（PDF、Excel、图片都可）放进来，自动识别单价，原件同时存进项目文件夹。", style="Hint.TLabel")
        self.lbl_price_hint.pack(anchor="w")

        row1 = ttk.Frame(f)
        row1.pack(fill="x", pady=(8, 2))
        ttk.Button(row1, text="① 放入工程施工费用核算表（PDF / 照片）…",
                   command=self._import_cost_sheet).pack(side="left", padx=2)
        self.lbl_cost_src = ttk.Label(row1, text="还没有放入核算表", style="Hint.TLabel")
        self.lbl_cost_src.pack(side="left", padx=8)

        row2 = ttk.Frame(f)
        row2.pack(fill="x", pady=(0, 2))
        ttk.Button(row2, text="② 放入综合单价表（Excel，已填好价格）…",
                   command=self._import_price_doc).pack(side="left", padx=2)
        self.lbl_price_src = ttk.Label(row2, text="还没有放入综合单价表", style="Hint.TLabel")
        self.lbl_price_src.pack(side="left", padx=8)

        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=6)
        ttk.Button(bar, text="编辑选中行单价", command=self._edit_price_row).pack(side="left", padx=2)
        ttk.Label(bar, text="   核算总价").pack(side="left", padx=(16, 4))
        self.v.setdefault("target_total", tk.StringVar())
        ttk.Entry(bar, textvariable=self.v["target_total"], width=14).pack(side="left")
        ttk.Button(bar, text="按总额折算", command=self._spread_prices).pack(side="left", padx=6)
        ttk.Label(bar, text="   （放完综合单价表会自动填好；也可以自己输）", style="Hint.TLabel").pack(side="left")

        ttk.Label(f, text="单价填好后不用在这里存文件，第⑥⑦步会按这里的数据生成合同和后附清单。",
                  style="Hint.TLabel").pack(anchor="w", side="bottom", pady=(0, 2))

        self.lbl_price_total = ttk.Label(f, text="合计 0 元", style="H1.TLabel")
        self.lbl_price_total.pack(anchor="w", pady=(6, 2), side="bottom")

        wrap = ttk.Frame(f)
        wrap.pack(fill="both", expand=True)
        cols = ("no", "name", "model", "unit", "qty", "note", "price", "amount")
        headers = ("序号", "名称", "型号/规格", "单位", "数量", "备注", "单价", "金额")
        widths = (50, 200, 180, 60, 70, 200, 80, 90)
        self.tree_price = ttk.Treeview(wrap, columns=cols, show="headings", height=12)
        for c, h, w in zip(cols, headers, widths):
            self.tree_price.heading(c, text=h)
            self.tree_price.column(c, width=w, anchor="center" if c not in ("name", "note") else "w")
        vs = ttk.Scrollbar(wrap, orient="vertical", command=self.tree_price.yview)
        self.tree_price.configure(yscrollcommand=vs.set)
        self.tree_price.pack(side="left", fill="both", expand=True)
        vs.pack(side="left", fill="y")
        self.tree_price.bind("<Double-1>", lambda e: self._edit_price_row())

    def _edit_price_row(self):
        s = self.tree_price.selection()
        if not s:
            messagebox.showinfo("提示", "请先选中一行")
            return
        idx = int(s[0])
        dlg = ItemDialog(self, self.items[idx], "编辑单价 - " + self.items[idx].name)
        self.wait_window(dlg)
        if dlg.result:
            self.items[idx] = dlg.result
            self._refresh_price_tree()

    def _refresh_price_tree(self):
        self.tree_price.delete(*self.tree_price.get_children())
        total = 0.0
        for i, it in enumerate(self.items):
            total += it.amount
            self.tree_price.insert("", "end", iid=str(i), values=(
                i + 1, it.name, it.model, it.unit, str(it.qty_display), it.note,
                self._fmtnum(it.price) if it.price else "",
                self._fmtnum(it.amount) if it.price else ""))
        self.lbl_price_total.configure(text=f"共 {len(self.items)} 项，合计 {self._fmtnum(round(total, 2))} 元")

    def _spread_prices(self):
        try:
            target = float(self.v["target_total"].get().strip())
        except ValueError:
            messagebox.showerror("提示", "请先填写核算总价")
            return
        cur = sum(it.amount for it in self.items)
        if cur <= 0:
            messagebox.showerror("提示", "当前单价全为 0，无法按比例折算。\n"
                                        "请先给每项填一个相对价格（比例对就行）。")
            return
        factor = target / cur
        acc = 0.0
        for it in self.items[:-1]:
            it.price = round(it.price * factor, 2)
            acc += it.amount
        if self.items:
            last = self.items[-1]
            rest = round(target - acc, 2)
            if last.qty:
                last.price = round(rest / last.qty, 2)
        self._refresh_price_tree()
        self._refresh_items()
        self._set_status(f"已按总额 {self._fmtnum(target)} 元折算单价")

    def _match_prices(self, rows):
        norm = lambda s: re.sub(r"\s+", "", str(s or ""))
        pool = [(norm(it.name), it) for it in self.items if norm(it.name)]
        used, pairs, missing = set(), [], []
        for r in rows:
            n = norm(r.get("name"))
            if not n:
                continue
            price = float(r.get("price") or 0)
            hit = None
            for k, it in pool:
                if id(it) not in used and k == n:
                    hit = it
                    break
            if hit is None:
                for k, it in pool:
                    if id(it) not in used and (k in n or n in k):
                        hit = it
                        break
            if hit is None:
                missing.append(r.get("name"))
            else:
                used.add(id(hit))
                pairs.append((hit, price))
        return pairs, missing

    def _import_cost_sheet(self):
        path = filedialog.askopenfilename(
            title="选择工程施工费用核算表（PDF / 照片）",
            filetypes=[("PDF / 图片", "*.pdf *.png *.jpg *.jpeg *.bmp *.tif *.tiff"),
                       ("所有文件", "*.*")])
        if path:
            self._apply_cost_sheet(path)

    def _apply_cost_sheet(self, path):
        """核算表：先取工程名称/施工内容（可能改文件夹名），再存档为「核算表」。"""
        total = None
        text = ""
        try:
            rows, total, how, kind, text = reader.read_price_file(path)
        except Exception:
            pass
        info = {}
        try:
            info = reader.extract_cost_sheet_info(text)
            if total is None and info.get("amount"):
                total = info["amount"]
        except Exception:
            info = {}
        if total:
            bad, exp = reader.amount_mismatch(total, info.get("untaxed"), info.get("tax"))
            if bad and exp:
                if messagebox.askyesno(
                        "金额对不上",
                        "读到的合计：%s 元\n"
                        "不含税 %s × (1+%s%%) = %s 元\n\n"
                        "两份数对不上，多半是 OCR 把数字认错了。\n\n"
                        "用推算的 %s 元吗？（点“否”＝保持 %s）"
                        % (self._fmtnum(total), self._fmtnum(info["untaxed"]),
                           info["tax"], self._fmtnum(exp), self._fmtnum(exp),
                           self._fmtnum(total))):
                    total = exp
        filled = []
        if info.get("parent"):
            self.v["parent_name"].set(info["parent"])
            filled.append("工程名称（大项目）")
        if info.get("project"):
            self.v["project_name"].set(info["project"])
            self._on_project_name_change()
            filled.append("施工项目全称")
        if info.get("content") and "content" not in self.manual:
            self.v["content"].set(info["content"])
            self._content_auto = False        # 以核算表为准，读清单不再覆盖
            self.data.content_source = "cost_sheet"
            filled.append("工程内容")
        if info.get("tax") and "tax_rate" not in self.manual:
            self.v["tax_rate"].set(info["tax"])
            filled.append("税率 " + info["tax"] + "%")
        self._auto_folder()

        # 夹名确定之后再存档，避免存到旧文件夹
        kept = self._archive_file(path, rename="核算表")

        msg = "已存档：" + (kept or os.path.basename(path))
        if total:
            msg += f"　合计 {self._fmtnum(total)} 元"
            if not self.v["target_total"].get().strip():
                self.v["target_total"].set(self._fmtnum(total))
        if filled:
            msg += "　已取：" + "、".join(filled)
        if hasattr(self, "lbl_cost_src"):
            self.lbl_cost_src.configure(text=msg)
        if kept:
            self._record_output("price", [kept])
        self._save_project(silent=True)
        self._set_status(f"核算表已存入项目文件夹：{kept or os.path.basename(path)}")

        lines = ["已存到项目文件夹，文件名：" + (kept or os.path.basename(path)), ""]
        if info.get("parent"):
            lines.append("工程名称（大项目）：" + info["parent"])
        if info.get("project"):
            lines.append("施工项目全称：" + info["project"])
        if info.get("content"):
            lines.append("工程内容：" + info["content"])
        if total:
            lines.append("合计：" + self._fmtnum(total) + " 元")
        if filled:
            lines += ["", "上面这些已经从核算表填进「基本信息」了，核对一下。"]
        else:
            lines += ["", "没从核算表里认出工程名称/施工内容（扫描件太模糊时可能认不准），"
                          "请手工填一下，或直接改。」"]
        if not total and not filled:
            lines += ["", "单价请用「② 放入综合单价表（Excel，已填好价格）」来填。"]
        messagebox.showinfo("核算表已存档", "\n".join(lines))

    def _import_price_doc(self):
        path = filedialog.askopenfilename(
            title="选择综合单价表（Excel，已填好价格）",
            filetypes=[("Excel / PDF / Word", "*.xlsx *.xls *.pdf *.docx *.doc"),
                       ("图片", "*.png *.jpg *.jpeg *.bmp"), ("所有文件", "*.*")])
        if path:
            self._apply_price_doc(path)

    def _apply_price_doc(self, path):
        try:
            rows, total, how, kind, text = reader.read_price_file(path)
        except Exception as e:
            messagebox.showerror("读取失败", str(e))
            return
        # 不管认没认出、对不对得上，先把原件存进项目文件夹
        self._price_file = path
        kept_early = self._archive_file(path, rename="综合单价")

        if not rows:
            if kept_early:
                self.lbl_price_src.configure(text="已存档：" + kept_early + "（没认出单价行）")
            messagebox.showinfo(
                "已存档",
                "文件已存进项目文件夹：" + (kept_early or os.path.basename(path)) +
                "\n\n没能从这个文件里认出单价行（不影响存档和打印）。\n"
                "联合承诺后附清单会直接复制这份原件。")
            self._save_project(silent=True)
            return
        pairs, missing = self._match_prices(rows)
        if not pairs:
            if kept_early:
                self.lbl_price_src.configure(text="已存档：" + kept_early + "（没和清单对上）")
            messagebox.showinfo(
                "已存档",
                "文件已存进项目文件夹：" + (kept_early or os.path.basename(path)) +
                f"\n\n认出 {len(rows)} 行，但没有一行能和当前清单对上名字。\n"
                "不影响存档和打印；联合承诺后附清单会直接复制这份原件。")
            self._save_project(silent=True)
            return
        preview = "\n".join(f"   {it.name}    单价 {self._fmtnum(pr)}" for it, pr in pairs[:8])
        if len(pairs) > 8:
            preview += f"\n   …（共 {len(pairs)} 行）"
        msg = [how, ""]
        if total:
            msg.append("文件里的合计：" + self._fmtnum(total) + " 元")
        msg += ["", "将填入：", preview]
        if missing:
            msg += ["", f"有 {len(missing)} 行没对上清单（会跳过）：" + "、".join(map(str, missing[:5]))]
        msg += ["", "确认填入？"]
        if not messagebox.askyesno("核对单价", "\n".join(msg)):
            return
        for it, price in pairs:
            it.price = price
        if total:
            self.v["target_total"].set(self._fmtnum(total))
        self._refresh_items()
        self._refresh_price_tree()
        self._price_file = path
        kept = self._archive_file(path, rename="综合单价")
        self.lbl_price_src.configure(text="已读取并存入项目文件夹：" +
                                     (kept or os.path.basename(path)) + " — " + how)
        if kept:
            self._record_output("price", [kept])
        self._set_status(f"已从 {os.path.basename(path)} 填入 {len(pairs)} 行单价")

    def _import_award_doc(self):
        path = filedialog.askopenfilename(
            title="选择中标通知书",
            filetypes=[("PDF / 图片 / Word", "*.pdf *.png *.jpg *.jpeg *.bmp *.docx"),
                       ("所有文件", "*.*")])
        if path:
            self._apply_award_doc(path)

    def _apply_award_doc(self, path):
        try:
            res, how, kind, text = reader.read_award_file(path)
        except Exception as e:
            messagebox.showerror("读取失败", str(e))
            return
        # 含税合计 与 不含税×(1+税率) 对不上时，让用户自己选
        bad, exp = reader.amount_mismatch(res.get("amount"), res.get("untaxed"),
                                          res.get("tax"))
        if bad and exp:
            if messagebox.askyesno(
                    "金额对不上",
                    "读到的含税合计：%s 元\n"
                    "不含税 %s × (1+%s%%) = %s 元\n\n"
                    "两份数对不上，多半是 OCR 把数字认错了。\n\n"
                    "用推算的 %s 元吗？（点“否”＝保持 %s）"
                    % (self._fmtnum(res["amount"]), self._fmtnum(res["untaxed"]),
                       res["tax"], self._fmtnum(exp), self._fmtnum(exp),
                       self._fmtnum(res["amount"]))):
                res["amount"] = exp

        got = []
        if res.get("contractor"):
            got.append("中标单位：" + res["contractor"])
        if res.get("amount"):
            got.append("中标价：" + self._fmtnum(res["amount"]) + " 元")
        if res.get("untaxed"):
            got.append("不含税：" + self._fmtnum(res["untaxed"]) + " 元")
        if res.get("date"):
            got.append("日期：" + cn_date(res["date"]))
        if res.get("tax"):
            got.append("税率：" + res["tax"] + "%")
        if res.get("duration"):
            got.append("工期：" + res["duration"])
        if not got:
            messagebox.showwarning("没认出来", how + "\n\n请直接在下面手填。")
            return
        if not messagebox.askyesno("核对中标通知书",
                                   how + "\n\n" + "\n".join(got) + "\n\n填进去吗？"):
            return
        if res.get("contractor") and "contractor" not in self.manual:
            self.v["contractor"].set(res["contractor"])
        if res.get("amount") and "amount" not in self.manual:
            self.v["amount"].set(self._fmtnum(res["amount"]))
        if res.get("tax") and "tax_rate" not in self.manual:
            self.v["tax_rate"].set(res["tax"])
        if res.get("duration") and "duration" not in self.manual:
            self.v["duration"].set(res["duration"])
            self._update_upper()
        if res.get("date"):
            # 中标通知书日期只记到"用章申请依据"，不能覆盖合同签订日期
            self.v["seal_bid_date"].set(res["date"].isoformat())
        kept = self._archive_file(path, rename="中标通知书")
        self.lbl_award_src.configure(text="已读取并存入项目文件夹：" +
                                     (kept or os.path.basename(path)))
        if kept:
            self._record_output("award", [kept])
        self._set_status("已从中标通知书填入：" + "、".join(got))

    # ---------------- ④ 招标任务书 ----------------
    def _build_step_bid(self):
        f = self._step_frame("bid")
        ttk.Label(f, text="④ 招标任务书", style="H1.TLabel").pack(anchor="w")
        ttk.Label(f, text="   核算部出成本后，生成《招标任务书》交给招标。", style="Hint.TLabel").pack(anchor="w")

        box = ttk.LabelFrame(f, text=" 招标任务书 ")
        box.pack(fill="x", pady=12)
        inner = ttk.Frame(box)
        inner.pack(fill="x", padx=12, pady=10)

        ttk.Label(inner, text="招标方式").grid(row=0, column=0, sticky="e", padx=(0, 8), pady=6)
        ttk.Combobox(inner, textvariable=self.v.setdefault("bid_method", tk.StringVar()),
                     values=["谈判", "招标", "询价", "单一来源"], width=14).grid(row=0, column=1, sticky="w")

        ttk.Label(inner, text="出成本时间").grid(row=0, column=2, sticky="e", padx=(24, 8), pady=6)
        ttk.Entry(inner, textvariable=self.v.setdefault("cost_date", tk.StringVar()), width=18).grid(
            row=0, column=3, sticky="w")
        ttk.Label(inner, text="例：2026-11-06", style="Hint.TLabel").grid(row=0, column=4, padx=8)

        ttk.Label(inner, text="项目经理").grid(row=1, column=0, sticky="e", padx=(0, 8), pady=6)
        self.cmb_pm = ttk.Combobox(inner, textvariable=self.v.setdefault("pm_name", tk.StringVar()),
                                   values=self._pm_names(), width=12)
        self.cmb_pm.grid(row=1, column=1, sticky="w")
        self.cmb_pm.bind("<<ComboboxSelected>>", lambda e: self._on_pm_pick())
        ttk.Button(inner, text="新增/修改", width=10,
                   command=self._add_pm_preset).grid(row=1, column=2, sticky="w", padx=(6, 2))
        ttk.Button(inner, text="删除", width=6,
                   command=self._del_pm_preset).grid(row=1, column=3, sticky="w")

        ttk.Label(inner, text="联系电话").grid(row=1, column=4, sticky="e", padx=(12, 4), pady=6)
        ttk.Entry(inner, textvariable=self.v.setdefault("pm_phone", tk.StringVar()), width=16).grid(
            row=1, column=5, sticky="w")

        ttk.Label(inner, text="项目预算").grid(row=2, column=0, sticky="e", padx=(0, 8), pady=6)
        ttk.Label(inner, text="（取第③步核算表里的金额，会自动填）", style="Hint.TLabel").grid(
            row=2, column=1, columnspan=4, sticky="w")

        ttk.Label(inner, text="付款方式").grid(row=3, column=0, sticky="e", padx=(0, 8), pady=6)
        ttk.Entry(inner, textvariable=self.v.setdefault("payment", tk.StringVar()),
                  width=64).grid(row=3, column=1, columnspan=4, sticky="w", pady=6)
        ttk.Label(inner, text="（这段原样写进任务书，可自己改）",
                  style="Hint.TLabel").grid(row=4, column=1, columnspan=4, sticky="w")

        ttk.Label(inner, text="5、工期").grid(row=5, column=0, sticky="e", padx=(0, 8), pady=6)
        ttk.Entry(inner, textvariable=self.v.setdefault("duration", tk.StringVar()),
                  width=64).grid(row=5, column=1, columnspan=4, sticky="w", pady=6)
        ttk.Label(inner, text="施工工期 / 供货周期 / 养护周期，例：签订合同后 5 天内完工。",
                  style="Hint.TLabel").grid(row=5, column=5, sticky="w")

        ttk.Label(inner, text="6、保修期").grid(row=6, column=0, sticky="e", padx=(0, 8), pady=6)
        ttk.Entry(inner, textvariable=self.v.setdefault("warranty", tk.StringVar()),
                  width=64).grid(row=6, column=1, columnspan=4, sticky="w", pady=6)
        ttk.Label(inner, text="保修期 / 养护期，没有就填“无”。",
                  style="Hint.TLabel").grid(row=6, column=5, sticky="w")

        act = ttk.Frame(f)
        act.pack(fill="x")
        ttk.Button(act, text="生成招标任务书", command=lambda: self._gen("bid")).pack(side="left")
        ttk.Label(act, text="  生成：3、招标任务书-河道养护-{简称}.docx", style="Hint.TLabel").pack(side="left")

    # ---------------- 项目经理预设 ----------------
    def _pm_presets(self):
        ps = self.settings.get("pm_presets")
        if not isinstance(ps, list) or not ps:
            ps = [dict(x) for x in PM_DEFAULT]
            self.settings["pm_presets"] = ps
        return ps

    def _pm_names(self):
        return [p.get("name", "") for p in self._pm_presets() if p.get("name")]

    def _refresh_pm_combo(self):
        for name in ("cmb_pm", "cmb_pm2"):
            w = getattr(self, name, None)
            if w is not None:
                w.configure(values=self._pm_names())

    def _on_pm_pick(self, _evt=None):
        name = self.v["pm_name"].get().strip()
        for p in self._pm_presets():
            if p.get("name") == name:
                if p.get("id"):
                    self.v["pm_id"].set(p["id"])
                if p.get("phone"):
                    self.v["pm_phone"].set(p["phone"])
                break

    def _add_pm_preset(self):
        name = simpledialog.askstring("项目经理预设", "姓名：", parent=self,
                                      initialvalue=self.v["pm_name"].get().strip() or "任杰")
        if not name:
            return
        name = name.strip()
        ps = self._pm_presets()
        existing = next((p for p in ps if p.get("name") == name), None)
        # 新人的电话/身份证留空让你填；改老人时才带出原值
        phone = simpledialog.askstring("项目经理预设", f"{name} 的电话：", parent=self,
                                       initialvalue=(existing or {}).get("phone", ""))
        if phone is None:
            return
        phone = phone.strip()
        if not phone:
            messagebox.showwarning("缺少电话", f"「{name}」的电话不能空着。")
            return
        idno = simpledialog.askstring("项目经理预设", f"{name} 的身份证号（可留空）：", parent=self,
                                      initialvalue=(existing or {}).get("id", ""))
        if idno is None:
            return
        rec = {"name": name, "phone": phone, "id": (idno or "").strip()}
        replaced = False
        for i, p in enumerate(ps):
            if p.get("name") == name:
                ps[i] = rec
                replaced = True
                break
        if not replaced:
            ps.append(rec)
        self.settings["pm_presets"] = ps
        self._save_settings()
        self._refresh_pm_combo()
        self.v["pm_name"].set(name)
        self._on_pm_pick()
        self._set_status(f"已{'更新' if replaced else '新增'}项目经理预设：{name} / {phone}")

    def _del_pm_preset(self):
        name = self.v["pm_name"].get().strip()
        ps = self._pm_presets()
        if not any(p.get("name") == name for p in ps):
            messagebox.showinfo("提示", "当前这个不在预设里，没什么可删的。")
            return
        if len(ps) <= 1:
            messagebox.showinfo("提示", "至少要留一个预设，不能全删。")
            return
        if not messagebox.askyesno("删除预设", f"把「{name}」从预设里删掉吗？\n（只删预设，不影响已生成的文件）"):
            return
        self.settings["pm_presets"] = [p for p in ps if p.get("name") != name]
        self._save_settings()
        self._refresh_pm_combo()
        left = self._pm_names()
        if left:
            self.v["pm_name"].set(left[0])
            self._on_pm_pick()
        self._set_status(f"已删除项目经理预设：{name}")

    # ---------------- ⑤ 中标结果 ----------------
    def _build_step_award(self):
        f = self._step_frame("award")
        ttk.Label(f, text="⑤ 中标结果", style="H1.TLabel").pack(anchor="w")
        ttk.Label(f, text="   把中标通知书（PDF/图片）放进来，自动识别单位、中标价，核对后填入。",
                  style="Hint.TLabel").pack(anchor="w")

        bar5 = ttk.Frame(f)
        bar5.pack(fill="x", pady=(8, 4))
        ttk.Button(bar5, text="📄 放入中标通知书（PDF / 图片）…",
                   command=self._import_award_doc).pack(side="left")
        self.lbl_award_src = ttk.Label(bar5, text="还没有放入中标通知书", style="Hint.TLabel")
        self.lbl_award_src.pack(side="left", padx=10)

        box = ttk.LabelFrame(f, text=" 中标信息 ")
        box.pack(fill="x", pady=(8, 12))
        inner = ttk.Frame(box)
        inner.pack(fill="x", padx=12, pady=10)

        ttk.Label(inner, text="中标单位（承包方）").grid(row=0, column=0, sticky="e", padx=(0, 8), pady=6)
        ttk.Combobox(inner, textvariable=self.v.setdefault("contractor", tk.StringVar()),
                     values=CONTRACTORS, width=40).grid(row=0, column=1, sticky="w")

        ttk.Label(inner, text="中标价（含税）").grid(row=1, column=0, sticky="e", padx=(0, 8), pady=6)
        ttk.Entry(inner, textvariable=self.v.setdefault("amount", tk.StringVar()), width=20).grid(
            row=1, column=1, sticky="w")
        ttk.Button(inner, text="取清单合计", width=12,
                   command=self._use_item_total).grid(row=1, column=1, sticky="e")
        self.lbl_upper = ttk.Label(inner, text="", foreground="#1B5E20")
        self.lbl_upper.grid(row=2, column=1, sticky="w")
        self.v["amount"].trace_add("write", lambda *a: self._update_upper())

        ttk.Label(inner, text="税率 %").grid(row=3, column=0, sticky="e", padx=(0, 8), pady=6)
        tf = ttk.Frame(inner)
        tf.grid(row=3, column=1, sticky="w")
        ttk.Entry(tf, textvariable=self.v.setdefault("tax_rate", tk.StringVar()),
                  width=6).pack(side="left")
        ttk.Label(tf, text="   纳税人类型").pack(side="left")
        ttk.Combobox(tf, textvariable=self.v.setdefault("taxpayer", tk.StringVar()),
                     values=["一般纳税人", "小规模纳税人", "其他"], state="readonly",
                     width=12).pack(side="left", padx=4)
        ttk.Label(tf, text="（合同里对应那个方框自动打勾）", style="Hint.TLabel").pack(side="left")

        ttk.Label(inner, text="合同签订日期").grid(row=4, column=0, sticky="e", padx=(0, 8), pady=6)
        df = ttk.Frame(inner)
        df.grid(row=4, column=1, sticky="w")
        ttk.Entry(df, textvariable=self.v.setdefault("sign_date", tk.StringVar()),
                  width=18).pack(side="left")
        ttk.Label(df, text="例：2026-12-01", style="Hint.TLabel").pack(side="left", padx=8)
        ttk.Label(inner,
                  text="填了它，用章申请日（中标次日）、开工日（签订次日）、竣工日（开工+工期）都会自动算好，"
                       "第⑥步不用再填。",
                  style="Hint.TLabel").grid(row=5, column=0, columnspan=2, sticky="w", pady=(0, 4))

        act = ttk.Frame(f)
        act.pack(fill="x")
        ttk.Button(act, text="✓ 记住中标信息（文件到第⑦步生成）",
                   command=self._save_award_info).pack(side="left")
        ttk.Label(act, text="  这一步只记信息；用章申请表到第⑦步「生成其余全部文件」时一起出", style="Hint.TLabel").pack(side="left")

    def _use_item_total(self):
        total = sum(it.amount for it in self.items)
        if total <= 0:
            messagebox.showinfo("提示", "清单里还没有单价，合计为 0")
            return
        self.v["amount"].set(self._fmtnum(round(total, 2)))

    def _update_upper(self):
        try:
            v = float(self.v["amount"].get().strip() or 0)
        except ValueError:
            self.lbl_upper.configure(text="")
            return
        from core.money import rmb_upper
        self.lbl_upper.configure(text="大写：" + rmb_upper(v))

    # ---------------- ⑥ 合同 ----------------
    def _build_step_contract(self):
        f = self._step_frame("contract")
        ttk.Label(f, text="⑥ 合同", style="H1.TLabel").pack(anchor="w")
        ttk.Label(f, text="   10 种合同任选一种（顶部「合同类型」里换），其余栏目都按同一份数据自动填。", style="Hint.TLabel").pack(anchor="w")

        box = ttk.LabelFrame(f, text=" 合同信息 ")
        box.pack(fill="both", expand=True, pady=12)
        inner = ttk.Frame(box)
        inner.pack(fill="both", expand=True, padx=12, pady=10)

        ttk.Label(inner, text="合同类型").grid(row=0, column=0, sticky="ne", padx=(0, 8), pady=6)
        self.lbl_ctype = ttk.Label(inner, text="", style="H1.TLabel")
        self.lbl_ctype.grid(row=0, column=1, sticky="w", pady=6)
        ttk.Label(inner, text="（要换类型，到顶部“基本信息”里切换）",
                  style="Hint.TLabel").grid(row=0, column=2, columnspan=4, sticky="w", padx=8)

        def line(r, label, key, width=20, hint="", col=0):
            ttk.Label(inner, text=label).grid(row=r, column=col * 2, sticky="e", padx=(0, 8), pady=6)
            e = ttk.Entry(inner, textvariable=self.v.setdefault(key, tk.StringVar()), width=width)
            e.grid(row=r, column=col * 2 + 1, sticky="w", pady=6)
            if hint:
                ttk.Label(inner, text=hint, style="Hint.TLabel").grid(
                    row=r, column=col * 2 + 2, sticky="w", padx=6)
            return e

        line(1, "签订日期", "sign_date", 18, "例：2026-11-13")
        line(1, "开工日期", "start_date", 18, "例：2026-11-13", col=2)
        line(2, "竣工日期", "end_date", 18, "例：2026-11-18")
        line(2, "质保期", "warranty", 18, "没有就填“无”", col=2)

        # 项目经理：跟第④步同一套预设，选谁就把姓名/电话/身份证一起带过来
        ttk.Label(inner, text="项目经理").grid(row=3, column=0, sticky="e", padx=(0, 8), pady=6)
        self.cmb_pm2 = ttk.Combobox(inner, textvariable=self.v.setdefault("pm_name", tk.StringVar()),
                                    values=self._pm_names(), width=12)
        self.cmb_pm2.grid(row=3, column=1, sticky="w")
        self.cmb_pm2.bind("<<ComboboxSelected>>", lambda e: self._on_pm_pick())
        ttk.Button(inner, text="新增/修改", width=10,
                   command=self._add_pm_preset).grid(row=3, column=2, sticky="w", padx=(6, 2))
        ttk.Button(inner, text="删除", width=6,
                   command=self._del_pm_preset).grid(row=3, column=3, sticky="w")

        ttk.Label(inner, text="身份证号").grid(row=3, column=4, sticky="e", padx=(12, 4), pady=6)
        ttk.Entry(inner, textvariable=self.v.setdefault("pm_id", tk.StringVar()),
                  width=22).grid(row=3, column=5, sticky="w")
        line(4, "付款方式", "payment", 62)

        # 服务合同专用
        self.svc_box = ttk.LabelFrame(inner, text=" 服务合同专用 ")
        self.svc_box.grid(row=6, column=0, columnspan=6, sticky="we", pady=(10, 4))
        ttk.Label(self.svc_box, text="合同工期总日历天数").pack(side="left", padx=(10, 6), pady=6)
        ttk.Entry(self.svc_box, textvariable=self.v.setdefault("work_days", tk.StringVar()), width=8).pack(
            side="left")
        ttk.Label(self.svc_box, text="天", style="Hint.TLabel").pack(side="left", padx=4)

        # 材料采购专用
        self.mat_box = ttk.LabelFrame(inner, text=" 材料采购专用 ")
        self.mat_box.grid(row=6, column=0, columnspan=6, sticky="we", pady=(10, 4))
        m = self.mat_box
        r = ttk.Frame(m)
        r.pack(fill="x", padx=8, pady=(6, 2))
        ttk.Label(r, text="采购内容").pack(side="left")
        ttk.Entry(r, textvariable=self.v.setdefault("purchase_content", tk.StringVar()), width=20).pack(
            side="left", padx=(4, 16))
        ttk.Label(r, text="交货开始").pack(side="left")
        ttk.Entry(r, textvariable=self.v.setdefault("delivery_start", tk.StringVar()), width=13).pack(
            side="left", padx=(4, 12))
        ttk.Label(r, text="交货结束").pack(side="left")
        ttk.Entry(r, textvariable=self.v.setdefault("delivery_end", tk.StringVar()), width=13).pack(side="left", padx=4)
        r2 = ttk.Frame(m)
        r2.pack(fill="x", padx=8, pady=(2, 6))
        ttk.Label(r2, text="质保天数").pack(side="left")
        ttk.Entry(r2, textvariable=self.v.setdefault("warranty_days", tk.StringVar()), width=8).pack(
            side="left", padx=(4, 16))
        ttk.Label(r2, text="质保起算日").pack(side="left")
        ttk.Entry(r2, textvariable=self.v.setdefault("warranty_start", tk.StringVar()), width=13).pack(
            side="left", padx=4)

        line(7, "合同文件名", "contract_file", 40, "默认：{简称}合同.docx")
        act = ttk.Frame(f)
        act.pack(fill="x")
        ttk.Button(act, text="⑥ 生成合同", style="Accent.TButton",
                   command=lambda: self._gen("contract")).pack(side="left")
        ttk.Button(act, text="⚙ 导入 / 更换合同模板…",
                   command=self._open_template_import).pack(side="left", padx=10)
        ttk.Label(act, text="公司换合同模板时，从这里导入一次，以后都用新的",
                  style="Hint.TLabel").pack(side="left")

    def _open_template_import(self):
        TemplateImportDialog(self, self._ui_to_data())

    def _on_ctype_pick(self):
        name = self.cmb_ctype.get()
        key = self._ctype_map.get(name, name)
        self.v["contract_type"].set(key)
        self._on_contract_type()

    def _sync_ctype_combo(self):
        if not hasattr(self, "cmb_ctype"):
            return
        key = self.v["contract_type"].get()
        rev = {t["key"]: t["name"] for t in library.load_contract_types()}
        self.cmb_ctype.set(rev.get(key) or (next(iter(rev.values())) if rev else key))

    def _on_contract_type(self):
        t = self.v["contract_type"].get()
        self._sync_ctype_combo()
        if getattr(self, "_content_auto", False):
            p = self._ui_to_data()
            p.content = ""
            self.v["content"].set(p.auto_content)
        if hasattr(self, "lbl_ctype"):
            self.lbl_ctype.configure(text=t)
        if not (hasattr(self, "svc_box") and hasattr(self, "mat_box")):
            return
        for box, show in ((self.svc_box, t == "服务合同"), (self.mat_box, t == "材料采购合同")):
            if show:
                box.grid()
            else:
                box.grid_remove()

    # ---------------- ⑦ 其余文件 ----------------
    PRINT_COPIES = (("合同与承诺书后附清单", 6), ("联合承诺后附清单", 3),
                    ("用章申请", 1), ("招标文件盖章申请", 1))

    def _print_rank(self, path):
        """打印顺序：两个申请 → 合同 → 合同后附清单 → 补充协议
        → 联合承诺 → 联合承诺后附清单 → 其他。"""
        n = os.path.basename(path or "")
        if "用章申请" in n:
            return 1
        if "盖章申请" in n:
            return 2
        if "后附清单" in n:
            return 4 if "合同与承诺书" in n else 7
        if "补充协议" in n:
            return 5
        if "联合承诺" in n:
            return 6
        if "合同" in n and n.lower().endswith(".docx"):
            return 3
        return 8

    def _copies_for(self, name):
        for key, n in self.PRINT_COPIES:
            if key in (name or ""):
                return n
        return 3

    def _ai_review(self):
        """打开 AI 核对窗口（可视化配置 + 选步骤核对）。"""
        try:
            import ai_dialog
            ai_dialog.open_dialog(self)
        except Exception as e:
            messagebox.showerror("AI 核对打不开", str(e))
    def _mirror_date(self, src, dst):
        def cb(*_a):
            if getattr(self, "_date_syncing", False):
                return
            self._date_syncing = True
            try:
                self.v[dst].set(self.v[src].get())
            finally:
                self._date_syncing = False
        return cb

    def _apply_mode_date(self):
        """按当前选项算出用章申请日期；手动填写时返回 None。"""
        from datetime import timedelta
        from core.models import to_workday
        mode = self.v["apply_date_mode"].get()
        if mode == "手动填写":
            return None
        base = parse_date(self.v["seal_bid_date"].get())
        if not base:
            return None
        if mode == "中标通知书当天":
            return to_workday(base)
        if mode == "中标次日":
            return to_workday(base + timedelta(days=1))
        return None

    def _sync_apply_dates(self):
        d = self._apply_mode_date()
        self._date_syncing = True
        try:
            if d is None:
                self.v["seal_date"].set("")
                self.v["tender_seal_date"].set("")
            else:
                self.v["seal_date"].set(d.isoformat())
                self.v["tender_seal_date"].set(d.isoformat())
        finally:
            self._date_syncing = False

    def _open_github(self):
        try:
            import github_dialog
            github_dialog.open_dialog(self)
        except Exception as e:
            messagebox.showerror("打不开", str(e))

    def _save_award_info(self):
        """只把中标通知书的信息记下来，不生成文件（文件统一在第⑦步出）。"""
        p = self._ui_to_data()
        self._save_project(silent=True)
        self.done_steps.add("award")
        self._refresh_nav()
        self._set_status("中标信息已记住，合同用章申请到第⑦步生成")
        messagebox.showinfo(
            "已记住中标信息",
            "已保存：\n"
            f"  中标单位：{p.contractor or '（空）'}\n"
            f"  中标价：{p.amount or 0}\n"
            f"  税率：{p.tax_rate}%\n"
            f"  工期：{p.duration or '（空）'}\n"
            f"  中标通知书日期：{p.seal_bid_date or '（未读入）'}\n\n"
            "合同用章申请不在这里出，到第⑦步「生成其余全部文件」时一起生成。")

    def _check_attachments(self, action="生成"):
        """提醒：后附清单要用的两个原件是否都放进来了。"""
        root, out = self._out_dir()
        if not getattr(self, "_list_file", "") and os.path.isdir(out):
            for fn in sorted(os.listdir(out)):
                low = fn.lower()
                if (low.endswith(".xls") or low.endswith(".xlsx")) \
                        and "综合单价" not in fn and "后附清单" not in fn:
                    self._list_file = os.path.join(out, fn)
                    break
        if not getattr(self, "_price_file", ""):
            cand = os.path.join(out, "综合单价.xlsx")
            if os.path.exists(cand):
                self._price_file = cand
        missing = []
        if not getattr(self, "_list_file", "") or not os.path.exists(self._list_file):
            missing.append("第①步的工程量清单")
        if not getattr(self, "_price_file", "") or not os.path.exists(self._price_file):
            missing.append("第③步的综合单价表")
        if not missing:
            return True
        return messagebox.askyesno(
            "还缺原件",
            "这两个后附清单是直接用你的原件复制的：\n"
            "   · 合同与承诺书后附清单  ← 第①步的清单\n"
            "   · 联合承诺后附清单      ← 第③步的综合单价表\n\n"
            "现在缺：\n" + "\n".join("   · " + m for m in missing) +
            "\n\n继续" + action + "吗？\n"
            "（选“否”先去补，缺的那份会先用软件模板生成空表）")

    def _order_jobs(self, jobs):
        """打印顺序（所有项目都一样）：

        两个申请 → 合同3份 → 后附清单3份 → 补充协议
        → 6、承诺书 → 后附清单3份 → 其余承诺书
        → 联合承诺 → 联合承诺后附清单 → 其他
        """
        bucket = {"app": [], "contract": [], "list": [], "promise6": [],
                  "promise": [], "supp": [], "union": [], "union_list": [],
                  "extra": []}
        for p, n in jobs:
            base = os.path.basename(p)
            if "用章申请" in base or "盖章申请" in base:
                bucket["app"].append((p, n))
            elif "合同与承诺书后附清单" in base:
                bucket["list"].append((p, n))
            elif "联合承诺后附清单" in base:
                bucket["union_list"].append((p, n))
            elif "联合承诺" in base:
                bucket["union"].append((p, n))
            elif "补充协议" in base:
                bucket["supp"].append((p, n))
            elif "承诺书" in base:
                if base.startswith("6、") or "6、承诺书" in base:
                    bucket["promise6"].append((p, n))
                else:
                    bucket["promise"].append((p, n))
            elif base.lower().endswith(".docx") and "合同" in base:
                bucket["contract"].append((p, n))
            else:
                bucket["extra"].append((p, n))

        def by_name(items):
            return sorted(items, key=lambda j: os.path.basename(j[0]))

        seq = []
        seq += by_name(bucket["app"])
        seq += by_name(bucket["contract"])
        if bucket["list"]:
            seq.append((bucket["list"][0][0], 3))    # 合同后 3 份清单
        seq += by_name(bucket["supp"])
        seq += by_name(bucket["promise6"])
        if bucket["list"]:
            seq.append((bucket["list"][0][0], 3))    # 6、承诺书后 3 份清单
        seq += by_name(bucket["promise"])
        seq += by_name(bucket["union"])
        seq += by_name(bucket["union_list"])
        seq += by_name(bucket["extra"])
        return seq


    def _find_contract_file(self, out):
        """在项目文件夹里找第⑥步生成的合同，找不到返回 ""。"""
        if not os.path.isdir(out):
            return ""
        cands = []
        for fn in os.listdir(out):
            low = fn.lower()
            if not low.endswith(".docx"):
                continue
            if "合同" not in fn:
                continue
            if "后附清单" in fn or "用章申请" in fn:
                continue
            cands.append(os.path.join(out, fn))
        if not cands:
            return ""
        cands.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        return cands[0]

    def _print_rest(self):
        """一键打印其余文件：份数按文件类型定（清单 6 份、用章 1 份、其余 3 份）。"""
        root, out = self._out_dir()
        if not self._check_attachments("打印"):
            return
        contract = self._find_contract_file(out)
        if not contract:
            messagebox.showwarning(
                "还没有合同",
                "第⑥步的合同还没生成，这次先只打印其余文件。\n\n"
                "需要合同请先到第⑥步点「生成合同」，再回来打印。")
        _src = getattr(self, "_others", None)
        if not _src:
            _src = library.load_others()
        items = [it for it in _src if it.get("on", True)]
        if not items:
            messagebox.showinfo("没勾选文件", "第⑦步清单里一个文件都没勾选。\n先勾选要打印的文件，或点「添加文件…」。")
            return
        jobs = []
        missing = []
        for it in items:
            name = it.get("name") or ""
            p = os.path.join(out, name)
            if name and os.path.exists(p):
                jobs.append((p, self._copies_for(name)))
            else:
                missing.append(name)
        if missing:
            if not messagebox.askyesno(
                    "还有文件没生成",
                    f"这 {len(missing)} 个还没生成：\n" + "\n".join("   " + m for m in missing[:8])
                    + "\n\n先现在生成，再一起打印吗？"):
                return
            self._gen("rest")
            root, out = self._out_dir()
            jobs = []
            for it in items:
                name = it.get("name") or ""
                p = os.path.join(out, name)
                if name and os.path.exists(p):
                    jobs.append((p, self._copies_for(name)))
        if getattr(self, "print_contract", None) is not None and self.print_contract.get():
            cpath = self._find_contract_file(out)
            if cpath:
                jobs.append((cpath, 3))
        jobs = self._order_jobs(jobs)

        if not jobs:
            messagebox.showinfo("没有可打印的", "其余文件还没生成。")
            return
        preview = "\n".join(f"   {os.path.basename(p)}   ×{n} 份" for p, n in jobs)
        total = sum(n for _, n in jobs)
        if not messagebox.askyesno(
                "一键打印其余文件",
                f"将打印 {len(jobs)} 个文件，共 {total} 份：\n\n{preview}\n\n现在开始打印？"):
            return
        self._set_status(f"正在打印 {len(jobs)} 个文件…")

        def work():
            try:
                from core import printing
                ok, bad = printing.print_files(jobs)
            except Exception as e:
                ok, bad = 0, [(str(e), "")]
            def done():
                self._set_status(f"打印完成：成功 {ok} 个")
                if bad:
                    messagebox.showwarning(
                        "部分没打出来",
                        f"成功 {ok} 个，失败 {len(bad)} 个：\n\n"
                        + "\n".join(f"   {os.path.basename(str(p))}：{e}" for p, e in bad[:8]))
                else:
                    messagebox.showinfo("打印完成", f"{ok} 个文件已送去打印。")
            self.after(0, done)

        import threading
        threading.Thread(target=work, daemon=True).start()

    def _build_step_rest(self):
        f = self._step_frame("rest")
        ttk.Label(f, text="⑦ 其余文件", style="H1.TLabel").pack(anchor="w")
        ttk.Label(f, text="   下面这份清单可以改：不生成的取消勾选，要加的用“添加文件…”。",
                  style="Hint.TLabel").pack(anchor="w")

        top = ttk.Frame(f)
        top.pack(fill="x", pady=(8, 4))
        ttk.Label(top, text="用章申请日期取").pack(side="left")
        self.cmb_apply = ttk.Combobox(
            top, textvariable=self.v.setdefault("apply_date_mode", tk.StringVar()),
            values=["中标通知书当天", "中标次日", "手动填写"], state="readonly", width=14)
        self.cmb_apply.pack(side="left", padx=(4, 14))
        self.cmb_apply.bind("<<ComboboxSelected>>", lambda e: self._sync_apply_dates())

        ttk.Label(top, text="合同用章申请日期").pack(side="left")
        ttk.Entry(top, textvariable=self.v.setdefault("seal_date", tk.StringVar()),
                  width=13).pack(side="left", padx=(4, 4))
        ttk.Button(top, text="取签订", width=7,
                   command=lambda: self.v["seal_date"].set(self.v["sign_date"].get())).pack(side="left")

        ttk.Label(top, text="   招标文件盖章日期").pack(side="left")
        ttk.Entry(top, textvariable=self.v.setdefault("tender_seal_date", tk.StringVar()),
                  width=13).pack(side="left", padx=(4, 4))
        ttk.Button(top, text="取签订", width=7,
                   command=lambda: self.v["tender_seal_date"].set(self.v["sign_date"].get())).pack(side="left")
        ttk.Label(top, text="   选“手动填写”时两格自己填，填一个另一个会跟着变",
                  style="Hint.TLabel").pack(side="left")

        for _src, _dst in (("seal_date", "tender_seal_date"), ("tender_seal_date", "seal_date")):
            self.v[_src].trace_add("write", self._mirror_date(_src, _dst))

        act = ttk.Frame(f)
        act.pack(fill="x", pady=(6, 6), side="bottom")
        ttk.Button(act, text="⑦ 生成其余全部文件", style="Accent.TButton",
                   command=lambda: self._gen("rest")).pack(side="left")
        ttk.Button(act, text="🖨 一键打印（含合同3份）",
                   command=self._print_rest).pack(side="left", padx=8)
        ttk.Separator(act, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(act, text="添加文件…", command=self._others_add).pack(side="left", padx=2)
        ttk.Button(act, text="删除选中", command=self._others_del).pack(side="left", padx=2)
        ttk.Button(act, text="上移", command=lambda: self._others_move(-1)).pack(side="left", padx=2)
        ttk.Button(act, text="下移", command=lambda: self._others_move(1)).pack(side="left", padx=2)
        ttk.Button(act, text="恢复默认", command=self._others_reset).pack(side="left", padx=8)
        self.lbl_others = ttk.Label(act, text="", style="Hint.TLabel")
        self.lbl_others.pack(side="left", padx=6)

        wrap = ttk.Frame(f)
        wrap.pack(fill="both", expand=True)
        cols = ("on", "name", "kind", "tpl")
        heads = ("生成", "文件名", "填法", "模板")
        widths = (60, 300, 170, 220)
        self.tree_others = ttk.Treeview(wrap, columns=cols, show="headings")
        for c, h, w in zip(cols, heads, widths):
            self.tree_others.heading(c, text=h)
            self.tree_others.column(c, width=w, anchor="center" if c == "on" else "w")
        vs = ttk.Scrollbar(wrap, orient="vertical", command=self.tree_others.yview)
        self.tree_others.configure(yscrollcommand=vs.set)
        self.tree_others.pack(side="left", fill="both", expand=True)
        vs.pack(side="left", fill="y")
        self.tree_others.bind("<Double-1>", lambda e: self._others_toggle())
        self.tree_others.bind("<Button-1>", self._others_click, add="+")

        self._others = library.load_others()
        self.print_contract = tk.BooleanVar(value=True)   # 一键打印是否带上合同
        self._refresh_others()

    def _others_click(self, event):
        row = self.tree_others.identify_row(event.y)
        if row == "contract":
            self.print_contract.set(not self.print_contract.get())
            self._refresh_others()

    def _refresh_others(self):
        if not hasattr(self, "tree_others"):
            return
        self.tree_others.delete(*self.tree_others.get_children())
        # 第一行固定是「⑥ 合同」，勾上就一起打印（3 份）
        self.tree_others.insert("", "end", iid="contract", values=(
            "☑" if self.print_contract.get() else "☐",
            "⑥ 合同（3 份）", "第⑥步生成", "—"))
        for i, it in enumerate(self._others):
            self.tree_others.insert("", "end", iid=str(i), values=(
                "☑" if it.get("on", True) else "☐",
                it.get("name", ""),
                library.KIND_LABEL.get(it.get("kind"), it.get("kind", "")),
                it.get("tpl", "") or "—"))
        n_on = sum(1 for x in self._others if x.get("on", True))
        self.lbl_others.configure(text=f"共 {len(self._others)} 项，勾选 {n_on} 项")

    def _others_save(self):
        library.save_others(self._others)
        self._refresh_others()

    def _others_sel(self):
        s = self.tree_others.selection()
        if not s:
            return None
        try:
            return int(s[0])
        except ValueError:
            return "contract"

    def _others_toggle(self):
        i = self._others_sel()
        if i is None:
            return
        self._others[i]["on"] = not self._others[i].get("on", True)
        self._others_save()

    def _others_move(self, delta):
        i = self._others_sel()
        if i is None:
            return
        j = i + delta
        if 0 <= j < len(self._others):
            self._others[i], self._others[j] = self._others[j], self._others[i]
            self._others_save()
            self.tree_others.selection_set(str(j))

    def _others_del(self):
        i = self._others_sel()
        if i is None:
            messagebox.showinfo("提示", "先在列表里选中一项")
            return
        name = self._others[i].get("name", "")
        if not messagebox.askyesno("确认", f"从清单里去掉「{name}」？\n（只是不生成它，模板文件不动）"):
            return
        del self._others[i]
        self._others_save()

    def _others_reset(self):
        if not messagebox.askyesno("确认", "恢复成默认的 9 项？你自己添加的会没掉。"):
            return
        self._others = [dict(x) for x in library.DEFAULT_OTHERS]
        self._others_save()

    def _others_add(self):
        path = filedialog.askopenfilename(
            title="选一个要加进来的文件模板",
            filetypes=[("Word / Excel", "*.docx *.xlsx"), ("所有文件", "*.*")])
        if not path:
            return
        base = os.path.basename(path)
        stem, ext = os.path.splitext(base)
        name = simpledialog.askstring(
            "输出文件名", "生成时叫什么名字？", initialvalue=base, parent=self)
        if not name:
            return
        if not os.path.splitext(name)[1]:
            name += ext
        try:
            target = os.path.join(writable_templates_root(), "docx", base)
            os.makedirs(os.path.dirname(target), exist_ok=True)
            if os.path.abspath(path) != os.path.abspath(target):
                shutil.copyfile(path, target)
        except Exception as e:
            messagebox.showerror("复制模板失败", str(e))
            return
        kind = "docx" if ext.lower() == ".docx" else "copy"
        self._others.append({"key": "user_" + stem, "name": name, "tpl": base,
                             "kind": kind, "on": True})
        self._others_save()
        self._set_status(f"已加入：{name}（{library.KIND_LABEL.get(kind)}）")

    # ---------------- 底部 ----------------
    def _build_bottom(self):
        bar = ttk.Frame(self)
        bar.pack(fill="x", side="bottom", padx=12, pady=(4, 10))
        ttk.Button(bar, text="一键生成全部文件", style="Accent.TButton",
                   command=self._gen_all).pack(side="left")
        ttk.Button(bar, text="打开输出文件夹", command=self._open_folder).pack(side="left", padx=8)
        ttk.Button(bar, text="🗑 删除本步文件（重做）",
                   command=lambda: self._delete_step()).pack(side="left", padx=8)
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(bar, text="📁 项目管理", command=self._open_browser).pack(side="left", padx=2)
        ttk.Button(bar, text="新建项目", command=self._new_project).pack(side="left", padx=2)
        ttk.Button(bar, text="保存项目", command=self._save_project).pack(side="left", padx=2)
        ttk.Button(bar, text="☁ GitHub", command=self._open_github).pack(side="left", padx=(14, 2))

        self.status = tk.StringVar(value="就绪")
        ttk.Label(bar, textvariable=self.status, style="Hint.TLabel").pack(side="right")

    def _set_status(self, msg):
        self.status.set(msg)

    def _refresh_nav(self):
        titles = {k: t for k, t, _ in STEPS}
        need_audit = True
        if "skip_audit" in self.v:
            try:
                need_audit = not bool(self.v["skip_audit"].get())
            except Exception:
                need_audit = True
        for key, btn in self.nav_buttons.items():
            text = titles[key]
            if key == "audit" and not need_audit:
                text += "  （跳过）"
            elif key in self.done_steps:
                text += "  ✔"
            btn.configure(text=text)

    # ---------------- 拖拽 ----------------
    def _register_dnd(self):
        if not _DND_OK:
            return
        targets = [self]
        for w in (getattr(self, "tree", None), getattr(self, "tree_price", None)):
            if w is not None:
                targets.append(w)
        for w in targets:
            try:
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self._on_drop)
            except Exception:
                pass

    def _on_drop(self, event):
        try:
            paths = [p for p in self.tk.splitlist(event.data) if os.path.isfile(p)]
        except Exception:
            paths = []
        if not paths:
            return "break"
        self._handle_dropped(paths)
        return "break"

    def _handle_dropped(self, paths):
        first = paths[0]
        self._set_status("正在识别拖进来的文件…")
        self.update_idletasks()
        step = self.current_step
        if step == "price":
            k = reader.kind_of(first)
            fname = os.path.basename(first)
            if k == "excel" or any(w in fname for w in ("单价", "报价")):
                self._apply_price_doc(first)
            elif k in ("pdf", "image") or "核算" in fname:
                self._apply_cost_sheet(first)
            else:
                self._apply_price_doc(first)
            return
        if step == "award":
            self._apply_award_doc(first)
            return
        kind, why = reader.classify(first)
        name = os.path.basename(first)
        if kind == "award":
            self._set_status(f"{name}：认出是中标通知书（{why}）")
            self._apply_award_doc(first)
        elif kind == "price":
            self._set_status(f"{name}：认出是核算单价文件（{why}）")
            self._apply_price_doc(first)
        elif kind == "list":
            self._set_status(f"{name}：认出是清单（{why}）")
            self._load_list_file(first)
        else:
            if messagebox.askyesno(
                    "认不出来",
                    f"没能判断「{name}」是清单、核算文件还是中标通知书。\n\n"
                    "要不要当成「我的清单」读进来试试？"):
                self._load_list_file(first)

    def _archive_file(self, path, rename=None):
        """把用到的原始文件存一份到项目文件夹。

        rename 给定时，按这个名字存（如"核算表"、"综合单价"），扩展名保留；
        同名旧文件会被覆盖。
        """
        try:
            root, out = self._out_dir()
            os.makedirs(out, exist_ok=True)
            ext = os.path.splitext(path)[1]
            name = (rename + ext) if rename else os.path.basename(path)
            dst = os.path.join(out, name)
            if os.path.abspath(path) != os.path.abspath(dst):
                if os.path.exists(dst):
                    try:
                        os.remove(dst)
                    except Exception:
                        base = os.path.splitext(name)[0]
                        name = f"{base}_{datetime.now():%H%M%S}{ext}"
                        dst = os.path.join(out, name)
                shutil.copyfile(path, dst)
            return os.path.basename(dst)
        except Exception:
            return ""

    def _record_output(self, step, names):
        """记住这一步生成/存入过哪些文件，方便以后一步删掉重做。"""
        try:
            d = dict(getattr(self.data, "outputs", {}) or {})
            lst = list(d.get(step, []))
            for n in names:
                if n and n not in lst:
                    lst.append(n)
            d[step] = lst
            self.data.outputs = d
        except Exception:
            pass

    def _guess_step_files(self, key):
        """老项目没有记录时，按文件名猜这一步生成过什么。"""
        import glob
        root, out = self._out_dir()
        pats = {"audit": ["2、核算申请单*.docx"],
                "bid": ["3、招标任务书*.docx"],
                "award": ["景观河道工程维护合同用章申请.xlsx"],
                "contract": ["*合同.docx"]}.get(key)
        if pats:
            got = []
            for pat in pats:
                got += [os.path.basename(p) for p in glob.glob(os.path.join(out, pat))]
            return got
        if key == "rest":
            _src = getattr(self, "_others", None) or library.load_others()
            return [it["name"] for it in _src if it.get("on", True)]
        return []

    def _delete_step(self, key=None):
        """删掉当前这一步生成的文件，方便重新做。"""
        key = key or self.current_step
        title = {k: t for k, t, _ in STEPS}.get(key, key)
        if key in ("items", "price"):
            messagebox.showinfo(
                "这一步没有正文文件",
                f"「{title}」只做数据处理，不生成文件，没东西可删。\n\n"
                "要重来，直接重新读取清单 / 重新放核算表就行。")
            return
        root, out = self._out_dir()
        if not os.path.isdir(out):
            messagebox.showinfo("还没有文件夹", "项目文件夹还没建，没有要删的。")
            return
        names = list((getattr(self.data, "outputs", {}) or {}).get(key, []))
        if not names:
            names = self._guess_step_files(key)
        names = [n for n in names if os.path.exists(os.path.join(out, n))]
        if not names:
            messagebox.showinfo("没找到文件", f"「{title}」这一步现在没有生成过文件。")
            return
        msg = (f"要删除「{title}」生成的这些文件吗？\n\n"
               + "\n".join("  · " + n for n in names)
               + "\n\n删掉之后可以重新生成。")
        if not messagebox.askyesno("删除本步文件", msg, icon="warning"):
            return
        ok, fail = 0, []
        from core.recycle import send_to_recycle_bin
        for n in names:
            try:
                ok_del, err = send_to_recycle_bin(os.path.join(out, n))
                if not ok_del:
                    raise RuntimeError(err or "回收站失败")
                ok += 1
            except Exception as e:
                fail.append(f"{n}：{e}")
        d = dict(getattr(self.data, "outputs", {}) or {})
        d[key] = []
        self.data.outputs = d
        self.done_steps.discard(key)
        self._refresh_nav()
        self._save_project(silent=True)
        self._set_status(f"已删除 {ok} 个文件")
        messagebox.showinfo("已删除", f"删掉 {ok} 个文件。" +
                            ("\n\n有失败的：\n" + "\n".join(fail) if fail else ""))

    # ---------------- 数据同步 ----------------
    def _ui_to_data(self) -> ProjectData:
        p = self.data
        g = lambda k: self.v[k].get().strip() if k in self.v else ""
        p.parent_name = g("parent_name") or PARENTS[0]
        p.project_name = g("project_name")
        p.short_name = g("short_name") or p.project_name
        p.location_input = g("location_input")
        p.content = g("content")
        p.folder_name = g("folder_name")
        p.duration = g("duration") or "签订合同后5天内完工。"
        try:
            p.need_audit = (not bool(self.v["skip_audit"].get())
                            if "skip_audit" in self.v else True)
        except Exception:
            p.need_audit = True
        p.audit_date = g("audit_date")
        p.bid_method = g("bid_method") or "谈判"
        p.pm_name = g("pm_name")
        p.pm_phone = g("pm_phone")
        p.pm_id = g("pm_id")
        p.contractor = g("contractor")
        p.tax_rate = g("tax_rate") or "9"
        p.taxpayer = g("taxpayer") or "一般纳税人"
        # 手动模式下两格互相补齐：填了哪个就用哪个，另一个跟着走
        if g("apply_date_mode") == "手动填写":
            _a, _b = g("seal_date").strip(), g("tender_seal_date").strip()
            _v = _a or _b
            if _v:
                if self.v["seal_date"].get() != _v:
                    self.v["seal_date"].set(_v)
                if self.v["tender_seal_date"].get() != _v:
                    self.v["tender_seal_date"].set(_v)
        p.manual_fields = sorted(getattr(self, "manual", set()) or [])
        p.list_file = getattr(self, "_list_file", "") or ""
        p.price_file = getattr(self, "_price_file", "") or ""
        _m = g("apply_date_mode")
        p.apply_date_mode = ("award" if _m == "中标通知书当天"
                             else "manual" if _m == "手动填写" else "next")
        p.contract_type = g("contract_type") or CONTRACT_TYPES[0]
        p.service_qual = g("service_qual")
        p.payment = g("payment")
        p.warranty = g("warranty") or "无"
        p.purchase_content = g("purchase_content")
        p.payment_extra = p.payment_extra
        for key, attr in (("sign_date", "sign_date"), ("start_date", "start_date"),
                          ("end_date", "end_date"), ("cost_date", "cost_date"),
                          ("seal_date", "seal_date"), ("seal_bid_date", "seal_bid_date"), ("sign_place_date", "sign_place_date"),
                          ("delivery_start", "delivery_start"),
                          ("delivery_end", "delivery_end"),
                          ("warranty_start", "warranty_start")):
            setattr(p, attr, parse_date(g(key)))
        # 日期链条统一由 ProjectData.chain_apply / chain_start / chain_end 计算，
        # 这里不再反向回写 self.v，避免误触发 trace 把自动值锁进 self.manual。
        if p.sign_date:
            p.sign_date = to_workday(p.sign_date)
        try:
            p.amount = float(g("amount") or 0)
        except ValueError:
            p.amount = 0.0
        try:
            p.audit_amount = float(g("target_total") or 0)
        except (ValueError, TypeError):
            p.audit_amount = 0.0
        try:
            p.work_days = int(float(g("work_days") or 15))
        except ValueError:
            p.work_days = 15
        try:
            p.warranty_days = int(float(g("warranty_days") or 365))
        except ValueError:
            p.warranty_days = 365
        p.items = [Item(**{k: getattr(it, k) for k in
                           ("name", "model", "unit", "qty", "note", "price", "qty_text")})
                   for it in self.items]
        return p

    def _sync_ui_from_data(self):
        self._loading = True
        try:
            return self._sync_ui_from_data_inner()
        finally:
            self._loading = False

    def _sync_ui_from_data_inner(self):
        p = self.data
        s = self.settings
        mapping = {
            "parent_name": p.parent_name or s.get("parent", PARENTS[0]),
            "project_name": p.project_name,
            "short_name": p.short_name or p.project_name,
            "location_input": p.location_input,
            "content": p.content,
            "folder_name": p.folder_name,
            "root": s.get("root", DEFAULT_ROOT),
            "duration": p.duration or s.get("duration", ""),
            "skip_audit": not bool(p.need_audit),
            "audit_date": p.audit_date or dot_date(date.today()),
            "bid_method": p.bid_method or s.get("bid_method", "谈判"),
            "cost_date": p.cost_date.isoformat() if p.cost_date else "",
            "pm_name": p.pm_name or s.get("pm_name") or "任杰",
            "pm_phone": p.pm_phone or s.get("pm_phone") or PM_DEFAULT[0]["phone"],
            "pm_id": p.pm_id or s.get("pm_id") or "12022219920304751X",
            "contractor": p.contractor or s.get("contractor", CONTRACTORS[0]),
            "amount": self._fmtnum(p.amount) if p.amount else "",
            "tax_rate": p.tax_rate or s.get("tax", "9"),
            "taxpayer": p.taxpayer or "一般纳税人",
            "tender_seal_date": p.seal_date.isoformat() if p.seal_date else "",
            "apply_date_mode": {"award": "中标通知书当天", "manual": "手动填写"}
                                 .get(getattr(p, "apply_date_mode", "next"), "中标次日"),
            "sign_date": p.sign_date.isoformat() if p.sign_date else "",
            "start_date": p.start_date.isoformat() if p.start_date else "",
            "end_date": p.end_date.isoformat() if p.end_date else "",
            "warranty": p.warranty,
            "payment": p.payment or s.get("payment", ""),
            "contract_type": p.contract_type,
            "service_qual": p.service_qual,
            "work_days": str(p.work_days),
            "purchase_content": p.purchase_content,
            "delivery_start": p.delivery_start.isoformat() if p.delivery_start else "",
            "delivery_end": p.delivery_end.isoformat() if p.delivery_end else "",
            "warranty_days": str(p.warranty_days),
            "warranty_start": p.warranty_start.isoformat() if p.warranty_start else "",
            "seal_date": (p.seal_date or p.sign_date).isoformat() if (p.seal_date or p.sign_date) else "",
            "seal_bid_date": p.seal_bid_date.isoformat() if p.seal_bid_date else "",
            "sign_place_date": (p.sign_place_date or p.sign_date).isoformat()
            if (p.sign_place_date or p.sign_date) else "",
            "contract_file": "",
            "target_total": self._fmtnum(p.audit_amount) if p.audit_amount else "",
        }
        for k, val in mapping.items():
            if k not in self.v:
                self.v[k] = tk.StringVar()
            self.v[k].set(val)
        self.items = [Item(**{kk: getattr(it, kk) for kk in
                              ("name", "model", "unit", "qty", "note", "price", "qty_text")})
                      for it in p.items]

    # ---------------- 生成 ----------------
    def _check_base(self) -> bool:
        if not self.v["project_name"].get().strip():
            messagebox.showwarning("缺少信息", "请先填“施工项目全称”")
            return False
        if not self.v["folder_name"].get().strip():
            self._auto_folder()
        return True

    def _out_dir(self):
        root = self.v["root"].get().strip() or DEFAULT_ROOT
        folder = self.v["folder_name"].get().strip()
        return root, generator.project_dir(root, self._ui_to_data())

    def _sync_folder_name(self):
        """第③/⑤步改了项目名之后，把已建好的文件夹改成新名字。"""
        old = getattr(self, "_created_dir", "")
        if not old or not os.path.isdir(old):
            return
        root, out = self._out_dir()
        if os.path.normpath(out) == os.path.normpath(old):
            return
        try:
            if os.path.isdir(out):
                messagebox.showwarning(
                    "文件夹重名", f"新名字的文件夹已经存在：\n{out}\n\n请手动合并或改名。")
                return
            os.rename(old, out)
            self._created_dir = out
            if self.source_files:
                self._list_file = self.source_files[0]
            self._set_status("文件夹已改名为：" + os.path.basename(out))
        except Exception as e:
            messagebox.showwarning(
                "文件夹没改成",
                f"改名失败（很可能有文件正被 Excel/Word 打开）：\n{e}\n\n"
                f"请手动把\n  {old}\n改成\n  {out}")

    def _gen(self, key):
        if not self._check_base():
            return
        self._sync_folder_name()
        p = self._ui_to_data()
        key = self.current_step if key is None else key
        if key == "audit" and not p.need_audit:
            messagebox.showinfo(
                "本工程跳过这一步",
                "已勾选“不用报核算申请”，这一步不生成文件。\n\n"
                "到第③步把核算部的《工程施工费用核算表》放进来就行。")
            return
        if key == "rest" and not self._check_attachments("生成"):
            return
        try:
            root, out = self._out_dir()
            opts = {"contract_file": self.v["contract_file"].get().strip()
                    if "contract_file" in self.v else ""}
            if key == "rest" and getattr(self, "_others", None):
                opts["items"] = [it for it in self._others if it.get("on", True)]
            made = generator.run_step(key, p, out, opts)
            self._after_gen(p, out, made)
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("生成失败", f"{e}\n\n详细信息见控制台")

    def _gen_all(self):
        if not self._check_base():
            return
        p = self._ui_to_data()
        try:
            root, out = self._out_dir()
            made = generator.generate_all(
                p, out, self.v["contract_file"].get().strip() if "contract_file" in self.v else "")
            self._after_gen(p, out, made)
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("生成失败", f"{e}\n\n详细信息见控制台")

    def _after_gen(self, p, out, made):
        self.done_steps.add(self.current_step)
        self._record_output(self.current_step, made)
        self._refresh_nav()
        self._save_project(silent=True)
        self._save_settings()
        self._set_status(f"已生成 {len(made)} 个文件 → {out}")
        messagebox.showinfo("完成", f"已生成 {len(made)} 个文件：\n\n" + "\n".join(made) +
                            f"\n\n目录：{out}")
        self._open_folder(quiet=True)

    def _open_folder(self, quiet=False):
        try:
            root, out = self._out_dir()
        except Exception:
            return
        target = out if os.path.isdir(out) else root
        if not os.path.isdir(target):
            if not quiet:
                messagebox.showinfo("提示", "目录还不存在，先点一次“生成”吧")
            return
        try:
            os.startfile(target)
        except Exception:
            subprocess.Popen(["explorer", target])

    # ---------------- 项目文件 ----------------
    def _project_path(self):
        root = self.v["root"].get().strip() or DEFAULT_ROOT
        folder = self.v["folder_name"].get().strip()
        if not folder:
            return None
        return os.path.join(root, folder, "_项目数据.json")

    def _save_project(self, silent=False):
        path = self._project_path()
        if not path:
            if not silent:
                messagebox.showinfo("提示", "还没有文件夹名")
            return
        try:
            p = self._ui_to_data()
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, "w", encoding="utf-8") as f:
                json.dump(p.to_dict(), f, ensure_ascii=False, indent=2)
            self.project_file = path
            if not silent:
                self._set_status("项目已保存：" + path)
                messagebox.showinfo("已保存", path)
        except Exception as e:
            messagebox.showerror("保存失败", str(e))

    def _open_browser(self):
        root = self.v["root"].get().strip() or DEFAULT_ROOT
        ProjectBrowser(self, root, self._load_project_from_info,
                       on_deleted=self._project_deleted)

    def _project_deleted(self, info):
        """删掉的项目如果正是当前打开的那个，界面清空。"""
        cur = self.v["folder_name"].get().strip()
        if cur and cur == info.get("folder"):
            self._reset_project()
            self._set_status(f"「{info['folder']}」已删除，界面已清空")

    def _load_project_from_info(self, info):
        try:
            self._apply_project_file(info["json"], info["folder"])
            self._set_status(f"已打开项目：{info['folder']}")
        except Exception as e:
            messagebox.showerror("打开失败", str(e))

    def _apply_project_file(self, path, folder=None):
        with open(path, "r", encoding="utf-8") as f:
            d = json.load(f)
        self.data = ProjectData.from_dict(d)
        self.data.folder_name = folder or os.path.basename(os.path.dirname(path))
        self._short_auto = False
        self._folder_auto = False
        self._content_auto = (getattr(self.data, "content_source", "auto") == "auto")
        self.manual = set(getattr(self.data, "manual_fields", []) or [])
        self._list_file = getattr(self.data, "list_file", "") or ""
        self._price_file = getattr(self.data, "price_file", "") or ""
        self._sync_ui_from_data()
        if hasattr(self, "lbl_src"):
            self.lbl_src.configure(text="当前清单：（来自已打开的项目）")
        self._refresh_items()
        self._refresh_price_tree()
        self._update_upper()
        self._on_contract_type()
        self._on_need_audit()
        self.v["root"].set(os.path.dirname(os.path.dirname(path)))
        self._show_step("items")

    def _open_project(self):
        root = self.v["root"].get().strip() or DEFAULT_ROOT
        path = filedialog.askopenfilename(
            title="打开项目数据", initialdir=root if os.path.isdir(root) else None,
            filetypes=[("项目数据", "_项目数据.json"), ("JSON", "*.json")])
        if not path:
            return
        try:
            self._apply_project_file(path)
            self._set_status("已打开：" + path)
        except Exception as e:
            messagebox.showerror("打开失败", str(e))

    def _new_project(self):
        if not messagebox.askyesno("新建项目", "清空当前内容，开始新项目？"):
            return
        self._reset_project()

    def _reset_project(self):
        self.data = ProjectData()
        self.data.parent_name = self.v["parent_name"].get() or PARENTS[0]
        for k in ("project_name", "short_name", "folder_name", "location_input",
                  "content", "amount", "sign_date", "start_date", "end_date", "seal_date",
                  "cost_date", "contract_file", "target_total",
                  # 下面这些以前没清，会把上一个项目带进新项目
                  "contractor", "pm_name", "pm_phone", "pm_id", "payment", "duration",
                  "warranty", "tax_rate", "seal_bid_date", "tender_seal_date",
                  "purchase_content", "service_qual", "delivery_start", "delivery_end",
                  "warranty_start", "work_days"):
            if k in self.v:
                self.v[k].set("")
        if "apply_date_mode" in self.v:
            self.v["apply_date_mode"].set("中标次日")
        if "taxpayer" in self.v:
            self.v["taxpayer"].set("一般纳税人")
        self.data.items = []
        self.items = []
        self.source_files = []
        self.list_path = None
        self.project_file = None
        self._created_dir = ""
        self._short_auto = True
        self._folder_auto = True
        self._content_auto = False
        if hasattr(self, "lbl_src"):
            self.lbl_src.configure(text="当前清单：未选择")
        if hasattr(self, "lbl_price_src"):
            self.lbl_price_src.configure(text="还没有放入核算文件（也可以直接双击表格手填单价）")
        if hasattr(self, "lbl_award_src"):
            self.lbl_award_src.configure(text="还没有放入中标通知书")
        self.done_steps.clear()
        self.manual = set()
        self.data.content_source = "auto"
        if "skip_audit" in self.v:
            self.v["skip_audit"].set(False)
            self._on_need_audit()
        self._refresh_items()
        self._refresh_price_tree()
        self.v["audit_date"].set(dot_date(date.today()))
        self._show_step("items")
        self._set_status("已新建项目")

    def _on_close(self):
        self._save_settings()
        self.destroy()


def main():
    enable_dpi()
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
