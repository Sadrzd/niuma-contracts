# -*- coding: utf-8 -*-
"""AI 核对对话框：可视化配置 + 选择要核对的步骤（配色跟随主界面）。"""
import threading
import tkinter as tk

from core import ai


def _pal(app):
    p = getattr(app, "PAL", None) or {}
    return {
        "BG": p.get("BG", "#F6F8FB"),
        "CARD": p.get("CARD", "#E3EDFB"),
        "SURFACE": p.get("SURFACE", "#FFFFFF"),
        "TEXT": p.get("TEXT", "#1B1C1E"),
        "HINT": p.get("HINT", "#6B7280"),
        "BORDER": p.get("BORDER", "#D6DFEC"),
        "PRIMARY": p.get("PRIMARY", "#3B6FC4"),
        "SEL": p.get("SEL", "#CFE1F9"),
    }


class AiDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app)
        self.app = app
        P = self.P = _pal(app)
        self.title("AI 核对")
        self.configure(background=P["BG"])
        self.resizable(False, False)
        w, h = 720, 660
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw - w) // 2}+{(sh - h) // 3}")
        self.transient(app)
        self.grab_set()

        s = app.settings
        self.v_base = tk.StringVar(value=s.get("ai_base") or ai.DEFAULT_BASE)
        self.v_key = tk.StringVar(value=s.get("ai_key") or "")
        self.v_model = tk.StringVar(value=s.get("ai_model") or ai.DEFAULT_MODEL)

        pad = 16
        tk.Label(self, text="AI 核对（可选）", bg=P["BG"], fg=P["TEXT"],
                 font=("Microsoft YaHei UI", 15, "bold")).pack(anchor="w", padx=pad, pady=(14, 2))
        tk.Label(self, text="不配置就完全不用 AI，正常生成功能不受影响。",
                 bg=P["BG"], fg=P["HINT"],
                 font=("Microsoft YaHei UI", 9)).pack(anchor="w", padx=pad, pady=(0, 10))

        card = self._card(pad)

        rows = [("API 地址", self.v_base, 42, False,
                 "默认即可"),
                ("密钥 Key", self.v_key, 42, True,
                 "sk-…（只存本机）"),
                ("模型", self.v_model, 22, False,
                 "例：deepseek-chat")]
        for i, (label, var, width, secret, hint) in enumerate(rows):
            tk.Label(card, text=label, bg=P["CARD"], fg=P["TEXT"], width=9, anchor="e",
                     font=("Microsoft YaHei UI", 10)).grid(
                row=i, column=0, sticky="e", padx=(14, 10), pady=(10 if i == 0 else 6, 0))
            e = tk.Entry(card, textvariable=var, width=width, show="•" if secret else "",
                         bg=P["SURFACE"], fg=P["TEXT"], insertbackground=P["TEXT"],
                         relief="flat", highlightthickness=1,
                         highlightbackground=P["BORDER"], highlightcolor=P["PRIMARY"],
                         font=("Microsoft YaHei UI", 10))
            e.grid(row=i, column=1, columnspan=2, sticky="w",
                   pady=(10 if i == 0 else 6, 0), ipady=4)
            tk.Label(card, text=hint, bg=P["CARD"], fg=P["HINT"],
                     font=("Microsoft YaHei UI", 9)).grid(
                row=i, column=3, sticky="w", padx=(12, 14),
                pady=(10 if i == 0 else 6, 0))

        bar = tk.Frame(card, bg=P["CARD"])
        bar.grid(row=3, column=0, columnspan=4, sticky="we", padx=14, pady=(10, 12))
        card.grid_columnconfigure(1, weight=1)
        self._btn(bar, "保存设置", self._save, primary=True).pack(side="left")
        tk.Label(bar, text="保存后按钮才有反应；密钥只存在本机 config.json。",
                 bg=P["CARD"], fg=P["HINT"], font=("Microsoft YaHei UI", 9)).pack(
            side="left", padx=12)

        card2 = self._card(pad)
        tk.Label(card2, text="选择要核对的步骤（可多选）", bg=P["CARD"], fg=P["TEXT"],
                 font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w", padx=14, pady=(10, 4))
        grid = tk.Frame(card2, bg=P["CARD"])
        grid.pack(anchor="w", padx=12, pady=(0, 12))
        self.checks = {}
        for idx, (key, label, _f) in enumerate(ai.GROUPS):
            v = tk.BooleanVar(value=(key in ("bid", "contract")))
            cb = tk.Checkbutton(grid, text=label, variable=v, bg=P["CARD"], fg=P["TEXT"],
                                activebackground=P["CARD"], activeforeground=P["PRIMARY"],
                                selectcolor=P["SURFACE"], anchor="w", width=26,
                                highlightthickness=0, bd=0,
                                font=("Microsoft YaHei UI", 10))
            cb.grid(row=idx // 2, column=idx % 2, sticky="w", padx=(0, 12), pady=3)
            self.checks[key] = v

        foot = tk.Frame(self, bg=P["BG"])
        foot.pack(side="bottom", fill="x", padx=pad, pady=(0, 14))
        self.btn = self._btn(foot, "开始核对", self._run, primary=True, width=14)
        self.btn.pack(side="right")
        self._btn(foot, "关闭", self.destroy, width=8).pack(side="right", padx=10)

        box3 = tk.Frame(self, bg=P["BG"])
        box3.pack(fill="both", expand=True, padx=pad, pady=(0, 6))
        tk.Label(box3, text="核对结果", bg=P["BG"], fg=P["TEXT"],
                 font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w", pady=(0, 4))
        wrap = tk.Frame(box3, bg=P["BORDER"], highlightthickness=0)
        wrap.pack(fill="both", expand=True)
        self.log = tk.Text(wrap, height=8, relief="flat", bd=0, wrap="word",
                           bg=P["SURFACE"], fg=P["TEXT"], insertbackground=P["TEXT"],
                           padx=10, pady=8, font=("Microsoft YaHei UI", 9))
        sb = tk.Scrollbar(wrap, command=self.log.yview, bg=P["BORDER"],
                          troughcolor=P["BG"], bd=0, highlightthickness=0)
        self.log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.log.pack(side="left", fill="both", expand=True, padx=1, pady=1)
        self.log.configure(state="disabled")

    # ---------- 小工具 ----------
    def _card(self, pad):
        P = self.P
        outer = tk.Frame(self, bg=P["BORDER"])
        outer.pack(fill="x", padx=pad, pady=(0, 10))
        inner = tk.Frame(outer, bg=P["CARD"])
        inner.pack(fill="both", expand=True, padx=1, pady=1)
        return inner

    def _btn(self, parent, text, cmd, primary=False, width=10):
        P = self.P
        return tk.Button(parent, text=text, command=cmd, width=width,
                         bg=P["PRIMARY"] if primary else P["CARD"],
                         fg="#FFFFFF" if primary else P["TEXT"],
                         activebackground=P["PRIMARY"], activeforeground="#FFFFFF"
                         if primary else P["TEXT"],
                         relief="flat", bd=0, highlightthickness=1,
                         highlightbackground=P["BORDER"] if not primary else P["PRIMARY"],
                         font=("Microsoft YaHei UI", 10, "bold" if primary else "normal"),
                         cursor="hand2", pady=5)

    def _log(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _save(self):
        s = self.app.settings
        s["ai_base"] = self.v_base.get().strip() or ai.DEFAULT_BASE
        s["ai_key"] = self.v_key.get().strip()
        s["ai_model"] = self.v_model.get().strip() or ai.DEFAULT_MODEL
        try:
            self.app._save_settings()
            self.app._set_status("AI 设置已保存")
            self._log("设置已保存。" + ("" if s["ai_key"] else "（密钥还是空的，暂时不能核对）"))
        except Exception as e:
            self._log("保存失败：" + str(e))

    def _payload(self, key, fields, p):
        if fields == "items":
            rows = []
            for it in (p.items or [])[:15]:
                rows.append({"名称": it.name, "型号": it.model, "单位": it.unit,
                             "数量": it.qty, "单价": it.price})
            return {"清单前15行": rows, "清单行数": len(p.items or []),
                    "清单合计": round(sum((it.qty or 0) * (it.price or 0)
                                          for it in (p.items or [])), 2)}
        out = {}
        for f in fields:
            val = getattr(p, f, "")
            if f == "project_type":
                val = p.project_type
            elif f == "price_category":
                val = p.price_category
            if val not in ("", None):
                out[ai.LABELS.get(f, f)] = val
        return out

    def _run(self):
        if not self.v_key.get().strip():
            self._log("先在「密钥 Key」里填好，再点保存。")
            return
        picked = [g for g in ai.GROUPS if self.checks[g[0]].get()]
        if not picked:
            self._log("至少勾选一个步骤。")
            return
        self._save()
        p = self.app._ui_to_data()
        self.btn.configure(state="disabled", text="核对中…")
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self._last = []

        def work():
            total = 0
            for key, label, fields in picked:
                try:
                    data = self._payload(key, fields, p)
                    if not data:
                        self.after(0, lambda label=label: self._log(f"【{label}】没有数据，跳过"))
                        continue
                    self.after(0, lambda label=label: self._log(f"【{label}】核对中…"))
                    issues = ai.review(self.app.settings, label, data)
                except Exception as e:
                    self.after(0, lambda e=e, label=label: self._log(f"【{label}】失败：{e}"))
                    continue
                total += len(issues)
                self.after(0, lambda label=label, issues=issues: self._show(label, issues))
            self.after(0, lambda t=total: self._done(t))

        threading.Thread(target=work, daemon=True).start()

    def _show(self, label, issues):
        if not issues:
            self._log(f"【{label}】没发现问题。")
            return
        self._log(f"【{label}】{len(issues)} 处：")
        for f, prob, sug in issues:
            self._log(f"    · {f}：{prob}")
            if sug:
                self._log(f"      建议 → {sug}")
        self._last.extend(issues)

    def _done(self, total):
        self.btn.configure(state="normal", text="开始核对")
        if not total:
            self._log("—— 核对完成，没有发现问题。")
            return
        self._log(f"—— 共 {total} 处建议。")
        from tkinter import messagebox
        if not messagebox.askyesno("AI 核对", f"共 {total} 处建议，要不要按建议改掉？", parent=self):
            return
        label2key = {v: k for k, v in ai.LABELS.items()}
        n = 0
        for f, prob, sug in getattr(self, "_last", []):
            key = label2key.get(f) or (f if f in self.app.v else "")
            if key and sug:
                self.app.v[key].set(sug)
                n += 1
        self.app._set_status(f"AI 建议已填入 {n} 项")
        self._log(f"—— 已把 {n} 项建议填进基本信息，请逐项核对。")
        self._last = []


def open_dialog(app):
    AiDialog(app)
