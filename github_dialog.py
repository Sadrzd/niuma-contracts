# -*- coding: utf-8 -*-
"""GitHub 同步窗口：填仓库地址和 token，点上传/拉取。"""
import threading
import tkinter as tk
from tkinter import messagebox, ttk

from core import gitsync


class GithubDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("GitHub 同步")
        self.resizable(False, False)
        w, h = 720, 560
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw - w) // 2}+{(sh - h) // 3}")
        self.transient(app)
        self.grab_set()
        self.option_add("*Font", ("Microsoft YaHei UI", 10))

        s = app.settings
        self.v_repo = tk.StringVar(value=s.get("git_repo", ""))
        self.v_branch = tk.StringVar(value=s.get("git_branch", "main"))
        self.v_token = tk.StringVar(value=s.get("git_token", ""))
        self.v_dir = tk.StringVar(value=s.get("git_dir", r"F:\deep\工作\水务维修养护生成器"))

        tk.Label(self, text="同步到 GitHub", font=("Microsoft YaHei UI", 14, "bold")).pack(
            anchor="w", padx=16, pady=(14, 2))
        tk.Label(self, text="填好一次就记住，以后只点按钮。第一次上传会把整个目录推上去。",
                 fg="#666").pack(anchor="w", padx=16, pady=(0, 10))

        box = ttk.LabelFrame(self, text=" 设置 ")
        box.pack(fill="x", padx=16)
        rows = [("仓库地址", self.v_repo, 52, False, "https://github.com/用户名/仓库.git"),
                ("分支", self.v_branch, 16, False, "一般 main"),
                ("Token", self.v_token, 52, True, "GitHub 个人访问令牌 ghp_…（需要 repo 权限）"),
                ("本地目录", self.v_dir, 52, False, "要同步哪个文件夹")]
        for i, (label, var, width, secret, hint) in enumerate(rows):
            ttk.Label(box, text=label).grid(row=i, column=0, sticky="e", padx=(10, 8), pady=5)
            ttk.Entry(box, textvariable=var, width=width,
                      show="•" if secret else "").grid(row=i, column=1, sticky="w", pady=5)
            ttk.Label(box, text=hint, foreground="#888").grid(row=i, column=2, sticky="w",
                                                             padx=(10, 10))

        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=16, pady=10)
        self.btn_up = ttk.Button(bar, text="⬆ 上传到 GitHub", style="Accent.TButton",
                                 command=self._push)
        self.btn_up.pack(side="left")
        self.btn_pull = ttk.Button(bar, text="⬇ 从 GitHub 拉取", command=self._pull)
        self.btn_pull.pack(side="left", padx=10)

        self.log = tk.Text(self, height=12, bg="#fafafa", relief="flat",
                           font=("Consolas", 9))
        self.log.pack(fill="both", expand=True, padx=16, pady=(0, 6))
        self.log.configure(state="disabled")

        tk.Label(self, text="⚠ 拉取会用 GitHub 上的内容覆盖本地同名文件，改之前先上传。",
                 fg="#b26a00").pack(anchor="w", padx=16)
        ttk.Button(self, text="关闭", command=self.destroy).pack(anchor="e", padx=16, pady=10)

    def _save(self):
        s = self.app.settings
        s["git_repo"] = self.v_repo.get().strip()
        s["git_branch"] = self.v_branch.get().strip() or "main"
        s["git_token"] = self.v_token.get().strip()
        s["git_dir"] = self.v_dir.get().strip()
        try:
            self.app._save_settings()
        except Exception:
            pass

    def _log(self, m):
        self.log.configure(state="normal")
        self.log.insert("end", m + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _go(self, fn, label):
        if not self.v_repo.get().strip():
            messagebox.showinfo("还不能同步", "先填仓库地址。", parent=self)
            return
        if not self.v_token.get().strip():
            messagebox.showinfo("还不能同步", "先填 Token（GitHub 个人访问令牌）。", parent=self)
            return
        self._save()
        self.btn_up.configure(state="disabled")
        self.btn_pull.configure(state="disabled")
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self._log(f"{label}中，请稍等…")

        repo, token = self.v_repo.get().strip(), self.v_token.get().strip()
        branch, path = self.v_branch.get().strip() or "main", self.v_dir.get().strip()

        def work():
            try:
                ok, msg = fn(path, repo, token, branch)
            except Exception as e:
                ok, msg = False, str(e)
            self.after(0, lambda: self._done(ok, msg, label))

        threading.Thread(target=work, daemon=True).start()

    def _done(self, ok, msg, label):
        self.btn_up.configure(state="normal")
        self.btn_pull.configure(state="normal")
        tail = "\n".join((msg or "").strip().splitlines()[-12:])
        self._log(("✅ " if ok else "❌ ") + label + ("成功" if ok else "失败"))
        self._log(tail)
        if ok:
            self.app._set_status("GitHub " + label + "完成")
        else:
            messagebox.showerror(label + "失败", tail[-500:] or "未知错误", parent=self)

    def _push(self):
        self._go(lambda p, r, t, b: gitsync.push(p, r, t, b, "同步 " +
                                                 __import__("datetime").datetime.now()
                                                 .strftime("%Y-%m-%d %H:%M")), "上传")

    def _pull(self):
        if not messagebox.askyesno("确认拉取",
                                   "会用 GitHub 上的内容覆盖本地同名文件。\n继续吗？", parent=self):
            return
        self._go(gitsync.pull, "拉取")


def open_dialog(app):
    GithubDialog(app)
