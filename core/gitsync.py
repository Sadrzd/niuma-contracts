# -*- coding: utf-8 -*-
"""把工程目录同步到 GitHub（用随软件带的便携版 git，不用装环境）。

安全要点：
1. Token 不写进 .git/config —— 通过 GIT_ASKPASS 临时脚本提供，只存在于进程环境里；
2. 不做无条件强推（push -f），推不上去就把错误原样返回；
3. 拉取前若本地有改动，先导出一份 .patch 备份，再快进合并；
4. .gitignore 里排除 config.json（里面存着 API Key / Token）和密钥文件。

config.json 里保存：
    "git_repo":  "https://github.com/用户名/仓库.git",
    "git_branch": "main",
    "git_token": "ghp_xxx",
    "git_dir":   "F:\\deep\\工作\\水务维修养护生成器"
"""
import base64
import os
import subprocess
import tempfile
from datetime import datetime

CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)

GITIGNORE = """__pycache__/
*.pyc
build/
dist/
发布/
示例输出/
*.log
*.zip
*.spec
config.json
*.key
*.pem
"""


def find_git():
    """优先用随软件带的便携 git，其次系统装的。"""
    import sys
    env = os.environ.get("NM_GIT_PATH")
    if env and os.path.exists(env):
        return env
    if getattr(sys, "frozen", False):
        app_dir = os.path.dirname(os.path.abspath(sys.executable))
    else:
        app_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    cands = [
        os.path.join(app_dir, "git", "cmd", "git.exe"),
        os.path.join(os.path.dirname(app_dir), "git", "cmd", "git.exe"),
        r"C:\Program Files\Git\cmd\git.exe",
        r"C:\Program Files (x86)\Git\cmd\git.exe",
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Git", "cmd", "git.exe"),
    ]
    for c in cands:
        if c and os.path.exists(c):
            return c
    try:
        r = subprocess.run(["git", "--version"], capture_output=True, text=True,
                           creationflags=CREATE_NO_WINDOW, timeout=15)
        if r.returncode == 0:
            return "git"
    except Exception:
        pass
    return ""


def _askpass(tmpdir, token):
    """生成一次性 askpass 脚本，token 只走环境变量，不落配置。"""
    bat = os.path.join(tmpdir, "askpass.cmd")
    with open(bat, "w", encoding="utf-8", newline="\r\n") as f:
        f.write("@echo off\r\n")
        f.write('echo %1 | findstr /I "username" >nul\r\n')
        f.write("if %errorlevel%==0 (echo x-access-token) else (echo %NM_GIT_TOKEN%)\r\n")
    env = os.environ.copy()
    env["NM_GIT_TOKEN"] = token or ""
    env["GIT_ASKPASS"] = bat
    env["GIT_TERMINAL_PROMPT"] = "0"
    return env


def _run(git, cwd, args, timeout=180, env=None):
    r = subprocess.run([git] + args, cwd=cwd, capture_output=True, text=True,
                       creationflags=CREATE_NO_WINDOW, timeout=timeout,
                       encoding="utf-8", errors="replace", env=env)
    return r.returncode, (r.stdout or "") + (r.stderr or "")


def ensure_repo(git, path, repo, token, branch):
    """目录没有 .git 就 init + 关联远程（远程地址不含 token）。返回 (ok, msg)"""
    if not os.path.isdir(path):
        return False, "目录不存在：" + path
    if not repo.strip():
        return False, "还没填仓库地址"
    gitdir = os.path.join(path, ".git")
    if not os.path.isdir(gitdir):
        code, out = _run(git, path, ["init"])
        if code != 0:
            return False, out
        _run(git, path, ["checkout", "-b", branch])
    gi = os.path.join(path, ".gitignore")
    if not os.path.exists(gi):
        try:
            with open(gi, "w", encoding="utf-8") as f:
                f.write(GITIGNORE)
        except Exception:
            pass
    if not _run(git, path, ["config", "user.name"])[1].strip():
        _run(git, path, ["config", "user.name", "牛马合同生成器"])
    if not _run(git, path, ["config", "user.email"])[1].strip():
        _run(git, path, ["config", "user.email", "noreply@local"])
    # 远程地址不带 token，避免写进 .git/config
    _run(git, path, ["remote", "remove", "origin"])
    code, out = _run(git, path, ["remote", "add", "origin", repo.strip()])
    return (code == 0), out


def _with_askpass(repo, token, fn):
    tmp = tempfile.mkdtemp(prefix="nmgit_")
    try:
        env = _askpass(tmp, token)
        return fn(env)
    finally:
        for f in os.listdir(tmp):
            try:
                os.remove(os.path.join(tmp, f))
            except Exception:
                pass
        try:
            os.rmdir(tmp)
        except Exception:
            pass


def _dirty_files(git, path):
    code, out = _run(git, path, ["status", "--porcelain"])
    return [ln for ln in out.splitlines() if ln.strip()]


def push(path, repo, token, branch="main", message=""):
    """提交并上传。返回 (ok, 说明)"""
    git = find_git()
    if not git:
        return False, "没找到 git（便携版应该在软件目录下的 git\\cmd\\git.exe）"
    ok, msg = ensure_repo(git, path, repo, token, branch)
    if not ok:
        return False, msg
    _run(git, path, ["add", "-A"])
    _run(git, path, ["commit", "-m", message or
                     "同步 " + datetime.now().strftime("%Y-%m-%d %H:%M")])
    _run(git, path, ["branch", "-M", branch])

    def do(env):
        return _run(git, path, ["push", "-u", "origin", branch], timeout=900, env=env)

    code, out = _with_askpass(repo, token, do)
    if code == 0:
        return True, out
    if "rejected" in out or "non-fast-forward" in out:
        return False, ("远端有你本地没有的提交，被拒绝了。\n"
                       "请先点「⬇ 从 GitHub 拉取」把远端合并下来，再上传。\n\n" + out)
    return False, out


def pull(path, repo, token, branch="main"):
    """从 GitHub 拉取。本地有改动会先备份成 .patch。返回 (ok, 说明)"""
    git = find_git()
    if not git:
        return False, "没找到 git"
    ok, msg = ensure_repo(git, path, repo, token, branch)
    if not ok:
        return False, msg

    notes = []
    if _dirty_files(git, path):
        try:
            _, diff = _run(git, path, ["diff"])
            _, untracked = _run(git, path, ["ls-files", "--others", "--exclude-standard"])
            patch = os.path.join(path, "拉取前的本地改动_%s.patch"
                                 % datetime.now().strftime("%Y%m%d_%H%M%S"))
            with open(patch, "w", encoding="utf-8") as f:
                f.write(diff or "")
                if untracked:
                    f.write("\n# 未跟踪文件：\n" + untracked)
            notes.append("本地改动已备份：" + os.path.basename(patch))
        except Exception as e:
            notes.append("备份本地改动失败：" + str(e))

    def do(env):
        return _run(git, path, ["fetch", "origin", branch], timeout=900, env=env)

    code, out = _with_askpass(repo, token, do)
    if code != 0:
        return False, out
    code, out2 = _run(git, path, ["merge", "--ff-only", "origin/" + branch], timeout=300)
    if code != 0:
        # 对齐远端之前，先把当前 HEAD 存成一个本地分支，保证本地提交可找回
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        tag = "备份_" + stamp
        _run(git, path, ["branch", tag])
        code3, out3 = _run(git, path, ["reset", "--hard", "origin/" + branch], timeout=300)
        if code3 != 0:
            return False, out + "\n" + out2 + "\n" + out3
        notes.append("本地与远端分叉，已对齐到远端；"
                     "本地原状态存成了分支「%s」，需要时可切换回去。" % tag)
    return True, "\n".join(notes + [out2])
