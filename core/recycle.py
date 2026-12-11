# -*- coding: utf-8 -*-
"""把文件夹删到 Windows 回收站（可还原），比直接 rmtree 安全。"""
import os
import shutil
import subprocess
import sys
import tempfile

_SCRIPT = r"""
param([Parameter(Mandatory=$true)][string]$Path)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
try {
    if (-not (Test-Path -LiteralPath $Path)) { [Console]::Out.Write("NOEXIST"); exit }
    Add-Type -AssemblyName Microsoft.VisualBasic | Out-Null
    if (Test-Path -LiteralPath $Path -PathType Container) {
        [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory(
            $Path,
            [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
            [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin)
    } else {
        [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile(
            $Path,
            [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
            [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin)
    }
    [Console]::Out.Write("OK")
} catch {
    [Console]::Out.Write("ERR:" + $_.Exception.Message)
}
"""


def _ps_exe():
    for name in ("powershell.exe", "pwsh.exe"):
        found = shutil.which(name)
        if found:
            return found
    return None


def send_to_recycle_bin(path):
    """返回 (ok, 说明)。成功=已进回收站。"""
    if not os.path.exists(path):
        return False, "文件夹不存在"
    ps = _ps_exe()
    if not ps:
        return False, "找不到 PowerShell"
    d = os.path.join(tempfile.gettempdir(), "shuiwu_recycle")
    os.makedirs(d, exist_ok=True)
    script = os.path.join(d, "recycle.ps1")
    try:
        with open(script, "w", encoding="utf-8-sig", newline="\r\n") as f:
            f.write(_SCRIPT)
    except Exception as e:
        return False, f"写临时脚本失败：{e}"
    cmd = [ps, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
           "-File", script, "-Path", os.path.abspath(path)]
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000) if sys.platform == "win32" else 0
    try:
        r = subprocess.run(cmd, capture_output=True, timeout=120, creationflags=flags)
    except subprocess.TimeoutExpired:
        return False, "删除超时"
    except Exception as e:
        return False, str(e)
    out = (r.stdout or b"").decode("utf-8", errors="replace").strip()
    if out == "OK":
        return True, "已移入回收站"
    if out == "NOEXIST":
        return False, "文件夹不存在"
    return False, (out[4:] if out.startswith("ERR:") else out) or "未知错误"


def folder_stats(path):
    """返回 (文件数, 字节数)"""
    n, total = 0, 0
    for root, _, files in os.walk(path):
        for fn in files:
            n += 1
            try:
                total += os.path.getsize(os.path.join(root, fn))
            except OSError:
                pass
    return n, total
