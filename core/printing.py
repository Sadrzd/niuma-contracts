# -*- coding: utf-8 -*-
"""批量打印：Word / Excel / PDF，按指定份数。"""
import json
import os
import subprocess
import tempfile

CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)

PS = r'''
param([string]$JobsFile)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = 'Continue'
$jobs = Get-Content -LiteralPath $JobsFile -Raw -Encoding UTF8 | ConvertFrom-Json
$word = $null
$excel = $null
$out = @()
foreach ($j in $jobs) {
    $p = $j.path
    $n = [int]$j.copies
    $ok = $false
    $err = ''
    try {
        if ($p -match '\.docx?$') {
            if (-not $word) {
                $word = New-Object -ComObject Word.Application
                $word.Visible = $false
                $word.DisplayAlerts = 0
            }
            $doc = $word.Documents.Open($p, $false, $true)
            for ($i = 0; $i -lt $n; $i++) { $doc.PrintOut() }
            $doc.Close($false)
            $ok = $true
        }
        elseif ($p -match '\.xlsx?$') {
            if (-not $excel) {
                $excel = New-Object -ComObject Excel.Application
                $excel.Visible = $false
                $excel.DisplayAlerts = $false
            }
            $wb = $excel.Workbooks.Open($p, 0, $true)
            # 一个工作簿里可能有好几张表：全部打印，每张都竖向、所有列压在一页宽
            # 必须先激活该表再改 PageSetup，否则部分版本（含 WPS）会改到别处去
            $setup_err = ""
            foreach ($ws in $wb.Worksheets) {
                try {
                    $ws.Activate()
                    $ws.PageSetup.Orientation = 1   # 1=竖向 2=横向
                    $ws.PageSetup.Zoom = $false
                    $ws.PageSetup.FitToPagesWide = 1
                    $ws.PageSetup.FitToPagesTall = $false
                    # 打印区域按“真正有内容的范围”定，不用 UsedRange：
                    # 原表删过照片会留下很宽的空列，UsedRange 把它们算进去，
                    # 竖向打印时装不下，左右两侧就被裁掉
                    $lastRow = $ws.Cells.Find("*", [Type]::Missing, [Type]::Missing,
                        [Type]::Missing, 1, 2).Row
                    $lastCol = $ws.Cells.Find("*", [Type]::Missing, [Type]::Missing,
                        [Type]::Missing, 2, 2).Column
                    $ws.PageSetup.PrintArea = $ws.Range($ws.Cells(1, 1),
                        $ws.Cells($lastRow, $lastCol)).Address()
                } catch { $setup_err += ($ws.Name + ":" + $_.Exception.Message + "; ") }
                for ($i = 0; $i -lt $n; $i++) { $ws.PrintOut() }
            }
            if ($setup_err -ne "") { throw ("页面设置失败 " + $setup_err) }
            $wb.Close($false)
            $ok = $true
        }
        elseif ($p -match '\.pdf$') {
            for ($i = 0; $i -lt $n; $i++) { Start-Process -FilePath $p -Verb Print -Wait }
            $ok = $true
        }
        else {
            $err = '不支持的类型'
        }
    }
    catch {
        $err = $_.Exception.Message
    }
    $out += [pscustomobject]@{ path = $p; ok = $ok; err = $err }
}
if ($word) { try { $word.Quit() } catch {} }
if ($excel) { try { $excel.Quit() } catch {} }
$out | ConvertTo-Json -Compress
'''


def print_files(jobs, timeout=1800):
    """jobs = [(路径, 份数), ...]；返回 (成功数, [(路径, 错误), ...])"""
    jobs = [(os.path.abspath(p), int(n)) for p, n in jobs if os.path.exists(p) and n > 0]
    if not jobs:
        return 0, []
    tmp = tempfile.mkdtemp(prefix="nmprint_")
    jf = os.path.join(tmp, "jobs.json")
    ps1 = os.path.join(tmp, "print.ps1")
    with open(jf, "w", encoding="utf-8") as f:
        json.dump([{"path": p, "copies": n} for p, n in jobs], f, ensure_ascii=False)
    with open(ps1, "w", encoding="utf-8-sig", newline="\r\n") as f:
        f.write(PS)
    try:
        r = subprocess.run(
            ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
             "-File", ps1, "-JobsFile", jf],
            capture_output=True, text=True, timeout=timeout,
            creationflags=CREATE_NO_WINDOW, encoding="utf-8", errors="replace")
        txt = (r.stdout or "").strip().splitlines()
        data = []
        for line in txt:
            line = line.strip()
            if line.startswith("[") or line.startswith("{"):
                try:
                    data = json.loads(line)
                except Exception:
                    pass
        if isinstance(data, dict):
            data = [data]
        ok = sum(1 for d in data if d.get("ok"))
        bad = [(d.get("path"), d.get("err") or "") for d in data if not d.get("ok")]
        if not data:
            return 0, [(p, (r.stderr or "打印脚本没有返回结果")[:200]) for p, _ in jobs]
        return ok, bad
    except subprocess.TimeoutExpired:
        return 0, [(p, "打印超时") for p, _ in jobs]
    except Exception as e:
        return 0, [(p, str(e)) for p, _ in jobs]
    finally:
        for f2 in (jf, ps1):
            try:
                os.remove(f2)
            except Exception:
                pass
        try:
            os.rmdir(tmp)
        except Exception:
            pass
