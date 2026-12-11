# -*- coding: utf-8 -*-
"""OCR：调用 Windows 自带的识别引擎（Windows.Media.Ocr），不需要额外装什么。

做法是用一段内嵌的 PowerShell 脚本，把图片丢给系统 OCR，拿回“每行文字 +
每个词的坐标”，再用坐标把表格还原成行列。
"""
import json
import os
import subprocess
import sys
import tempfile

PS_SCRIPT = r"""
param([Parameter(Mandatory=$true)][string]$Path, [string]$Lang = "")
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
function Emit($obj) { [Console]::Out.Write(($obj | ConvertTo-Json -Depth 6 -Compress)) }
try {
    if (-not (Test-Path -LiteralPath $Path)) { Emit @{ ok = $false; error = "文件不存在" }; exit }
    Add-Type -AssemblyName System.Runtime.WindowsRuntime | Out-Null
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType=WindowsRuntime]
    $null = [Windows.Storage.StorageFile, Windows.Foundation, ContentType=WindowsRuntime]
    $asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
        $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
    if (-not $asTask) { Emit @{ ok = $false; error = "系统不支持 WinRT 异步调用" }; exit }
    function Await($op, $type) {
        $t = $asTask.MakeGenericMethod($type).Invoke($null, @($op))
        $t.Wait(-1) | Out-Null
        $t.Result
    }
    $engine = $null
    if ($Lang) {
        try {
            $language = New-Object Windows.Globalization.Language($Lang)
            $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($language)
        } catch { $engine = $null }
    }
    if (-not $engine) { $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages() }
    if (-not $engine) {
        Emit @{ ok = $false; error = "系统没有可用的 OCR 语言（请在 设置-时间和语言-语言 里安装中文）" }
        exit
    }
    $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
    $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
    $lines = New-Object System.Collections.ArrayList
    $words = New-Object System.Collections.ArrayList
    foreach ($line in $result.Lines) {
        [void]$lines.Add($line.Text)
        foreach ($word in $line.Words) {
            $r = $word.BoundingRect
            [void]$words.Add(@{ t = $word.Text; x = [int]$r.X; y = [int]$r.Y; w = [int]$r.Width; h = [int]$r.Height })
        }
    }
    Emit @{ ok = $true; lang = $engine.RecognizerLanguage.LanguageTag; lines = @($lines); words = @($words) }
} catch {
    Emit @{ ok = $false; error = $_.Exception.Message }
}
"""

_SCRIPT_PATH = None


def _script_path():
    global _SCRIPT_PATH
    if _SCRIPT_PATH and os.path.exists(_SCRIPT_PATH):
        return _SCRIPT_PATH
    d = os.path.join(tempfile.gettempdir(), "shuiwu_ocr")
    os.makedirs(d, exist_ok=True)
    p = os.path.join(d, "ocr.ps1")
    # PowerShell 5.1 认 BOM，必须用 utf-8-sig 写
    with open(p, "w", encoding="utf-8-sig", newline="\r\n") as f:
        f.write(PS_SCRIPT)
    _SCRIPT_PATH = p
    return p


def _ps_exe():
    for name in ("powershell.exe", "pwsh.exe"):
        try:
            import shutil
            found = shutil.which(name)
            if found:
                return found
        except Exception:
            pass
    return None


def available():
    return _ps_exe() is not None


def ocr_image(path, timeout=150):
    """识别一张图片。返回 {ok, lines, words, error}"""
    ps = _ps_exe()
    if not ps:
        return {"ok": False, "error": "找不到 PowerShell，无法调用系统 OCR", "lines": [], "words": []}
    cmd = [ps, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
           "-File", _script_path(), "-Path", os.path.abspath(path)]
    flags = 0
    if sys.platform == "win32":
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
    try:
        r = subprocess.run(cmd, capture_output=True, timeout=timeout, creationflags=flags)
    except subprocess.TimeoutExpired:
        return {"ok": False, "error": "识别超时", "lines": [], "words": []}
    out = (r.stdout or b"").decode("utf-8", errors="replace").strip()
    if not out:
        err = (r.stderr or b"").decode("utf-8", errors="replace").strip()
        return {"ok": False, "error": "OCR 没返回结果：" + err[:200], "lines": [], "words": []}
    start = out.find("{")
    try:
        data = json.loads(out[start:])
    except Exception:
        return {"ok": False, "error": "OCR 返回格式异常", "lines": [], "words": []}
    data.setdefault("lines", [])
    data.setdefault("words", [])
    return data


# --------------------------------------------------------------------------
# 图片预处理：太小的放大，识别准很多
# --------------------------------------------------------------------------
def prepare_image(path, min_width=1600, max_side=4000):
    """返回适合 OCR 的图片路径（必要时放大）。失败就返回原路径。"""
    try:
        from PIL import Image
    except ImportError:
        return path
    try:
        im = Image.open(path)
        w, h = im.size
        if w >= min_width and max(w, h) <= max_side:
            return path
        scale = min(min_width / max(w, 1), max_side / max(w, h, 1))
        if scale <= 1:
            return path
        im2 = im.convert("RGB").resize((int(w * scale), int(h * scale)), Image.LANCZOS)
        d = os.path.join(tempfile.gettempdir(), "shuiwu_ocr")
        os.makedirs(d, exist_ok=True)
        out = os.path.join(d, "big_" + os.path.basename(path).rsplit(".", 1)[0] + ".png")
        im2.save(out)
        return out
    except Exception:
        return path


# --------------------------------------------------------------------------
# 用词坐标把表格还原成行列
# --------------------------------------------------------------------------
def words_to_lines(words, y_tol_ratio=0.6):
    """按纵坐标分行，行内按横坐标排序。返回 [[word,...], ...]"""
    if not words:
        return []
    hs = [max(1, int(wd.get("h") or 10)) for wd in words]
    y_tol = max(6, int(sum(hs) / len(hs) * y_tol_ratio))
    items = sorted(words, key=lambda wd: (wd.get("y", 0), wd.get("x", 0)))
    lines, cur, cur_y = [], [], None
    for wd in items:
        y = wd.get("y", 0)
        if cur_y is None or abs(y - cur_y) <= y_tol:
            cur.append(wd)
            cur_y = y if cur_y is None else (cur_y + y) / 2
        else:
            lines.append(cur)
            cur, cur_y = [wd], y
    if cur:
        lines.append(cur)
    for ln in lines:
        ln.sort(key=lambda wd: wd.get("x", 0))
    return lines


def lines_to_text(lines, joiner=""):
    return "\n".join(joiner.join(wd.get("t", "") for wd in ln) for ln in lines)


def _group_header_columns(header):
    """表头常被识别成一个个单字，按间距把属于同一列的字合起来。"""
    if not header:
        return []
    ws = [max(1, int(wd.get("w") or 10)) for wd in header]
    ws_sorted = sorted(ws)
    char_w = ws_sorted[len(ws_sorted) // 2]
    thr = max(6, char_w * 0.8)

    groups = [[header[0]]]
    for wd in header[1:]:
        prev = groups[-1][-1]
        gap = wd.get("x", 0) - (prev.get("x", 0) + prev.get("w", 0))
        if gap <= thr:
            groups[-1].append(wd)
        else:
            groups.append([wd])
    return groups


def _group_center(g):
    x0 = min(w.get("x", 0) for w in g)
    x1 = max(w.get("x", 0) + w.get("w", 0) for w in g)
    return (x0 + x1) / 2


def reconstruct_table(words, min_cols=3, max_cols=14):
    """把 OCR 的词按坐标还原成二维表格（首行当表头）。"""
    lines = words_to_lines(words)
    if len(lines) < 2:
        return []

    header_idx = None
    for i, ln in enumerate(lines[:8]):
        txt = "".join(wd.get("t", "") for wd in ln)
        hits = sum(1 for k in ("序号", "名称", "材料", "单位", "数量", "单价", "金额",
                               "规格", "型号", "备注", "项目", "类别") if k in txt)
        if hits >= 2:
            header_idx = i
            break
    if header_idx is None:
        return []

    groups = _group_header_columns(lines[header_idx])
    if not (min_cols <= len(groups) <= max_cols):
        return []
    centers = [_group_center(g) for g in groups]
    ncols = len(groups)

    def col_of(wd):
        cx = wd.get("x", 0) + wd.get("w", 0) / 2
        best, bestd = 0, None
        for i, c in enumerate(centers):
            d = abs(cx - c)
            if bestd is None or d < bestd:
                best, bestd = i, d
        return best

    def row_cells(ln):
        cells = [""] * ncols
        for wd in ln:
            cells[col_of(wd)] += wd.get("t", "")
        return cells

    rows = [["".join(wd.get("t", "") for wd in g) for g in groups]]
    for ln in lines[header_idx + 1:]:
        rows.append(row_cells(ln))

    cleaned = [r for r in rows if any(c.strip() for c in r)]
    return cleaned if len(cleaned) >= 2 else []

def ocr_image_auto(path, min_words=20):
    """扫描件可能是横着/倒着存的，自动转正后再认。"""
    d = ocr_image(path)
    if len(d.get("words") or []) >= min_words:
        return d
    try:
        from PIL import Image
        base = Image.open(path).convert("RGB")
    except Exception:
        return d
    best = d
    for rot in (90, 270, 180):
        tmp = ""
        try:
            tmp = path + ".rot%d.png" % rot
            base.rotate(-rot, expand=True).save(tmp)
            d2 = ocr_image(tmp)
            if len(d2.get("words") or []) > len(best.get("words") or []):
                d2["rotated"] = rot
                best = d2
        except Exception:
            pass
        finally:
            if tmp:
                try:
                    os.remove(tmp)
                except Exception:
                    pass
    return best