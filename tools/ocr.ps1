param(
    [Parameter(Mandatory=$true)][string]$Path,
    [string]$Lang = ""
)

# 用 Windows 自带的 OCR 引擎识别图片，输出 JSON:
#   { "ok": true, "lang": "zh-Hans-CN", "lines": [ "第1行", ... ],
#     "words": [ {"t":"文字","x":0,"y":0,"w":0,"h":0}, ... ] }
# 失败时 { "ok": false, "error": "..." }

$ErrorActionPreference = 'Stop'
$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

function Emit($obj) {
    $json = $obj | ConvertTo-Json -Depth 6 -Compress
    [Console]::Out.Write($json)
}

try {
    if (-not (Test-Path -LiteralPath $Path)) { Emit @{ ok = $false; error = "文件不存在" }; exit }

    Add-Type -AssemblyName System.Runtime.WindowsRuntime | Out-Null
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType=WindowsRuntime]
    $null = [Windows.Storage.StorageFile, Windows.Foundation, ContentType=WindowsRuntime]

    $asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
        $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
    if (-not $asTask) { Emit @{ ok = $false; error = "当前系统不支持 WinRT 异步调用" }; exit }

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
    if (-not $engine) {
        $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
    }
    if (-not $engine) {
        Emit @{ ok = $false; error = "系统没有装中文 OCR 语言包（可用：设置 → 时间和语言 → 语言 → 添加中文）" }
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
            [void]$words.Add(@{
                t = $word.Text
                x = [int]$r.X
                y = [int]$r.Y
                w = [int]$r.Width
                h = [int]$r.Height
            })
        }
    }

    Emit @{
        ok = $true
        lang = $engine.RecognizerLanguage.LanguageTag
        lines = @($lines)
        words = @($words)
    }
} catch {
    Emit @{ ok = $false; error = $_.Exception.Message }
}
