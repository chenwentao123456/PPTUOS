<#
.SYNOPSIS
    用本机 Microsoft PowerPoint（COM）把 PPTX 逐页导出成 PNG，供 test/verify.py 计算 MAD 差异。

.DESCRIPTION
    输出（stdout）每页一行：
        RENDER<TAB>页码(从1开始)<TAB>PNG绝对路径
    结束一行：
        SUMMARY<TAB>成功页数<TAB>总页数<TAB>渲染宿主
    失败（无法启动 PowerPoint / 打不开文件）时退出码 2，并在 stderr 给出中文原因；
    qa.ps1 / verify.py 会把这种情况当作「本机无 COM，跳过像素对比」处理。

    注意：PowerPoint 不允许 Application.Visible 设为 False（会抛 COMException），
    必须 Visible = msoTrue(-1)；打开演示文稿时用 WithWindow=$false 避免弹窗。
    无论成功失败都会 Quit 并 ReleaseComObject，避免残留 POWERPNT.EXE 进程。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File test\render_pptx.ps1 -Pptx test\samples\sample_basic.pptx -OutDir $env:TEMP\pptuos_render -Width 1600 -Height 900
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [Parameter(Mandatory = $true)][string]$OutDir,
    [int]$Width = 1600,
    [int]$Height = 900,
    [int]$MaxPages = 0,
    [int]$TimeoutSeconds = 240
)

$ErrorActionPreference = 'Stop'

function Fail([string]$msg, [int]$code = 2) {
    [Console]::Error.WriteLine("RENDER-FAIL`t$msg")
    exit $code
}

if (-not (Test-Path -LiteralPath $Pptx)) { Fail "找不到文件：$Pptx" }
$Pptx = (Resolve-Path -LiteralPath $Pptx).Path
if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Force -Path $OutDir | Out-Null }
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path

$ppt = $null
$pres = $null
$hostName = 'Microsoft PowerPoint'
try {
    try {
        $ppt = New-Object -ComObject PowerPoint.Application
    } catch {
        Fail ("无法启动 Microsoft PowerPoint（COM 不可用）：" + $_.Exception.Message)
    }
    try { $ppt.Visible = -1 } catch { }   # msoTrue；设 False 会抛异常
    try { $ppt.DisplayAlerts = 1 } catch { } # ppAlertsNone，尽量不弹对话框

    try {
        # Open(FileName, ReadOnly, Untitled, WithWindow)
        $pres = $ppt.Presentations.Open($Pptx, $true, $true, $false)
    } catch {
        Fail ("PowerPoint 打不开该文件：" + $_.Exception.Message)
    }

    $total = [int]$pres.Slides.Count
    $limit = $total
    if ($MaxPages -gt 0 -and $MaxPages -lt $total) { $limit = $MaxPages }

    $done = 0
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    for ($i = 1; $i -le $limit; $i++) {
        if ($sw.Elapsed.TotalSeconds -gt $TimeoutSeconds) { Fail "渲染超时（${TimeoutSeconds}s），已渲染 $done 页" 3 }
        $out = Join-Path $OutDir ("page{0:D3}.png" -f $i)
        if (Test-Path -LiteralPath $out) { Remove-Item -LiteralPath $out -Force }
        try {
            $pres.Slides.Item($i).Export($out, "PNG", $Width, $Height)
        } catch {
            Fail ("导出第 $i 页失败：" + $_.Exception.Message)
        }
        if (-not (Test-Path -LiteralPath $out)) { Fail "第 $i 页导出后文件不存在：$out" }
        $done++
        Write-Output ("RENDER`t{0}`t{1}" -f $i, $out)
    }
    Write-Output ("SUMMARY`t{0}`t{1}`t{2}" -f $done, $total, $hostName)
} finally {
    if ($pres -ne $null) {
        try { $pres.Close() } catch { }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch { }
        $pres = $null
    }
    if ($ppt -ne $null) {
        try { $ppt.Quit() } catch { }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) } catch { }
        $ppt = $null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
exit 0
