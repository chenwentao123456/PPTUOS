param(
    [switch]$Gui,
    [switch]$Cli,
    [string]$Out = "",
    [switch]$Run
)
$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
if (-not $root) { $root = (Get-Location).Path }
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) { $csc = "C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe" }
if (-not (Test-Path $csc)) { throw "csc.exe not found (.NET Framework 4.x required)" }

if (-not (Test-Path (Join-Path $root "out"))) { New-Item -ItemType Directory -Path (Join-Path $root "out") | Out-Null }
if ($Out -eq "") {
    if ($Cli) { $Out = Join-Path $root "out\PPTUOS-cli.exe" }
    elseif ($Gui) { $Out = Join-Path $root "out\PPTUOS_gui.exe" }
    else { $Out = Join-Path $root "out\PPTUOS.exe" }
}

$src = New-Object System.Collections.ArrayList
[void]$src.Add((Join-Path $root "src\CoreApi.cs"))
[void]$src.Add((Join-Path $root "src\Cli.cs"))
# 版本信息（产品名/公司=发布者/版权/版本号）→ 写进 exe 的 Win32 版本资源。
$asmInfo = Join-Path $root "src\AssemblyInfo.cs"
if (Test-Path $asmInfo) { [void]$src.Add($asmInfo) }
if ($Cli) {
    # 控制台版：真实引擎 + 命令行入口，不链接任何窗口代码。
    [void]$src.Add((Join-Path $root "src\Engine.cs"))
    [void]$src.Add((Join-Path $root "src\CliEntry.cs"))
    $core = Join-Path $root "src\Core"
    if (Test-Path $core) {
        Get-ChildItem $core -Filter *.cs | Sort-Object Name | ForEach-Object { [void]$src.Add($_.FullName) }
    }
} else {
    if ($Gui) {
        [void]$src.Add((Join-Path $root "src\StubEngine.cs"))
        # GUI dev build 也编入 Core：CLI/GUI 直接用 OfficeCom 等辅助类
        $core = Join-Path $root "src\Core"
        if (Test-Path $core) {
            Get-ChildItem $core -Filter *.cs | Sort-Object Name | ForEach-Object { [void]$src.Add($_.FullName) }
        }
    } else {
        [void]$src.Add((Join-Path $root "src\Engine.cs"))
        $core = Join-Path $root "src\Core"
        if (Test-Path $core) {
            Get-ChildItem $core -Filter *.cs | Sort-Object Name | ForEach-Object { [void]$src.Add($_.FullName) }
        }
    }
    $guiDir = Join-Path $root "src\Gui"
    if (Test-Path $guiDir) {
        Get-ChildItem $guiDir -Filter *.cs | Sort-Object Name | ForEach-Object { [void]$src.Add($_.FullName) }
    }
}

$refs = @(
    "/r:System.dll", "/r:System.Core.dll", "/r:System.Windows.Forms.dll", "/r:System.Drawing.dll",
    "/r:System.IO.Compression.dll", "/r:System.IO.Compression.FileSystem.dll",
    "/r:System.Xml.dll", "/r:System.Xml.Linq.dll", "/r:Microsoft.CSharp.dll"
)

$args2 = New-Object System.Collections.ArrayList
[void]$args2.Add("/nologo")
[void]$args2.Add("/codepage:65001")
if ($Cli) { [void]$args2.Add("/target:exe") } else { [void]$args2.Add("/target:winexe") }
[void]$args2.Add("/platform:anycpu")
[void]$args2.Add("/optimize+")
[void]$args2.Add("/warn:4")
[void]$args2.Add("/out:`"$Out`"")
foreach ($r in $refs) { [void]$args2.Add($r) }

if (-not $Cli) {
    $ico = Join-Path $root "assets\app.ico"
    if (Test-Path $ico) { [void]$args2.Add("/win32icon:`"$ico`"") }
    $manifest = Join-Path $root "assets\app.manifest"
    if (Test-Path $manifest) { [void]$args2.Add("/win32manifest:`"$manifest`"") }
}

$assets = Join-Path $root "assets"
if (Test-Path $assets) {
    Get-ChildItem $assets -File | Where-Object { $_.Extension -in ".sh", ".json", ".txt" } | Sort-Object Name | ForEach-Object {
        [void]$args2.Add("/resource:`"$($_.FullName)`",assets.$($_.Name)")
    }
}

foreach ($s in $src) { [void]$args2.Add("`"$s`"") }

$kind = if ($Cli) { " (console CLI build)" } elseif ($Gui) { " (GUI dev build, stub engine)" } else { " (full build)" }
Write-Host ("Compiling " + $src.Count + " source files" + $kind)
$outText = & $csc @args2 2>&1
$code = $LASTEXITCODE
$outText | Where-Object { $_ -ne "" } | ForEach-Object { Write-Host $_ }
if ($code -ne 0) {
    Write-Host ("BUILD FAILED (exit " + $code + ")") -ForegroundColor Red
    exit 1
}
$warn = ($outText | Where-Object { $_ -match "warning" } | Measure-Object).Count
Write-Host ("BUILD OK -> " + $Out + "  (" + (Get-Item $Out).Length + " bytes, " + $warn + " warnings)") -ForegroundColor Green
if ($Run) { & $Out }
exit 0
