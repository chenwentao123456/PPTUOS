<#
.SYNOPSIS
    PPTUOS 自动验证：对 test\samples 下的样本逐个跑 4 种模式，再用 verify.py 校验产物，生成 test\report.md。

.DESCRIPTION
    调用 out\PPTUOS-cli.exe --cli 处理每个样本的每种模式（diagnose / flatten / remap / fontpack），
    收集 stdout/stderr 与退出码，然后对每个产物运行 test\verify.py 做结构校验（flatten 还会用
    PowerPoint COM 渲染两份 PNG 算 MAD），最后汇总成 Markdown 报告。

    注意：
      * 需要 Windows PowerShell 5.1（本脚本带 UTF-8 BOM，中文才能在 5.1 下正确解析）。
      * PowerPoint COM 会弹出/隐藏运行 PowerPoint 窗口，属正常；脚本结束时引擎和 verify.py 都会退出。
      * 产物写入 -Out 目录；默认每次运行前清空，加 -KeepOut 可保留旧产物。
      * 找不到 exe 时打印中文提示并 exit 2；有任意一项 FAIL 时 exit 1。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File test\qa.ps1
    powershell -ExecutionPolicy Bypass -File test\qa.ps1 -Exe out\PPTUOS-cli.exe -MadPages 0
    powershell -ExecutionPolicy Bypass -File test\qa.ps1 -Only sample_basic -Modes diagnose,remap -SkipCom
#>
[CmdletBinding()]
param(
    [string]$Exe = "",
    [string]$Samples = "",
    [string]$Out = "",
    [string]$Report = "",
    [string]$Python = "",
    [string[]]$Modes = @("diagnose", "flatten", "remap", "fontpack"),
    [string]$Only = "",
    [int]$MadPages = 4,
    [int]$FlattenRetry = 1,
    [switch]$SkipCom,
    [switch]$KeepOut
)

$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }

# powershell -File 传参时数组会变成 "diagnose,remap" 这样的字符串，这里统一拆分
$Modes = @($Modes | ForEach-Object { $_ -split "," } | ForEach-Object { $_.Trim() } | Where-Object { $_ })

# ------------------------------------------------------------------ 路径与环境
$TestDir = $PSScriptRoot
$Root = Split-Path -Parent $TestDir
if (-not $Exe) { $Exe = Join-Path $Root "out\PPTUOS-cli.exe" }
if (-not $Samples) { $Samples = Join-Path $TestDir "samples" }
if (-not $Out) { $Out = Join-Path $TestDir "out" }
if (-not $Report) { $Report = Join-Path $TestDir "report.md" }
if (-not $Python) {
    $Python = "C:\Users\tian1\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
}
$Exe = (Resolve-Path -LiteralPath $Exe -ErrorAction SilentlyContinue) | ForEach-Object { $_.Path }
if (-not $Exe) { $Exe = Join-Path $Root "out\PPTUOS-cli.exe" }
$VerifyPy = Join-Path $TestDir "verify.py"

function Fail-Exit2([string]$msg) {
    Write-Host ""
    Write-Host "[PPTUOS QA] $msg" -ForegroundColor Red
    Write-Host "[PPTUOS QA] 请先按 docs\README.md 的「构建」一节编译出 out\PPTUOS-cli.exe 再运行本脚本。" -ForegroundColor Yellow
    Write-Host ""
    exit 2
}

if (-not (Test-Path -LiteralPath $Exe -PathType Leaf)) {
    Fail-Exit2 "找不到被测程序：$Exe（可用 -Exe 指定路径，例如 -Exe .\out\PPTUOS-cli.exe）"
}
if (-not (Test-Path -LiteralPath $VerifyPy -PathType Leaf)) {
    Fail-Exit2 "找不到校验脚本：$VerifyPy"
}
if (-not (Test-Path -LiteralPath $Python -PathType Leaf)) {
    Write-Host "[PPTUOS QA] 找不到 Python：$Python（可用 -Python 指定）" -ForegroundColor Red
    Write-Host "[PPTUOS QA] 需要 3.8+ 且装有 python-pptx、Pillow、lxml、numpy。" -ForegroundColor Yellow
    exit 2
}
if (-not (Test-Path -LiteralPath $Samples -PathType Container)) {
    Fail-Exit2 "找不到样本目录：$Samples（可在项目根目录运行 python test\make_sample.py 生成）"
}
$sampleFiles = @(Get-ChildItem -LiteralPath $Samples -Filter *.pptx -File | Sort-Object Name)
if ($sampleFiles.Count -eq 0) {
    Fail-Exit2 "样本目录里没有 .pptx：$Samples（可运行 python test\make_sample.py 生成）"
}

$ChineseModes = @{ diagnose = "诊断"; flatten = "排版固化"; remap = "字体映射"; fontpack = "字体随行包" }
foreach ($m in $Modes) {
    if (-not $ChineseModes.ContainsKey($m)) {
        Write-Host "[PPTUOS QA] 未知模式 '$m'，可选：diagnose、flatten、remap、fontpack" -ForegroundColor Red
        exit 2
    }
}
if ($Only) {
    $sampleFiles = @($sampleFiles | Where-Object { $_.Name -like "*$Only*" })
    if ($sampleFiles.Count -eq 0) { Fail-Exit2 "按 -Only '$Only' 过滤后没有样本" }
}

# ------------------------------------------------------------------ 输出目录
$OutFull = $Out
if (-not [System.IO.Path]::IsPathRooted($OutFull)) { $OutFull = Join-Path $Root $OutFull }
if ((Test-Path -LiteralPath $OutFull) -and -not $KeepOut) {
    Remove-Item -LiteralPath $OutFull -Recurse -Force
}
New-Item -ItemType Directory -Force -Path $OutFull | Out-Null
$LogDir = Join-Path $OutFull "_logs"
New-Item -ItemType Directory -Force -Path $LogDir | Out-Null
if (-not [System.IO.Path]::IsPathRooted($Report)) { $Report = Join-Path $Root $Report }

# ------------------------------------------------------------------ 小工具
function Quote-Arg([string]$a) {
    if ($null -eq $a) { return '""' }
    if ($a -eq "") { return '""' }
    if ($a -match '[\s"]') { return '"' + ($a -replace '"', '\"') + '"' }
    return $a
}

function Convert-BytesToText([byte[]]$bytes) {
    if ($null -eq $bytes -or $bytes.Length -eq 0) { return "" }
    # 先按严格 UTF-8 解，失败再按 GBK(936)，最后退回系统默认
    $utf8 = New-Object System.Text.UTF8Encoding($false, $true)
    try { return $utf8.GetString($bytes) } catch { }
    try { return [System.Text.Encoding]::GetEncoding(936).GetString($bytes) } catch { }
    try { return [System.Text.Encoding]::Default.GetString($bytes) } catch { }
    return ""
}

function Read-RawText([string]$path) {
    if (-not (Test-Path -LiteralPath $path)) { return "" }
    $bytes = [System.IO.File]::ReadAllBytes($path)
    return (Convert-BytesToText $bytes)
}

# 运行外部程序，stdout/stderr 原始字节写入文件后再自行解码（避免 PS 5.1 管道编码问题）
function Invoke-Captured([string]$FilePath, [string[]]$Arguments, [string]$StdOutPath, [string]$StdErrPath) {
    if (Test-Path -LiteralPath $StdOutPath) { Remove-Item -LiteralPath $StdOutPath -Force }
    if (Test-Path -LiteralPath $StdErrPath) { Remove-Item -LiteralPath $StdErrPath -Force }
    $argString = (($Arguments | ForEach-Object { Quote-Arg $_ }) -join " ")
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $p = Start-Process -FilePath $FilePath -ArgumentList $argString -NoNewWindow -Wait -PassThru `
        -RedirectStandardOutput $StdOutPath -RedirectStandardError $StdErrPath
    $sw.Stop()
    return [PSCustomObject]@{
        ExitCode = $p.ExitCode
        StdOut   = (Read-RawText $StdOutPath)
        StdErr   = (Read-RawText $StdErrPath)
        ElapsedMs = [int]$sw.ElapsedMilliseconds
    }
}

# CLI 成功判据：退出码 0 且 stdout 里有 "RESULT\tok"
function Test-CliOk([object]$r) {
    if ($null -eq $r) { return $false }
    return ($r.ExitCode -eq 0 -and $r.StdOut -match "RESULT`tok")
}

# PowerPoint COM 的瞬时故障（残留实例 / Quit 未完成 / RPC 中断），值得重试一次
function Test-ComTransient([string]$text) {
    if (-not $text) { return $false }
    return ($text -match "800706BA|800706b5|80080005|RPC 服务器不可用|RPC_E_|Server execution failed|interface is unknown")
}

function Get-RelPath([string]$path) {
    if (-not $path) { return "" }
    $p = $path
    try { $p = (Resolve-Path -LiteralPath $path -ErrorAction Stop).Path } catch { }
    if ($p.StartsWith($Root, [StringComparison]::OrdinalIgnoreCase)) {
        return $p.Substring($Root.Length).TrimStart('\', '/')
    }
    return $p
}

function Read-JsonSafe([string]$path) {    if (-not (Test-Path -LiteralPath $path)) { return $null }
    try {
        $raw = Read-RawText $path
        return ($raw | ConvertFrom-Json)
    } catch {
        return $null
    }
}

function Format-Size([long]$bytes) {
    if ($bytes -ge 1048576) { return ("{0:N2} MB" -f ($bytes / 1048576.0)) }
    if ($bytes -ge 1024) { return ("{0:N1} KB" -f ($bytes / 1024.0)) }
    return ("$bytes 字节")
}

# 产物大小：字体包是目录，pptx/html 是文件
function Get-PathSizeText([string]$path) {
    if (-not $path -or -not (Test-Path -LiteralPath $path)) { return "" }
    $item = Get-Item -LiteralPath $path
    if ($item.PSIsContainer) {
        $sum = 0L
        $count = 0
        foreach ($f in @(Get-ChildItem -LiteralPath $path -Recurse -File -ErrorAction SilentlyContinue)) {
            $sum += $f.Length
            $count++
        }
        return ("{0}（{1} 个文件）" -f (Format-Size $sum), $count)
    }
    return (Format-Size $item.Length)
}

# 清理无主窗口的残留 POWERPNT（上一次 COM 自动化 Quit 未完成），否则新建实例会报
# 800706b5 The interface is unknown / 80080005 Server execution failed。
function Clear-StalePowerPoint() {
    $stale = @(Get-Process POWERPNT -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq 0 })
    if ($stale.Count -eq 0) { return 0 }
    foreach ($p in $stale) {
        try { Stop-Process -Id $p.Id -Force -ErrorAction Stop } catch { }
    }
    Start-Sleep -Seconds 1
    return $stale.Count
}

function Format-Detail([object]$obj, [int]$max) {
    if ($null -eq $obj) { return @() }
    $items = @()
    foreach ($c in @($obj.checks)) {
        if ($c.level -eq "FAIL" -or $c.level -eq "WARN") {
            $line = "$($c.name)"
            if ($c.detail) { $line += "：" + $c.detail }
            $items += $line
            if ($items.Count -ge $max) { break }
        }
    }
    return $items
}

# ------------------------------------------------------------------ 环境信息
$env:PYTHONIOENCODING = "utf-8"
$PowerShellVersion = $PSVersionTable.PSVersion.ToString()
$ExeSize = (Get-Item -LiteralPath $Exe).Length
$ExeTime = (Get-Item -LiteralPath $Exe).LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss")

# 读一下 python 版本，报告里记录
try {
    $pyOut = & $Python --version 2>&1 | Out-String
    $PythonVersion = ($pyOut -replace "`r?`n", " ").Trim()
} catch {
    $PythonVersion = "未知"
}

Write-Host ""
Write-Host "==== PPTUOS 自动验证 ====" -ForegroundColor Cyan
Write-Host "  被测程序：$Exe"
Write-Host "  样本目录：$Samples（$($sampleFiles.Count) 个）"
Write-Host "  输出目录：$OutFull"
Write-Host "  报告文件：$Report"
Write-Host "  模式：$($Modes -join ', ')"

# assets 下的 UOS 脚本只读语法检查（不修改别人的脚本）
$bashCheck = @()
$bashExe = $null
foreach ($cand in @($env:PPTUOS_BASH, "C:\msys64\usr\bin\bash.exe", "C:\Program Files\Git\bin\bash.exe")) {
    if ($cand -and (Test-Path -LiteralPath $cand -PathType Leaf)) { $bashExe = $cand; break }
}
if (-not $bashExe) { $bashExe = (Get-Command bash.exe -ErrorAction SilentlyContinue | Select-Object -First 1).Source }
$assetsDir = Join-Path $Root "assets"
if ($bashExe -and (Test-Path -LiteralPath $assetsDir)) {
    foreach ($sh in @(Get-ChildItem -LiteralPath $assetsDir -Filter *.sh -File | Sort-Object Name)) {
        $msys = ""
        try {
            $full = $sh.FullName -replace "\\", "/"
            if ($full -match "^([A-Za-z]):/(.*)$") { $msys = "/" + $matches[1].ToLower() + "/" + $matches[2] } else { $msys = $full }
            $check = & $bashExe -n $msys 2>&1 | Out-String
            $code = $LASTEXITCODE
            $bashCheck += [PSCustomObject]@{
                File = ("assets\" + $sh.Name); Result = $(if ($code -eq 0) { "PASS" } else { "FAIL" });
                Detail = ($check -replace "`r?`n", " ").Trim()
            }
        } catch {
            $bashCheck += [PSCustomObject]@{ File = ("assets\" + $sh.Name); Result = "SKIP"; Detail = "bash 无法执行：$_" }
        }
    }
}

# ------------------------------------------------------------------ 主流程
$rows = New-Object System.Collections.Generic.List[object]
$details = New-Object System.Collections.Generic.List[object]
$staleCleanups = 0
if (-not $SkipCom) {
    $n = Clear-StalePowerPoint
    if ($n -gt 0) {
        $staleCleanups += $n
        Write-Host "  已清理 $n 个残留的自动化 PowerPoint 进程（避免 COM 800706b5/80080005）" -ForegroundColor Yellow
    }
}
$startAll = [System.Diagnostics.Stopwatch]::StartNew()

foreach ($sample in $sampleFiles) {
    $sampleName = $sample.Name
    $samplePath = $sample.FullName
    Write-Host ""
    Write-Host "---- $sampleName ----" -ForegroundColor Cyan
    foreach ($mode in $Modes) {
        $modeCn = $ChineseModes[$mode]
        $modeOut = Join-Path $OutFull $mode
        New-Item -ItemType Directory -Force -Path $modeOut | Out-Null
        $tag = "$mode_$($sample.BaseName)"
        $stdoutPath = Join-Path $LogDir "$tag.stdout.txt"
        $stderrPath = Join-Path $LogDir "$tag.stderr.txt"
        Write-Host ("  [{0}] {1} ..." -f $modeCn, $sampleName) -NoNewline

        # 排版固化要开 PowerPoint；先清掉上一次遗留的无窗口实例，减少 COM 抖动
        if (-not $SkipCom -and $mode -eq "flatten") {
            $n = Clear-StalePowerPoint
            if ($n -gt 0) { $staleCleanups += $n }
        }
        $cliArgs = @("--cli", "--mode", $mode, "--out", $modeOut, $samplePath)
        $res = Invoke-Captured -FilePath $Exe -Arguments $cliArgs -StdOutPath $stdoutPath -StdErrPath $stderrPath
        $retryNote = ""
        if ($mode -eq "flatten" -and -not $SkipCom -and $FlattenRetry -gt 0 -and -not (Test-CliOk $res)) {
            $hint = ($res.StdOut + "`n" + $res.StdErr)
            if (Test-ComTransient $hint) {
                $firstErr = (@($hint -split "`r?`n" | Where-Object { $_ }) | Select-Object -Last 1)
                $n = Clear-StalePowerPoint
                if ($n -gt 0) { $staleCleanups += $n }
                Start-Sleep -Seconds 3
                $res = Invoke-Captured -FilePath $Exe -Arguments $cliArgs -StdOutPath $stdoutPath -StdErrPath $stderrPath
                if (Test-CliOk $res) {
                    $retryNote = "首次调用遇到 PowerPoint COM 瞬时故障（$firstErr），清理残留实例后自动重试成功。"
                } else {
                    $retryNote = "首次调用遇到 PowerPoint COM 瞬时故障（$firstErr），自动重试仍未成功。"
                }
            }
        }

        $resultLine = $null
        $extras = New-Object System.Collections.Generic.List[string]
        $warns = New-Object System.Collections.Generic.List[string]
        foreach ($line in ($res.StdOut -split "`r?`n")) {
            if ($line -like "RESULT`t*") { $resultLine = $line }
            elseif ($line -like "EXTRA`t*") { $extras.Add(($line -split "`t")[1]) }
            elseif ($line -like "WARN`t*") {
                $parts = $line -split "`t"
                if ($parts.Count -ge 2) { $warns.Add(($parts[1..($parts.Count - 1)] -join " ")) }
            }
        }

        $ok = $false
        $outputPath = ""
        $failText = ""
        $engineMs = $null
        if ($resultLine) {
            $f = $resultLine -split "`t"
            # RESULT <ok|fail> <输出路径> <源文件名> <毫秒数或错误>
            $ok = ($f.Count -ge 2 -and $f[1] -eq "ok")
            if ($f.Count -ge 3) { $outputPath = $f[2] }
            if ($ok -and $f.Count -ge 5) { $engineMs = $f[4] }
            if (-not $ok) {
                if ($f.Count -ge 5) { $failText = ($f[4..($f.Count - 1)] -join " ") } else { $failText = ($res.StdErr -split "`r?`n" | Where-Object { $_ } | Select-Object -Last 1) }
            }
        } else {
            $failText = "CLI 没有输出 RESULT 行（退出码 $($res.ExitCode)）：" + (($res.StdErr -split "`r?`n" | Where-Object { $_ } | Select-Object -Last 2) -join " ")
        }

        $status = "FAIL"
        $verifyExit = $null
        $verifyJson = $null
        $verifyLogPath = Join-Path $LogDir "$tag.verify.txt"
        $verifyOut = ""
        $madText = ""
        $verifyCounts = ""
        $pageCount = $null
        $verifyDetails = @()
        if ($ok) {
            $verifyReport = Join-Path $LogDir "$tag.verify.json"
            if (Test-Path -LiteralPath $verifyReport) { Remove-Item -LiteralPath $verifyReport -Force }
            $vArgs = @($VerifyPy, "--pptx", $outputPath, "--mode", $mode, "--report", $verifyReport)
            if ($mode -ne "fontpack") { $vArgs += @("--orig", $samplePath) }
            if ($SkipCom) { $vArgs += "--no-com" }
            if ($MadPages -gt 0 -and $mode -eq "flatten") { $vArgs += @("--mad-pages", [string]$MadPages) }
            if (-not $SkipCom -and $mode -eq "flatten") {
                # 引擎刚 Quit 的 PowerPoint 可能还没退干净，先清掉再让 verify.py 渲染
                $n = Clear-StalePowerPoint
                if ($n -gt 0) { $staleCleanups += $n }
            }
            $vres = Invoke-Captured -FilePath $Python -Arguments $vArgs -StdOutPath (Join-Path $LogDir "$tag.verify.stdout.txt") `
                -StdErrPath (Join-Path $LogDir "$tag.verify.stderr.txt")
            $verifyOut = (($vres.StdOut + "`n" + $vres.StdErr) -split "`r?`n" | Where-Object { $_ } | Select-Object -Last 40) -join "`n"
            $verifyExit = $vres.ExitCode
            [System.IO.File]::WriteAllText($verifyLogPath, $verifyOut, (New-Object System.Text.UTF8Encoding($false)))
            $verifyJson = Read-JsonSafe $verifyReport
            if ($verifyExit -eq 0) { $status = "PASS" } else { $status = "FAIL"; $failText = "verify.py 判定未通过（退出码 $verifyExit）" }
            if ($verifyJson) {
                $pageCount = $verifyJson.pages
                $verifyCounts = "通过 $($verifyJson.counts.PASS) / 警告 $($verifyJson.counts.WARN) / 失败 $($verifyJson.counts.FAIL)"
                $verifyDetails = Format-Detail $verifyJson 4
                if ($null -ne $verifyJson.stats.mad) {
                    $mad = $verifyJson.stats.mad
                    $madText = "平均 $($mad.mean)，最大 $($mad.max)（第 $($mad.max_page) 页），共 $($mad.pages) 页，阈值 $($mad.threshold)"
                } elseif ($mode -eq "flatten") {
                    $madText = "未做像素对比"
                }
            }
        } else {
            $status = "FAIL"
        }

        $sizeText = ""
        if ($ok) { $sizeText = Get-PathSizeText $outputPath }
        $fontText = ""
        if ($verifyJson -and $verifyJson.stats.fonts) {
            $fnt = $verifyJson.stats.fonts
            if ($null -ne $fnt.replaced) {
                $fontText = "替换 $($fnt.replaced) 处引用（$($fnt.parts_aligned) 个部件逐处对齐；原 $($fnt.orig_distinct) 种 → 现 $($fnt.distinct) 种，残留 Windows 字体 $($fnt.leftover) 处）"
            } else {
                $fontText = "现有 $($fnt.distinct) 种字体名、$($fnt.refs) 处引用（与原件部件结构差异较大，未逐处比对；残留 Windows 字体 $($fnt.leftover) 处）"
            }
        }
        if (-not $fontText -and $pageCount) {
            $fontText = $(if ($mode -eq "flatten") { "不涉及（每页是整页图片）" } else { "无显式字体" })
        }

        $relOut = Get-RelPath $outputPath
        $color = $(if ($status -eq "PASS") { "Green" } else { "Red" })
        Write-Host (" {0}（退出码 {1}，{2} ms）" -f $status, $res.ExitCode, $res.ElapsedMs) -ForegroundColor $color

        $rows.Add([PSCustomObject]@{
            Sample = $sampleName
            Mode = $mode
            Status = $status
            ExitCode = $res.ExitCode
            ElapsedMs = $res.ElapsedMs
            EngineMs = $engineMs
            Output = $relOut
            Pages = $pageCount
            Size = $sizeText
            Fonts = $fontText
            VerifyCounts = $verifyCounts
            Mad = $madText
            Fail = $failText
            Warns = ($warns -join "；")
            ExtraCount = $extras.Count
            Note = $retryNote
        })

        $details.Add([PSCustomObject]@{
            Sample = $sampleName
            Mode = $mode
            ModeCn = $modeCn
            Status = $status
            ExitCode = $res.ExitCode
            ElapsedMs = $res.ElapsedMs
            Output = $relOut
            Pages = $pageCount
            Size = $sizeText
            Fonts = $fontText
            VerifyCounts = $verifyCounts
            Mad = $madText
            Fail = $failText
            Warns = $warns
            VerifyDetails = $verifyDetails
            StdOut = $res.StdOut
            Extras = ($extras -join "；")
            Note = $retryNote
        })
    }
}

$startAll.Stop()
if (-not $SkipCom) {
    $n = Clear-StalePowerPoint
    if ($n -gt 0) { $staleCleanups += $n }
}

# ------------------------------------------------------------------ 汇总报告
$total = $rows.Count
$passCount = @($rows | Where-Object { $_.Status -eq "PASS" }).Count
$failCount = $total - $passCount
$summaryTable = New-Object System.Text.StringBuilder
[void]$summaryTable.AppendLine("| 样本 | " + (($Modes | ForEach-Object { $ChineseModes[$_] }) -join " | ") + " |")
[void]$summaryTable.AppendLine("|" + (" --- |" * ($Modes.Count + 1)))
foreach ($sample in $sampleFiles) {
    $cells = @()
    foreach ($mode in $Modes) {
        $row = $rows | Where-Object { $_.Sample -eq $sample.Name -and $_.Mode -eq $mode } | Select-Object -First 1
        if (-not $row) { $cells += "-"; continue }
        $cells += $(if ($row.Status -eq "PASS") { "PASS" } else { "**FAIL**" })
    }
    [void]$summaryTable.AppendLine("| $($sample.Name) | " + ($cells -join " | ") + " |")
}

$detailText = New-Object System.Text.StringBuilder
foreach ($d in $details) {
    [void]$detailText.AppendLine("### $($d.Sample) / $($d.ModeCn)（$($d.Mode)）")
    [void]$detailText.AppendLine("")
    [void]$detailText.AppendLine("- 结果：$(if ($d.Status -eq 'PASS') { 'PASS' } else { '**FAIL**' })")
    [void]$detailText.AppendLine("- CLI 退出码：$($d.ExitCode)，耗时：$($d.ElapsedMs) ms")
    if ($d.Output) { [void]$detailText.AppendLine("- 产物：``$($d.Output)``") }
    if ($d.Size) { [void]$detailText.AppendLine("- 产物大小：$($d.Size)") }
    if ($d.Pages) { [void]$detailText.AppendLine("- 页数：$($d.Pages)") }
    if ($d.Fonts) { [void]$detailText.AppendLine("- 字体替换：$($d.Fonts)") }
    if ($d.Extras) { [void]$detailText.AppendLine("- 附加输出：``$($d.Extras)``") }
    if ($d.VerifyCounts) { [void]$detailText.AppendLine("- verify.py：$($d.VerifyCounts)") }
    if ($d.Mad) { [void]$detailText.AppendLine("- 像素对比（MAD）：$($d.Mad)") }
    if ($d.Fail) { [void]$detailText.AppendLine("- 失败原因：$($d.Fail)") }
    if ($d.Note) { [void]$detailText.AppendLine("- 备注：$($d.Note)") }
    if ($d.Warns -and $d.Warns.Count -gt 0) {
        [void]$detailText.AppendLine("- 引擎警告：")
        foreach ($w in @($d.Warns | Select-Object -First 5)) { [void]$detailText.AppendLine("  - $w") }
    }
    if ($d.VerifyDetails -and $d.VerifyDetails.Count -gt 0) {
        [void]$detailText.AppendLine("- 校验明细（失败/警告）：")
        foreach ($x in $d.VerifyDetails) { [void]$detailText.AppendLine("  - $x") }
    }
    [void]$detailText.AppendLine("")
    $useful = @($d.StdOut -split "`r?`n" | Where-Object { $_ -like "RESULT`t*" -or $_ -like "EXTRA`t*" -or $_ -like "WARN`t*" })
    if ($useful.Count -gt 0) {
        [void]$detailText.AppendLine("- CLI 输出（前 6 行）：")
        [void]$detailText.AppendLine("")
        [void]$detailText.AppendLine("``````")
        foreach ($u in @($useful | Select-Object -First 6)) { [void]$detailText.AppendLine($u) }
        [void]$detailText.AppendLine("``````")
        [void]$detailText.AppendLine("")
    }
}

$bashText = ""
if ($bashCheck.Count -gt 0) {
    $bashText = "## UOS 脚本语法检查（bash -n，只读）`n`n| 脚本 | 结果 | 说明 |`n| --- | --- | --- |`n"
    foreach ($b in $bashCheck) {
        $bashText += "| $($b.File) | $($b.Result) | $($b.Detail) |`n"
    }
    $bashText += "`n"
} else {
    $bashText = "## UOS 脚本语法检查（bash -n，只读）`n`n未找到 bash.exe（C:\msys64\usr\bin\bash.exe），跳过。`n`n"
}

$verdict = $(if ($failCount -eq 0) { "全部通过" } else { "有 $failCount 项未通过，见下方明细" })
$reportText = @"
# PPTUOS 自动验证报告

- 生成时间：$(Get-Date -Format "yyyy-MM-dd HH:mm:ss")
- 被测程序：``$Exe``（$([string]$ExeSize) 字节，$ExeTime）
- 样本目录：``$Samples``（$($sampleFiles.Count) 个样本）
- 输出目录：``$OutFull``
- 校验脚本：``test\verify.py``（MAD 阈值 2.0，$(if ($MadPages -gt 0) { "抽样前 $MadPages 页" } else { "全部页面" })；按产物整页图片的原始分辨率渲染对比；$(if ($SkipCom) { "已跳过 PowerPoint 渲染对比" } else { "使用 PowerPoint COM 渲染对比" })）
- 环境：PowerShell $PowerShellVersion，$PythonVersion$(if ($staleCleanups -gt 0) { "；清理残留自动化 PowerPoint 进程 $staleCleanups 个" })
- 结论：**$verdict**（共 $total 项，PASS $passCount / FAIL $failCount，总耗时 $([int]($startAll.Elapsed.TotalSeconds)) 秒）

## 汇总

$($summaryTable.ToString())
## 明细

$($detailText.ToString())
$bashText## 说明

- ``verify.py`` 的检查项：zip 完整性、XML 声明编码与实际字节一致、rels/Content_Types 无悬空、页数与原件一致、python-pptx 可重新打开；flatten 还检查每页只有一张整页图片、无残留文字、图片铺满页面、图片扩展名已声明、主题/母版/版式无 Windows 缺失字体名，并用 PowerPoint 渲染原件与产物算 MAD（渲染宽度取产物整页图片的原始像素宽度，避免重采样误差；< 2.0 视为版式一致）；remap 检查 Windows 专有字体残留、固定磅值行距（a:spcPts）、spAutoFit、主题中文字体，并与原件逐页比对文本；fontpack 检查字体包 5 个必需文件、manifest 与字体文件一致、``.sh`` 为 UTF-8 无 BOM + LF 且通过 ``bash -n``。
- 本报告只反映本机（Windows + Microsoft PowerPoint）实测结果；UOS 端 WPS/LibreOffice 的最终效果仍需在 UOS 上人工打开确认。
- 原始日志（CLI stdout/stderr、verify.py 输出）在 ``$(Get-RelPath $LogDir)``。
"@

$reportDir = Split-Path -Parent $Report
if ($reportDir -and -not (Test-Path -LiteralPath $reportDir)) { New-Item -ItemType Directory -Force -Path $reportDir | Out-Null }
[System.IO.File]::WriteAllText($Report, $reportText, (New-Object System.Text.UTF8Encoding($false)))

Write-Host ""
Write-Host "==== 结果 ====" -ForegroundColor Cyan
Write-Host ($summaryTable.ToString().TrimEnd())
Write-Host ""
Write-Host "  报告：$Report"
Write-Host "  日志：$LogDir"
Write-Host "  总计：$total 项，PASS $passCount，FAIL $failCount，耗时 $([int]($startAll.Elapsed.TotalSeconds)) 秒"
if ($failCount -gt 0) {
    Write-Host ""
    Write-Host "未通过项：" -ForegroundColor Red
    foreach ($r in ($rows | Where-Object { $_.Status -ne "PASS" })) {
        Write-Host ("  - {0} / {1}：{2}" -f $r.Sample, $ChineseModes[$r.Mode], $r.Fail) -ForegroundColor Red
    }
    exit 1
}
Write-Host ""
Write-Host "全部通过。" -ForegroundColor Green
exit 0
