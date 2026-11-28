# PPTUOS FontPack 独立 harness 构建 + 运行脚本
# 编译单元：src\CoreApi.cs + src\Core\FontPack.cs + test\fontpack_harness\Program.cs
#
# 1) fp.exe        ：把 assets\install_fonts.sh / assets\check_fonts.sh 作为资源嵌入
#                    （与项目根 build.ps1 的 /resource:"...",assets.xxx 方式一致）→ 验证内嵌模板路径
# 2) noassets\fb.exe：不嵌入资源、且所在目录上两级没有 assets 目录 → 验证「模板缺失 → fallback 脚本」
#
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1
$ErrorActionPreference = 'Stop'

$here = $PSScriptRoot
if (-not $here) { $here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$projRoot = Split-Path -Parent (Split-Path -Parent $here)
$srcDir = Join-Path $projRoot 'src'
$assetsDir = Join-Path $projRoot 'assets'

Write-Host "=== PPTUOS FontPack harness ===" -ForegroundColor Cyan
Write-Host "项目根：$projRoot"
Write-Host "harness：$here"

$cscCandidates = @(
  'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe',
  'C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe'
)
$csc = $null
foreach ($c in $cscCandidates) {
  if (Test-Path $c) { $csc = $c; break }
}
if (-not $csc) { throw '找不到 csc.exe（.NET Framework 4.x），无法编译 harness。' }
Write-Host "csc：$csc"

$srcFiles = @(
  (Join-Path $srcDir 'CoreApi.cs'),
  (Join-Path $srcDir 'Core\FontPack.cs'),
  (Join-Path $here 'Program.cs')
)
foreach ($f in $srcFiles) {
  if (-not (Test-Path $f)) { throw "缺少源文件：$f" }
}

$commonArgs = @(
  '/nologo',
  '/target:exe',
  '/codepage:65001',
  '/warn:4',
  '/optimize+',
  '/platform:anycpu',
  '/r:System.dll',
  '/r:System.Core.dll',
  '/r:System.Xml.dll'
)

function Get-ResourceArg([string]$file, [string]$name) {
  return "/resource:`"$file`",$name"
}

# ---------------- 1) 主 harness（内嵌模板）----------------
$exe = Join-Path $here 'fp.exe'
if (Test-Path $exe) { Remove-Item -Force $exe }
$mainArgs = $commonArgs + @("/out:$exe")
$installSh = Join-Path $assetsDir 'install_fonts.sh'
$checkSh = Join-Path $assetsDir 'check_fonts.sh'
if (Test-Path $installSh) { $mainArgs += (Get-ResourceArg $installSh 'assets.install_fonts.sh') }
if (Test-Path $checkSh) { $mainArgs += (Get-ResourceArg $checkSh 'assets.check_fonts.sh') }
$mainArgs += $srcFiles

Write-Host ""
Write-Host "编译主 harness（内嵌 assets 脚本模板）：$exe" -ForegroundColor Cyan
& $csc $mainArgs
if ($LASTEXITCODE -ne 0) { throw "编译失败（主 harness），csc 退出码 $LASTEXITCODE" }
if (-not (Test-Path $exe)) { throw "编译未生成 $exe" }

Write-Host "运行主 harness（内嵌模板 + 目录 fallback）：" -ForegroundColor Cyan
& $exe
$mainCode = $LASTEXITCODE

# ---------------- 2) fallback harness（无内嵌资源、无 assets 目录）----------------
$fbDir = Join-Path $here 'noassets'
if (-not (Test-Path $fbDir)) { New-Item -ItemType Directory -Path $fbDir | Out-Null }
$fbExe = Join-Path $fbDir 'fb.exe'
if (Test-Path $fbExe) { Remove-Item -Force $fbExe }
$fbArgs = $commonArgs + @("/out:$fbExe") + $srcFiles

Write-Host ""
Write-Host "编译 fallback harness（不嵌入模板）：$fbExe" -ForegroundColor Cyan
& $csc $fbArgs
if ($LASTEXITCODE -ne 0) { throw "编译失败（fallback harness），csc 退出码 $LASTEXITCODE" }

Write-Host "运行 fallback harness（模板缺失路径）：" -ForegroundColor Cyan
& $fbExe '--fallback-only'
$fbCode = $LASTEXITCODE

# ---------------- 汇总 ----------------
Write-Host ""
Write-Host "主 harness 退出码：$mainCode；fallback harness 退出码：$fbCode"
if ($mainCode -eq 0 -and $fbCode -eq 0) {
  Write-Host "ALL PASS（两个 harness 均通过）" -ForegroundColor Green
  exit 0
}
Write-Host "FAILED（见上方 [FAIL] 输出）" -ForegroundColor Red
exit 1
