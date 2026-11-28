# 给 PPTUOS.exe / PPTUOS-cli.exe 加 Authenticode 数字签名。
#
# 用法：
#   powershell -ExecutionPolicy Bypass -File tools\sign.ps1
#       → 自动找当前用户证书库里主题含 chenwentao123456 的代码签名证书
#   powershell -ExecutionPolicy Bypass -File tools\sign.ps1 -PfxPath tools\certs\pptuos-dev.pfx -PfxPassword pptuos-dev
#   powershell -ExecutionPolicy Bypass -File tools\sign.ps1 -Thumbprint <证书指纹>
#   powershell -ExecutionPolicy Bypass -File tools\sign.ps1 -Files out\PPTUOS.exe -NoTimestamp
#
# 正式发布请使用 CA 签发的 OV/EV 代码签名证书；自签名证书只能消除“文件属性里
# 没有发布者”的问题，不能让 Windows 信任（除非目标机器导入了该证书的公钥）。
param(
    [string[]]$Files = @(),
    [string]$PfxPath = "",
    [string]$PfxPassword = "",
    [string]$Thumbprint = "",
    [string]$TimestampUrl = "http://timestamp.digicert.com",
    [switch]$NoTimestamp
)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot

if (-not $Files -or $Files.Count -eq 0) {
    $Files = @(
        (Join-Path $root "out\PPTUOS.exe"),
        (Join-Path $root "out\PPTUOS-cli.exe")
    ) | Where-Object { Test-Path $_ }
}
if (-not $Files -or $Files.Count -eq 0) {
    throw "找不到要签名的文件，请先运行 build.ps1，或用 -Files 指定。"
}

# 1) 选证书
$cert = $null
if ($PfxPath -ne "") {
    if (-not (Test-Path $PfxPath)) { throw "找不到 PFX 文件：$PfxPath" }
    $secure = ConvertTo-SecureString -String $PfxPassword -Force -AsPlainText
    $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($PfxPath, $secure, "Exportable")
} elseif ($Thumbprint -ne "") {
    $cert = Get-ChildItem "Cert:\CurrentUser\My" | Where-Object { $_.Thumbprint -eq $Thumbprint } | Select-Object -First 1
    if (-not $cert) { throw "证书库里找不到指纹为 $Thumbprint 的证书。" }
} else {
    # 默认：当前用户证书库中，主题含 chenwentao123456 的最新一张代码签名证书
    $cert = Get-ChildItem "Cert:\CurrentUser\My" |
        Where-Object { $_.Subject -match "chenwentao123456" -and $_.HasPrivateKey } |
        Sort-Object NotAfter -Descending | Select-Object -First 1
    if (-not $cert) {
        throw "证书库里没有可用的签名证书。先运行：powershell -ExecutionPolicy Bypass -File tools\make-cert.ps1"
    }
}

if (-not $cert.HasPrivateKey) { throw "选中的证书没有私钥，无法签名。" }

Write-Host ("签名证书：" + $cert.Subject)
Write-Host ("指纹：" + $cert.Thumbprint)
if ($cert.Subject -notmatch "chenwentao123456") {
    Write-Host "警告：证书主题与本项目默认发布者不一致，请确认这是你要用的证书。" -ForegroundColor Yellow
}

foreach ($file in $Files) {
    if (-not (Test-Path $file)) { throw "找不到文件：$file" }
    Write-Host ("正在签名：" + $file)
    try {
        if ($NoTimestamp) {
            Set-AuthenticodeSignature -FilePath $file -Certificate $cert -HashAlgorithm SHA256 | Out-Null
        } else {
            try {
                Set-AuthenticodeSignature -FilePath $file -Certificate $cert -HashAlgorithm SHA256 -TimestampServer $TimestampUrl | Out-Null
            } catch {
                Write-Host ("  时间戳服务器不可用（" + $_.Exception.Message + "），改为不带时间戳签名。") -ForegroundColor Yellow
                Set-AuthenticodeSignature -FilePath $file -Certificate $cert -HashAlgorithm SHA256 | Out-Null
            }
        }
    } catch {
        Write-Host ("  签名失败：" + $_.Exception.Message) -ForegroundColor Red
        throw
    }
    $sig = Get-AuthenticodeSignature $file
    Write-Host ("  结果：" + $sig.Status + "  签名者=" + $sig.SignerCertificate.Subject)
    if ($sig.Status -eq "UnknownError" -or $sig.Status -eq "NotTrusted") {
        Write-Host "  说明：自签名证书不在系统信任列表，状态显示为不受信任属正常；" -ForegroundColor Yellow
        Write-Host "        把这台机器的证书公钥导入受信任根后即可变为 Valid。" -ForegroundColor Yellow
    }
}

Write-Host ""
Write-Host "完成。验证方法：右键 exe → 属性 → 数字签名；或 PowerShell：Get-AuthenticodeSignature out\PPTUOS.exe"
