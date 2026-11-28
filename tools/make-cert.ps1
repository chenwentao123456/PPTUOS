# 生成“自签名代码签名证书”（仅内部测试 / 学习用途）。
# 自签名证书没有 CA 信任链：签名后 Windows 仍会提示“未知发布者/无法验证”，
# 除非在目标机器上把本证书导入“受信任的根证书颁发机构”（-Trust 参数）。
# 正式对外发布请购买 OV/EV 代码签名证书，见 docs\签名与防误报.md。
param(
    [string]$Subject = "CN=chenwentao123456",
    [string]$OutDir = (Join-Path $PSScriptRoot "certs"),
    [int]$Years = 3,
    [string]$PfxPassword = "pptuos-dev",
    [switch]$Trust
)
$ErrorActionPreference = "Stop"

New-Item -ItemType Directory -Path $OutDir -Force | Out-Null

Write-Host "正在生成自签名代码签名证书：$Subject"
$cert = New-SelfSignedCertificate `
    -Type CodeSigningCert `
    -Subject $Subject `
    -KeyUsage DigitalSignature `
    -KeyAlgorithm RSA `
    -KeyLength 2048 `
    -HashAlgorithm SHA256 `
    -CertStoreLocation "Cert:\CurrentUser\My" `
    -NotAfter (Get-Date).AddYears($Years) `
    -FriendlyName "PPTUOS 开发签名证书"

$pfx = Join-Path $OutDir "pptuos-dev.pfx"
$cer = Join-Path $OutDir "pptuos-dev.cer"
$secure = ConvertTo-SecureString -String $PfxPassword -Force -AsPlainText
Export-PfxCertificate -Cert $cert -FilePath $pfx -Password $secure | Out-Null
Export-Certificate -Cert $cert -FilePath $cer | Out-Null

Write-Host ""
Write-Host "证书已生成："
Write-Host ("  主题      : " + $cert.Subject)
Write-Host ("  指纹      : " + $cert.Thumbprint)
Write-Host ("  有效期至  : " + $cert.NotAfter)
Write-Host ("  PFX（含私钥，勿外传）: " + $pfx)
Write-Host ("  CER（公钥证书）      : " + $cer)
Write-Host ("  PFX 密码  : " + $PfxPassword)

if ($Trust) {
    # 仅对当前用户生效；导出给他人时对方需自行导入。
    certutil -addstore -user Root $cer | Out-Null
    certutil -addstore -user TrustedPublisher $cer | Out-Null
    Write-Host "已把证书加入当前用户的“受信任的根证书颁发机构”和“受信任的发布者”。"
    Write-Host "注意：在这台机器上签名才显示为受信任；其他人的电脑仍需导入 $cer 才能消除提示。"
} else {
    Write-Host ""
    Write-Host "如需在本机让签名显示为“受信任”，重新运行并加 -Trust，或手动执行："
    Write-Host ("  certutil -addstore -user Root " + $cer)
    Write-Host ("  certutil -addstore -user TrustedPublisher " + $cer)
}
