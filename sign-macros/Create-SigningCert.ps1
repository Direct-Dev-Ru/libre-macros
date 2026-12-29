[CmdletBinding()]
param(
    [string]$OutputDirectory = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'sign-macros'),
    [string]$Subject = 'CN=Local Macro Signing Certificate (self-signed)',
    [ValidateRange(1, 3650)]
    [int]$ValidityDays = 365
)

$ErrorActionPreference = 'Stop'

$directory = [System.IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Force -Path $directory | Out-Null

$certificatePath = Join-Path $directory 'macro-signing-cert.cer'
$pfxPath = Join-Path $directory 'macro-signing-cert.pfx'
foreach ($path in @($certificatePath, $pfxPath)) {
    if (Test-Path -LiteralPath $path) {
        throw "Файл уже существует, ничего не перезаписано: $path"
    }
}

$certificate = New-SelfSignedCertificate `
    -Type CodeSigningCert `
    -Subject $Subject `
    -CertStoreLocation 'Cert:\CurrentUser\My' `
    -KeyAlgorithm RSA `
    -KeyLength 3072 `
    -HashAlgorithm SHA256 `
    -KeyExportPolicy Exportable `
    -NotAfter (Get-Date).AddDays($ValidityDays)

try {
    Export-Certificate -Cert $certificate -FilePath $certificatePath | Out-Null
    $password = Read-Host 'Задайте сильный пароль для PFX' -AsSecureString
    Export-PfxCertificate -Cert $certificate -FilePath $pfxPath -Password $password | Out-Null
}
catch {
    Remove-Item -LiteralPath $certificatePath -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $pfxPath -Force -ErrorAction SilentlyContinue
    $storePath = "Cert:\CurrentUser\My\$($certificate.Thumbprint)"
    Remove-Item -LiteralPath $storePath -Force -ErrorAction SilentlyContinue
    throw
}

$hash = (Get-FileHash -LiteralPath $certificatePath -Algorithm SHA256).Hash
Write-Host ''
Write-Host 'Самоподписанный сертификат Code Signing создан.'
Write-Host "Subject:              $($certificate.Subject)"
Write-Host "Действителен до:      $($certificate.NotAfter)"
Write-Host "SHA-256 отпечаток:    $hash"
Write-Host "Публичный сертификат: $certificatePath"
Write-Host "Секретный PFX:        $pfxPath"
Write-Host "Сертификат с ключом также хранится в Cert:\CurrentUser\My (thumbprint $($certificate.Thumbprint))."
Write-Host 'Скрипт не устанавливает сертификат в доверенные издатели.'
Write-Host 'Не передавайте PFX и не экспортируйте/не передавайте закрытый ключ получателям.'
