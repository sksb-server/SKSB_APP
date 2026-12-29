# Installs the SKSB internal Caddy Root CA certificate into the Windows Trusted Root store.
# Safe to re-run (idempotent). Uses LocalMachine\Root when elevated, otherwise CurrentUser\Root.
$ErrorActionPreference = 'Stop'

$certPath = Join-Path $PSScriptRoot 'sksb-caddy-root.crt'
if (-not (Test-Path $certPath)) {
    throw "Certificate file not found: $certPath"
}

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator
)
$storeScope = if ($isAdmin) { 'LocalMachine' } else { 'CurrentUser' }
$storePath = "Cert:\$storeScope\Root"

$cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($certPath)
$existing = Get-ChildItem -Path $storePath | Where-Object { $_.Thumbprint -eq $cert.Thumbprint }

if ($existing) {
    Write-Host "Already trusted in $storePath ($($cert.Thumbprint))." -ForegroundColor Green
    exit 0
}

Import-Certificate -FilePath $certPath -CertStoreLocation $storePath | Out-Null
Write-Host "Installed SKSB Caddy Root CA into $storePath ($($cert.Thumbprint))." -ForegroundColor Green
