$ErrorActionPreference = 'Stop'
$certDirectory = Join-Path $PSScriptRoot '..\backend\backend\certs'
New-Item -ItemType Directory -Force -Path $certDirectory | Out-Null
$pemKeyPath = Join-Path $certDirectory 'localhost.key'
$pemCertPath = Join-Path $certDirectory 'localhost.crt'
$openssl = Get-Command openssl -ErrorAction Stop
& $openssl.Source req -x509 -nodes -newkey rsa:2048 `
  -keyout $pemKeyPath `
  -out $pemCertPath `
  -days 365 `
  -subj '/CN=localhost'
Write-Host "Created $pemKeyPath and $pemCertPath"
