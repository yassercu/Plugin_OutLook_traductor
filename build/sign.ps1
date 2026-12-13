#requires -version 4
<#
    sign.ps1 - Firma TraductorOutlook.dll con el certificado de code signing
    seleccionado del almacén Cert:\CurrentUser\My.

    Uso:
        powershell -ExecutionPolicy Bypass -File build\sign.ps1 -Thumbprint <SHA1>
        powershell -ExecutionPolicy Bypass -File build\sign.ps1 -File dist\TraductorOutlook.dll -Thumbprint <SHA1>
#>
[CmdletBinding()]
param(
    [string]$File,
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$Thumbprint,
    [string]$TimestampUrl = 'http://timestamp.digicert.com'
)

$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
if (-not $File) { $File = Join-Path $root 'bin\TraductorOutlook.dll' }
if (-not (Test-Path $File)) { throw "No existe el archivo a firmar: $File" }

$cert = Get-ChildItem Cert:\CurrentUser\My -ErrorAction SilentlyContinue |
        Where-Object { $_.Thumbprint -eq $Thumbprint -and $_.HasPrivateKey } |
        Select-Object -First 1
if (-not $cert) {
    throw "No se encontro el certificado $Thumbprint con clave privada en Cert:\CurrentUser\My."
}

$signtool = Get-ChildItem 'C:\Program Files (x86)\Windows Kits\10\bin' -Recurse -Filter signtool.exe -ErrorAction SilentlyContinue |
            Where-Object { $_.FullName -match '\\x64\\' } |
            Select-Object -First 1
if (-not $signtool) { $signtool = Get-Command signtool.exe -ErrorAction SilentlyContinue }
if (-not $signtool) { throw 'No se encontro signtool.exe (Windows SDK).' }
$exe = if ($signtool.FullName) { $signtool.FullName } else { $signtool.Source }

Write-Host ("Firmando " + $File + " con " + $cert.Subject) -ForegroundColor Cyan
& $exe sign /sha1 $Thumbprint /fd SHA256 /tr $TimestampUrl /td SHA256 /v $File
if ($LASTEXITCODE -ne 0) {
    Write-Host 'Fallo el sellado de tiempo; se reintenta sin timestamp...' -ForegroundColor Yellow
    & $exe sign /sha1 $Thumbprint /fd SHA256 /v $File
    if ($LASTEXITCODE -ne 0) { throw "Fallo la firma (codigo $LASTEXITCODE)." }
}

$sig = Get-AuthenticodeSignature $File
if (-not $sig.SignerCertificate -or $sig.SignerCertificate.Thumbprint -ne $Thumbprint) {
    throw 'La verificacion de la firma no coincide con el certificado esperado.'
}

Write-Host ("Firma OK: " + $File) -ForegroundColor Green
exit 0