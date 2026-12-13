#requires -version 4
<#
    uninstall.ps1 - Quita el add-in TraductorOutlook del usuario actual (HKCU).
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Continue'

$progId = 'TraductorOutlook.Connect'
$clsid  = '{B7C2E9A4-3F1D-4A6E-9C2B-8D5F1E0A7B34}'

@(
    "HKCU:\Software\Microsoft\Office\Outlook\Addins\$progId",
    "HKCU:\Software\Classes\$progId",
    "HKCU:\Software\Classes\CLSID\$clsid"
) | ForEach-Object {
    if (Test-Path $_) { Remove-Item -Path $_ -Recurse -Force; Write-Host "Eliminado: $_" }
}

$destDir = Join-Path $env:LOCALAPPDATA 'TraductorOutlook\bin'
if (Test-Path $destDir) { Remove-Item $destDir -Recurse -Force -ErrorAction SilentlyContinue; Write-Host "Eliminado: $destDir" }

Write-Host "Add-in desinstalado (usuario actual). Reinicia Outlook." -ForegroundColor Green
