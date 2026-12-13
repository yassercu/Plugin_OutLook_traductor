#requires -version 4
<#
    uninstall-allusers.ps1 - Quita el add-in TraductorOutlook de TODOS los usuarios (HKLM).
    REQUIERE permisos de administrador.
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Continue'

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) { throw "Ejecuta como Administrador." }

$progId = 'TraductorOutlook.Connect'
$clsid  = '{B7C2E9A4-3F1D-4A6E-9C2B-8D5F1E0A7B34}'
$is64   = Test-Path 'C:\Program Files\Microsoft Office\Office16\OUTLOOK.EXE'
$classesRoot = if ($is64) { 'HKLM:\SOFTWARE\Classes' } else { 'HKLM:\SOFTWARE\WOW6432Node\Classes' }
$addinsRoot  = if ($is64) { 'HKLM:\SOFTWARE\Microsoft\Office\Outlook\Addins' } else { 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\Outlook\Addins' }

@(
    "$addinsRoot\$progId",
    "$classesRoot\$progId",
    "$classesRoot\CLSID\$clsid"
) | ForEach-Object {
    if (Test-Path $_) { Remove-Item -Path $_ -Recurse -Force; Write-Host "Eliminado: $_" }
}

$resiliency = 'HKLM:\SOFTWARE\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList'
if (Test-Path $resiliency) { Remove-ItemProperty -Path $resiliency -Name $progId -Force -ErrorAction SilentlyContinue }

$destDir = Join-Path $env:ProgramFiles 'TraductorOutlook'
if (Test-Path $destDir) { Remove-Item $destDir -Recurse -Force -ErrorAction SilentlyContinue; Write-Host "Eliminado: $destDir" }

Write-Host "Add-in desinstalado (todos los usuarios)." -ForegroundColor Green
