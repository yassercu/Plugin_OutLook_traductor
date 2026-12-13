#requires -version 4
<#
    install-allusers.ps1 - Registra el add-in TraductorOutlook para TODOS los usuarios del equipo.
    REQUIERE permisos de administrador (HKLM).

    Uso (como Administrador):
        powershell -ExecutionPolicy Bypass -File install-allusers.ps1
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

# --- Requiere admin ---
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) { throw "Este script debe ejecutarse como Administrador (registra entradas en HKLM)." }

$progId   = 'TraductorOutlook.Connect'
$clsid    = '{B7C2E9A4-3F1D-4A6E-9C2B-8D5F1E0A7B34}'
$asmVer   = 'TraductorOutlook, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null'
$netClass = 'TraductorOutlook.Connect'

$sourceDll = Join-Path (Split-Path -Parent $PSScriptRoot) 'bin\TraductorOutlook.dll'
if (-not (Test-Path $sourceDll)) { throw "No se encuentra TraductorOutlook.dll. Ejecuta build.ps1 primero." }

# --- Detectar arquitectura de Office (32/64 bits) ---
$is64 = Test-Path 'C:\Program Files\Microsoft Office\Office16\OUTLOOK.EXE'
# En Windows x64, Office de 32 bits guarda sus clases en WOW6432Node
$classesRoot = if ($is64) { 'HKLM:\SOFTWARE\Classes' } else { 'HKLM:\SOFTWARE\WOW6432Node\Classes' }
$addinsRoot  = if ($is64) { 'HKLM:\SOFTWARE\Microsoft\Office\Outlook\Addins' } else { 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\Outlook\Addins' }

# --- Copiar DLL a Program Files ---
$destDir = Join-Path $env:ProgramFiles 'TraductorOutlook'
if (-not (Test-Path $destDir)) { New-Item -ItemType Directory -Path $destDir -Force | Out-Null }
$destDll = Join-Path $destDir 'TraductorOutlook.dll'
Copy-Item -Path $sourceDll -Destination $destDll -Force

function Set-DefaultValue([string]$Path, [string]$Value) {
    if (-not (Test-Path $Path)) { New-Item -Path $Path -Force | Out-Null }
    Set-Item -Path $Path -Value $Value -Force
}

# --- Registro COM en HKLM ---
$clsidKey = "$classesRoot\CLSID\$clsid"
Set-DefaultValue $clsidKey $progId
Set-DefaultValue "$clsidKey\ProgId" $progId

$inproc = "$clsidKey\InprocServer32"
Set-DefaultValue $inproc 'mscoree.dll'
New-ItemProperty -Path $inproc -Name 'ThreadingModel' -Value 'Both' -PropertyType String -Force | Out-Null
New-ItemProperty -Path $inproc -Name 'Class'          -Value $netClass -PropertyType String -Force | Out-Null
New-ItemProperty -Path $inproc -Name 'Assembly'       -Value $asmVer   -PropertyType String -Force | Out-Null
New-ItemProperty -Path $inproc -Name 'CodeBase'       -Value ('file:///' + ($destDll -replace '\\','/')) -PropertyType String -Force | Out-Null
# CRITICO: fijar la version del CLR (evita el error 0x8013101B con ensamblados .NET 4).
New-ItemProperty -Path $inproc -Name 'RuntimeVersion' -Value 'v4.0.30319' -PropertyType String -Force | Out-Null

Set-DefaultValue "$classesRoot\$progId" $progId
Set-DefaultValue "$classesRoot\$progId\CLSID" $clsid

# --- Registro del add-in en HKLM ---
$addinKey = "$addinsRoot\$progId"
if (-not (Test-Path $addinKey)) { New-Item -Path $addinKey -Force | Out-Null }
New-ItemProperty -Path $addinKey -Name 'FriendlyName' -Value 'YssR traductor de correos' -PropertyType String -Force | Out-Null
New-ItemProperty -Path $addinKey -Name 'Description'  -Value 'YssR traductor de correos para Microsoft Outlook' -PropertyType String -Force | Out-Null
New-ItemProperty -Path $addinKey -Name 'LoadBehavior' -Value 3 -PropertyType DWord -Force | Out-Null

# --- Evitar que Outlook lo deshabilite por "resiliency" ---
$resiliency = 'HKLM:\SOFTWARE\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList'
if (-not (Test-Path $resiliency)) { New-Item -Path $resiliency -Force | Out-Null }
New-ItemProperty -Path $resiliency -Name $progId -Value 1 -PropertyType DWord -Force | Out-Null

Write-Host "Add-in registrado para TODOS los usuarios." -ForegroundColor Green
Write-Host "  Office 64-bit : $is64"
Write-Host "  DLL           : $destDll"
Write-Host "  Add-in key    : $addinKey"
