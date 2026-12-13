#requires -version 4
<#
    install-peruser.ps1 - Registra el add-in TraductorOutlook para el usuario actual (HKCU).
    No requiere permisos de administrador. Ideal para script de inicio de sesion (GPO).

    Uso:
        powershell -ExecutionPolicy Bypass -File install-peruser.ps1
        powershell -ExecutionPolicy Bypass -File install-peruser.ps1 -SourceDll "\\servidor\share\TraductorOutlook\bin\TraductorOutlook.dll"
#>
[CmdletBinding()]
param(
    [string]$SourceDll
)

$ErrorActionPreference = 'Stop'

$progId  = 'TraductorOutlook.Connect'
$clsid   = '{B7C2E9A4-3F1D-4A6E-9C2B-8D5F1E0A7B34}'
$asmVer  = 'TraductorOutlook, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null'
$netClass = 'TraductorOutlook.Connect'

if (-not $SourceDll) {
    $packageDll = Join-Path $PSScriptRoot 'TraductorOutlook.dll'
    if (Test-Path $packageDll) {
        $SourceDll = $packageDll
    } else {
        $SourceDll = Join-Path (Split-Path -Parent $PSScriptRoot) 'bin\TraductorOutlook.dll'
    }
}
if (-not (Test-Path $SourceDll)) { throw "No se encuentra TraductorOutlook.dll en '$SourceDll'. Ejecuta build.ps1 o indica -SourceDll." }

# Destino local estable (para que el add-in no dependa del share en tiempo de ejecucion)
$destDir = Join-Path $env:LOCALAPPDATA 'TraductorOutlook\bin'
if (-not (Test-Path $destDir)) { New-Item -ItemType Directory -Path $destDir -Force | Out-Null }
$destDll = Join-Path $destDir 'TraductorOutlook.dll'
Copy-Item -Path $SourceDll -Destination $destDll -Force

function Set-DefaultValue([string]$Path, [string]$Value) {
    if (-not (Test-Path $Path)) { New-Item -Path $Path -Force | Out-Null }
    Set-Item -Path $Path -Value $Value -Force
}

# --- Registro COM (CLSID) en HKCU ---
$clsidKey = "HKCU:\Software\Classes\CLSID\$clsid"
Set-DefaultValue $clsidKey $progId
Set-DefaultValue "$clsidKey\ProgId" $progId

$inproc = "$clsidKey\InprocServer32"
Set-DefaultValue $inproc 'mscoree.dll'
New-ItemProperty -Path $inproc -Name 'ThreadingModel' -Value 'Both' -PropertyType String -Force | Out-Null
New-ItemProperty -Path $inproc -Name 'Class'          -Value $netClass -PropertyType String -Force | Out-Null
New-ItemProperty -Path $inproc -Name 'Assembly'       -Value $asmVer   -PropertyType String -Force | Out-Null
New-ItemProperty -Path $inproc -Name 'CodeBase'       -Value ('file:///' + ($destDll -replace '\\','/')) -PropertyType String -Force | Out-Null
# CRITICO: fijar la version del CLR. Sin esto, mscoree resuelve al CLR v2 que Office
# puede tener ya cargado y la activacion de un ensamblado .NET 4 falla con 0x8013101B
# (el add-in no aparece en Outlook y el LoadBehavior se queda en 2).
New-ItemProperty -Path $inproc -Name 'RuntimeVersion' -Value 'v4.0.30319' -PropertyType String -Force | Out-Null

# --- ProgId ---
Set-DefaultValue "HKCU:\Software\Classes\$progId" $progId
Set-DefaultValue "HKCU:\Software\Classes\$progId\CLSID" $clsid

# --- Registro del add-in para Outlook ---
$addinKey = "HKCU:\Software\Microsoft\Office\Outlook\Addins\$progId"
if (-not (Test-Path $addinKey)) { New-Item -Path $addinKey -Force | Out-Null }
New-ItemProperty -Path $addinKey -Name 'FriendlyName' -Value 'YssR traductor de correos' -PropertyType String -Force | Out-Null
New-ItemProperty -Path $addinKey -Name 'Description'  -Value 'YssR traductor de correos para Microsoft Outlook' -PropertyType String -Force | Out-Null
New-ItemProperty -Path $addinKey -Name 'LoadBehavior' -Value 3 -PropertyType DWord -Force | Out-Null

Write-Host "Add-in registrado (usuario actual)." -ForegroundColor Green
Write-Host "  DLL : $destDll"
Write-Host "  Key : $addinKey"
Write-Host "Reinicia Outlook para que aparezca el grupo 'Traduccion'."
