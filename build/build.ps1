#requires -version 4
<#
    build.ps1 - Compila el add-in TraductorOutlook.dll con csc.exe (sin necesidad de Visual Studio).

    Uso:
        powershell -ExecutionPolicy Bypass -File build\build.ps1
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

$root       = Split-Path -Parent $PSScriptRoot
$srcDir     = Join-Path $root 'src'
$binDir     = Join-Path $root 'bin'
$outDll     = Join-Path $binDir 'TraductorOutlook.dll'

if (-not (Test-Path $binDir)) { New-Item -ItemType Directory -Path $binDir | Out-Null }

function Find-Interop([string]$fileName, [string]$preferredGac) {
    $roots = @($preferredGac, 'C:\Windows\assembly\GAC_MSIL', 'C:\Windows\assembly',
               'C:\Windows\Microsoft.NET\assembly', 'C:\Program Files\Microsoft Office', 'C:\Program Files (x86)\Microsoft Office')
    foreach ($r in $roots) {
        if (-not (Test-Path $r)) { continue }
        $f = Get-ChildItem -Path $r -Recurse -Filter $fileName -ErrorAction SilentlyContinue |
             Where-Object { $_.FullName -notmatch 'PowerQuery|PowerPivot|ADDINS' } |
             Sort-Object FullName | Select-Object -First 1
        if ($f) { return $f.FullName }
    }
    return $null
}

# --- csc.exe ---
$csc = @(
    "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe",
    "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\csc.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $csc) { throw "No se encontro csc.exe (.NET Framework 4)." }

# --- PIAs de Office ---
$piaOutlook = Find-Interop 'Microsoft.Office.Interop.Outlook.dll' 'C:\Windows\assembly\GAC_MSIL'
$piaOffice  = Find-Interop 'Office.dll'   'C:\Windows\assembly\GAC_MSIL'
$piaExt     = Find-Interop 'Extensibility.dll' 'C:\Windows\assembly\GAC'
$piaStdole  = Find-Interop 'stdole.dll'   'C:\Windows\assembly\GAC'

if (-not $piaOutlook) { throw "No se encontro Microsoft.Office.Interop.Outlook.dll (PIA de Outlook). Instala Office con las PIAs." }
if (-not $piaOffice)  { throw "No se encontro Office.dll (Microsoft.Office.Core PIA)." }
if (-not $piaExt)     { throw "No se encontro Extensibility.dll (PIA de extensibilidad)." }
if (-not $piaStdole)  { throw "No se encontro stdole.dll (necesario para los iconos de la cinta)." }

Write-Host "csc          : $csc"
Write-Host "PIA Outlook  : $piaOutlook"
Write-Host "PIA Office   : $piaOffice"
Write-Host "PIA Extensib.: $piaExt"
Write-Host "stdole       : $piaStdole"

$sources = Get-ChildItem -Path $srcDir -Filter *.cs | Select-Object -ExpandProperty FullName
if (-not $sources) { throw "No hay archivos .cs en $srcDir" }

$refs = @(
    $piaOutlook,
    $piaOffice,
    $piaExt,
    $piaStdole,
    'System.dll',
    'System.Core.dll',
    'System.Windows.Forms.dll',
    'System.Drawing.dll',
    'mscorlib.dll'
)

$args = @(
    '/nologo',
    '/target:library',
    '/platform:anycpu',
    '/optimize+',
    '/codepage:65001',
    '/debug:pdbonly',
    ('/out:' + $outDll)
)
foreach ($r in $refs) { $args += ('/reference:' + $r) }
$args += $sources

Write-Host "`nCompilando..." -ForegroundColor Cyan
& $csc @args
if ($LASTEXITCODE -ne 0) { throw "Fallo la compilacion (codigo $LASTEXITCODE)." }

Write-Host "`nOK -> $outDll" -ForegroundColor Green
Get-Item $outDll | Format-List Name, Length, LastWriteTime
