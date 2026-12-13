#requires -version 4
<#
    run-tests.ps1 - Compila y ejecuta las pruebas locales del motor de traduccion HTML.

    Uso:
        powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1
        powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1 -Live   # incluye Google real
#>
[CmdletBinding()]
param(
    [switch]$Live,
    [switch]$Cache,
    [string]$File
)

$ErrorActionPreference = 'Stop'

$root   = Split-Path -Parent $PSScriptRoot
$srcDir = Join-Path $root 'src'
$testDir = $PSScriptRoot
$outDir = Join-Path $testDir 'out'
$exe    = Join-Path $outDir 'TraductorTests.exe'

if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }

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

$csc = @(
    "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe",
    "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\csc.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $csc) { throw "No se encontro csc.exe (.NET Framework 4)." }

$piaOutlook = Find-Interop 'Microsoft.Office.Interop.Outlook.dll' 'C:\Windows\assembly\GAC_MSIL'
$piaOffice  = Find-Interop 'Office.dll'   'C:\Windows\assembly\GAC_MSIL'
$piaExt     = Find-Interop 'Extensibility.dll' 'C:\Windows\assembly\GAC'
$piaStdole  = Find-Interop 'stdole.dll'   'C:\Windows\assembly\GAC'

$refs = @(
    'System.dll',
    'System.Core.dll',
    'System.Windows.Forms.dll',
    'System.Drawing.dll',
    'System.Xml.dll',
    'mscorlib.dll'
)
if ($piaOutlook) { $refs += $piaOutlook }
if ($piaOffice)  { $refs += $piaOffice }
if ($piaExt)     { $refs += $piaExt }
if ($piaStdole)  { $refs += $piaStdole }

$sources = @()
$sources += Get-ChildItem -Path $srcDir -Filter *.cs | Select-Object -ExpandProperty FullName
$sources += Get-ChildItem -Path $testDir -Filter *.cs | Select-Object -ExpandProperty FullName
if (-not $sources) { throw "No hay archivos .cs para compilar." }

$cscArgs = @(
    '/nologo',
    '/target:exe',
    '/platform:anycpu',
    '/optimize+',
    '/codepage:65001',
    ('/out:' + $exe)
)
foreach ($r in $refs) { $cscArgs += ('/reference:' + $r) }
$cscArgs += $sources

Write-Host "Compilando pruebas..." -ForegroundColor Cyan
& $csc @cscArgs
if ($LASTEXITCODE -ne 0) { throw "Fallo la compilacion de pruebas (codigo $LASTEXITCODE)." }

$runArgs = @()
if ($Live) { $runArgs += '--live' }
if ($Cache) { $runArgs += '--cache' }
if ($File) { $runArgs += '--file'; $runArgs += $File }

Write-Host "Ejecutando pruebas..." -ForegroundColor Cyan
& $exe @runArgs
exit $LASTEXITCODE
