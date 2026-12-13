#requires -version 4
<#
    make-dist.ps1 - Compila el add-in y prepara el paquete de INSTALACION MANUAL
    para otro equipo:

        dist\manual\                -> DLL + instaladores de usuario + LEEME
        TraductorOutlook-Manual.zip -> solo los archivos anteriores

    Uso:
        powershell -ExecutionPolicy Bypass -File build\make-dist.ps1 -Thumbprint <SHA1>
        powershell -ExecutionPolicy Bypass -File build\make-dist.ps1 -SkipSign
#>
[CmdletBinding()]
param(
    [string]$Thumbprint,
    [switch]$SkipSign
)

$ErrorActionPreference = 'Stop'

if (-not $SkipSign -and [string]::IsNullOrWhiteSpace($Thumbprint)) {
    throw 'Specify -Thumbprint to sign the package or use -SkipSign to skip signing.'
}

$root = Split-Path -Parent $PSScriptRoot
$dist = Join-Path $root 'dist'
$packageDir = Join-Path $dist 'manual'
$bin  = Join-Path $root 'bin'

if (-not (Test-Path $dist)) { New-Item -ItemType Directory -Path $dist | Out-Null }

# 1) Compilar
& (Join-Path $PSScriptRoot 'build.ps1')

$srcDll = Join-Path $bin 'TraductorOutlook.dll'
if (-not (Test-Path $srcDll)) { throw 'No se genero TraductorOutlook.dll.' }

# 1b) Firmar el DLL con el certificado seleccionado por quien empaqueta.
if (-not $SkipSign) {
    $signer = Join-Path $PSScriptRoot 'sign.ps1'
    if (-not (Test-Path $signer)) { throw "No se encontró el script de firma: $signer" }
    & $signer -File $srcDll -Thumbprint $Thumbprint
}

# 2) Crear el paquete manual desde fuentes del repositorio, sin arrastrar archivos antiguos de dist
if (Test-Path $packageDir) { Remove-Item -Path $packageDir -Recurse -Force }
New-Item -ItemType Directory -Path $packageDir | Out-Null
Copy-Item -Path $srcDll -Destination (Join-Path $packageDir 'TraductorOutlook.dll') -Force
Copy-Item -Path (Join-Path $PSScriptRoot 'install-peruser.ps1') -Destination (Join-Path $packageDir 'Install-Traductor.ps1') -Force
Copy-Item -Path (Join-Path $PSScriptRoot 'uninstall.ps1') -Destination (Join-Path $packageDir 'Uninstall-Traductor.ps1') -Force
Copy-Item -Path (Join-Path $PSScriptRoot 'Instalar-Traductor.cmd') -Destination $packageDir -Force
Copy-Item -Path (Join-Path $PSScriptRoot 'Desinstalar-Traductor.cmd') -Destination $packageDir -Force
Copy-Item -Path (Join-Path $PSScriptRoot 'LEEME.txt') -Destination $packageDir -Force

# 3) Normalizar los .cmd a CRLF (compatibilidad con cmd.exe)
foreach ($c in Get-ChildItem -Path $packageDir -Filter *.cmd) {
    $t = [System.IO.File]::ReadAllText($c.FullName)
    $t = $t -replace "`r`n", "`n" -replace "`n", "`r`n"
    [System.IO.File]::WriteAllText($c.FullName, $t, [System.Text.Encoding]::ASCII)
}

# 4) Generar ZIP
$zip = Join-Path $root 'TraductorOutlook-Manual.zip'
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path (Join-Path $packageDir '*') -DestinationPath $zip -Force

Write-Host ''
Write-Host 'Paquete de instalacion manual listo:' -ForegroundColor Green
Write-Host "  Carpeta : $packageDir"
Write-Host "  ZIP     : $zip"
Write-Host ''
Get-ChildItem -Path $packageDir | Sort-Object Name | Format-Table Name, Length -AutoSize
Get-Item $zip | Format-Table Name, Length, LastWriteTime -AutoSize
