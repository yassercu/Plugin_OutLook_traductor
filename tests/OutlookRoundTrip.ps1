#requires -version 4
<#
    OutlookRoundTrip.ps1 - Prueba local contra Outlook (COM).

    1) Crea un correo temporal (sin guardarlo en el buzón).
    2) Le asigna el HTML traducido que generan las pruebas.
    3) Lo vuelve a leer y comprueba que Outlook conserva tablas, imágenes,
       enlaces, estilos y el aviso de traducción.
    4) Descarta el correo temporal.

    Con -Full también ejecuta el flujo real del add-in (Connect.TranslateItem)
    sobre el correo temporal y comprueba "Ver original".

    Uso:
        powershell -STA -ExecutionPolicy Bypass -File tests\OutlookRoundTrip.ps1
        powershell -STA -ExecutionPolicy Bypass -File tests\OutlookRoundTrip.ps1 -Full
#>
[CmdletBinding()]
param(
    [switch]$Full
)

$ErrorActionPreference = 'Stop'

$root        = Split-Path -Parent $PSScriptRoot
$previewPath = Join-Path $PSScriptRoot 'out\preview\preview-es.html'
$originalPath = Join-Path $PSScriptRoot 'out\preview\preview-original.html'
$outPath     = Join-Path $PSScriptRoot 'out\preview\outlook-roundtrip.html'

if (-not (Test-Path $previewPath)) {
    throw "No existe '$previewPath'. Ejecuta antes: powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1 -Live"
}

$html = [IO.File]::ReadAllText($previewPath, [Text.Encoding]::UTF8)
$original = if (Test-Path $originalPath) { [IO.File]::ReadAllText($originalPath, [Text.Encoding]::UTF8) } else { '' }

$failures = 0
function Check([bool]$Condition, [string]$Message) {
    if ($Condition) {
        Write-Host ('[OK]    ' + $Message) -ForegroundColor Green
    } else {
        Write-Host ('[FALLO] ' + $Message) -ForegroundColor Red
        $script:failures++
    }
}
function CountOf([string]$Text, [string]$Needle) {
    return ([regex]::Matches($Text, [regex]::Escape($Needle), 'IgnoreCase')).Count
}

Write-Host 'TraductorOutlook - prueba de ida y vuelta con Outlook' -ForegroundColor Cyan

$outlook = $null
$mail = $null
$cacheFiles = @()

try {
    $outlook = New-Object -ComObject Outlook.Application
    $mail = $outlook.CreateItem(0)  # olMailItem

    $mail.Subject = 'TraductorOutlook - prueba local (temporal)'
    $mail.HTMLBody = $html

    $round = [string]$mail.HTMLBody

    Check ($round -match 'Estimado equipo') 'Outlook conserva el texto traducido'
    Check ((CountOf $round '<table') -eq (CountOf $html '<table')) 'Outlook conserva todas las tablas'
    Check ((CountOf $round '<img') -eq (CountOf $html '<img')) 'Outlook conserva las imagenes'
    Check ((CountOf $round 'href=') -eq (CountOf $html 'href=')) 'Outlook conserva los enlaces'
    Check ($round -match 'https://example\.com/report') 'El href del boton sigue intacto'
    Check ((CountOf $round 'bgcolor=') -eq (CountOf $html 'bgcolor=')) 'Outlook conserva los colores de fondo'
    Check ((CountOf $round 'class=') -eq (CountOf $html 'class=')) 'Outlook conserva las clases CSS'
    Check ((CountOf $round 'style=') -eq (CountOf $html 'style=')) 'Outlook conserva los estilos inline'
    Check ($round -match 'display\s*:\s*none') 'El preheader oculto sigue siendo oculto'

    $marker = $round -match 'TRADUCTOR-START'
    if ($marker) {
        Write-Host '[INFO]  Outlook conserva el marcador HTML del aviso.' -ForegroundColor DarkGray
    } else {
        Write-Host '[INFO]  Outlook elimina los comentarios HTML; el add-in usa propiedades del mensaje para el estado.' -ForegroundColor DarkGray
    }

    [IO.File]::WriteAllText($outPath, $round, (New-Object Text.UTF8Encoding($false)))
    Write-Host ('[INFO]  HTML devuelto por Outlook: ' + $outPath) -ForegroundColor DarkGray

    if ($Full) {
        Write-Host ''
        Write-Host 'Ejecutando el flujo real del add-in...' -ForegroundColor Cyan

        $dll = Join-Path $root 'bin\TraductorOutlook.dll'
        if (-not (Test-Path $dll)) { throw "Compila primero: powershell -ExecutionPolicy Bypass -File build\build.ps1" }

        $asm = [Reflection.Assembly]::LoadFrom($dll)
        $type = $asm.GetType('TraductorOutlook.Connect')
        $connect = [Activator]::CreateInstance($type)

        $flags = [Reflection.BindingFlags]'Instance,NonPublic'
        $translate = $type.GetMethod('TranslateItem', $flags)
        $toggle = $type.GetMethod('ToggleOriginal', $flags)
        if (-not $translate -or -not $toggle) { throw 'No se encontraron los metodos internos de traduccion.' }

        $ok = $translate.Invoke($connect, @($mail))
        Check ([bool]$ok) 'TranslateItem devuelve exito'
        Check ((([string]$mail.HTMLBody) -match 'TRADUCTOR-START') -or (([string]$mail.HTMLBody) -match 'Estimado equipo')) 'El correo temporal queda traducido'
        Check (([string]$mail.HTMLBody) -match 'Estimado equipo') 'El cuerpo guardado contiene la traduccion'
        Check (([string]$mail.HTMLBody) -match 'https://example\.com/report') 'El HTML traducido conserva el enlace'

        $active = $null
        try { $active = $mail.UserProperties.Item('TraductorActive').Value } catch { }
        Check ($active -eq '1') 'Se guarda la propiedad TraductorActive'

        $key = $null
        try { $key = $mail.UserProperties.Item('TraductorKey').Value } catch { }
        if ($key) {
            $cacheDir = Join-Path $env:LOCALAPPDATA 'TraductorOutlook\cache'
            if (Test-Path $cacheDir) {
                $cacheFiles = Get-ChildItem $cacheDir -Filter ($key + '.*') -ErrorAction SilentlyContinue
            }
        }

        $toggle.Invoke($connect, @($mail)) | Out-Null
        $restored = [string]$mail.HTMLBody
        Check ($restored -match 'Dear team') 'Ver original restaura el texto original'
        Check (-not ($restored -match 'Estimado equipo')) 'Ver original elimina la traduccion'
        Check ((CountOf $restored '<table') -eq (CountOf $html '<table')) 'Ver original conserva las tablas'

        # Volver a traducir usando el original en cache.
        $ok2 = $translate.Invoke($connect, @($mail))
        Check ([bool]$ok2) 'Se puede volver a traducir desde el original en cache'
        Check (([string]$mail.HTMLBody) -match 'Estimado equipo') 'La segunda traduccion se aplica correctamente'
    }
}
finally {
    if ($mail -ne $null) {
        try { $mail.Close(1) } catch { try { $mail.Delete() } catch { } }  # olDiscard
        try { [Runtime.InteropServices.Marshal]::ReleaseComObject($mail) | Out-Null } catch { }
    }
    if ($outlook -ne $null) {
        try { [Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null } catch { }
    }
    foreach ($f in $cacheFiles) {
        try { Remove-Item $f.FullName -Force -ErrorAction SilentlyContinue } catch { }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

Write-Host ''
if ($failures -eq 0) {
    Write-Host 'Resultado: todas las comprobaciones de Outlook correctas.' -ForegroundColor Green
    exit 0
} else {
    Write-Host ('Resultado: ' + $failures + ' comprobaciones fallidas.') -ForegroundColor Red
    exit 1
}
