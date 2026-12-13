# Pruebas locales

Este directorio contiene el arnés de pruebas del motor de traducción HTML y del add-in.

## Comandos

```powershell
# Pruebas deterministas, sin red
powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1

# Pruebas + traducción real con Google del correo de ejemplo
powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1 -Live

# Pruebas + traducción real de los HTML originales que Outlook dejó en la caché
powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1 -Cache

# Un HTML concreto
powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1 -File "C:\ruta\correo.html"
```

> **Privacidad:** `-Live` solo envía el fixture sintético del proyecto a Google. `-Cache`
> lee hasta 10 mensajes reales en caché y envía a Google el texto visible traducible de sus
> cuerpos; no lo ejecutes con datos confidenciales salvo que la política de tu organización
> lo permita. Revisa el registro de diagnóstico antes de compartirlo.

La prueba `-Live` genera:

- `tests\out\preview\preview-original.html`
- `tests\out\preview\preview-es.html`
- `tests\out\preview\preview-index.html` (original y traducción lado a lado)

## Qué cubre

| Prueba | Qué valida |
|--------|------------|
| Estructura y formato | Tablas, atributos, imágenes, `<a>`, `<style>`, `<script>` y `<pre>` intactos |
| Formato inline | `<b>`, `<i>`, enlaces y puntuación dentro de la misma frase |
| Contenido oculto | Preheaders `display:none`, `visibility:hidden`, `notranslate`, comentarios |
| Entidades | `&nbsp;`, `&amp;`, acentos y espacios alrededor del texto |
| Recuperación | Si Google pierde los marcadores, se traduce nodo a nodo |
| Aviso superior | Inserción, metadatos y `StripBlock` exacto |
| HTML mal formado | Etiquetas sin cerrar y `<` suelto |
| Lotes | Correos largos divididos en varias peticiones |
| Cancelación | Token cancelado sin excepción |
| Cinta | XML válido, ids únicos, sin `label` + `getLabel`, callbacks existentes |
| Google real | Endpoint POST, marcadores conservados y correo de ejemplo traducido |
| Caché real | Los `.orig.html` de Outlook conservan su estructura tras traducir |

## Prueba manual con Outlook

`OutlookRoundTrip.ps1` crea un correo temporal y lo descarta (no lo guarda en el buzón):

```powershell
powershell -STA -ExecutionPolicy Bypass -File tests\OutlookRoundTrip.ps1
```

Con `-Full` ejecuta además el flujo real `Connect.TranslateItem` y `ToggleOriginal`.

> Si Outlook tiene activada la protección de acceso programático, mostrará un aviso y la
> prueba esperará confirmación. En ese caso, ejecútala manualmente con Outlook en primer plano
> o pulsa «Permitir» cuando Outlook lo solicite.

## Notas

- `-Cache` lee `.orig.html` locales y comprueba la estructura del resultado, pero para ello
  realiza traducciones reales con Google; no guarda el resultado traducido de esos mensajes.
- `TranslationMemory` se desactiva durante las pruebas para no contaminar la memoria real.
