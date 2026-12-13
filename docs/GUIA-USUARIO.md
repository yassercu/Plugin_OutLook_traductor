# Guía de usuario — YssR traductor de correos

## Dónde está

Al leer un correo, en la cinta verás el grupo **Traducción** (en la ventana del mensaje, en la
pestaña **Mensaje**; en la lista de correos, en la pestaña **Inicio**, al principio, justo después
de **Nuevo correo**). Las mismas acciones están en el **clic derecho** sobre el correo.

Grupo **Traducción**: `Traducir` · `Ver original` · `Copiar` · `Escuchar` · `Idioma` · estado.

## Botones

| Botón | Qué hace |
|-------|----------|
| **Traducir** (cambia a **Actualizar** si el correo ya está traducido) | Traduce el correo al idioma destino **conservando todo el diseño**: tablas, imágenes, enlaces, colores, tipografías y estilos. Solo cambian los textos del cuerpo. |
| **Ver original / Ver traducción** | Alterna al instante entre el correo original y la traducción guardada. No vuelve a llamar a Google. |
| **Copiar** | Copia el texto traducido al portapapeles (sin el aviso superior ni los textos ocultos). |
| **Escuchar** | Lee la traducción en voz alta con la voz del sistema (SAPI). |
| **Idioma** | Cambia el idioma de destino (por defecto **Español**). Si el correo ya está traducido, se actualiza automáticamente al nuevo idioma. |
| **Estado** | Muestra si el correo está traducido y el par de idiomas (por ejemplo `Traducido · EN → ES`). |

> **Ver original**, **Copiar** y **Escuchar** solo están activos cuando el mensaje ya tiene
> traducción. Hasta entonces aparecen en gris; pulsa **Traducir** y se activan.

## Cómo se ve la traducción dentro del correo

La traducción **no sustituye el correo por texto plano**: se aplica sobre el propio HTML, de modo
que el correo se ve igual que el original pero en el idioma de destino. Arriba se añade un aviso
discreto:

```
┌────────────────────────────────────────────────────────────────────────────┐
│ ▌ TRADUCCIÓN AUTOMÁTICA  [ES]                                              │
│   Inglés → Español · 412 palabras · ~2 min de lectura · Formato original   │
│   conservado · 07/12/2026 10:30              Volver al original: grupo     │
│                                              Traducción · Ver original     │
└────────────────────────────────────────────────────────────────────────────┘
   El correo completo, con su diseño original, aparece justo debajo.
```

- Se conservan **tablas, imágenes, botones, enlaces, colores y estilos**.
- Los **textos ocultos** (preheader de vista previa) y los bloques de código **no se traducen**.
- El **texto de las imágenes** (logos, carteles) no se puede modificar: forma parte de la imagen.
- Para volver al original, pulsa **Ver original**. Para volver a ver la traducción, el mismo botón.

## Redactar (correo nuevo o respuesta)

En la ventana de redacción el grupo **Traducción** ofrece:

- **Traducir selección**: traduce lo que tengas seleccionado y **sustituye** el texto por la traducción.
- **Traducir y copiar**: traduce lo seleccionado y lo deja en el portapapeles sin tocar el mensaje.

## Paso rápido (Quick Step)

Outlook **no permite** que un botón de *Paso rápido* ejecute directamente el código del add-in,
así que se usa una categoría marcador. Configúralo una vez:

1. En la cinta **Inicio** → grupo *Paso rápido* → **Crear nuevo**.
2. **Acción** → elige **Categorizar** → **Nueva categoría** con el nombre exacto **`Traducir`**
   (color a tu gusto) → marcar la casilla.
3. Nombra el paso rápido, por ejemplo **Traducir correo**, y guarda.
4. Cuando quieras traducir: selecciona el correo y pulsa el paso rápido. El add-in detecta la
   categoría, la elimina y **aplica la traducción dentro del mensaje** automáticamente.

> La categoría debe llamarse exactamente `Traducir`. El add-in la consume y la quita sola.

## Preguntas frecuentes

- **¿Modifica mi correo?** Sí: la traducción se aplica **dentro del propio mensaje** y se guarda en
  él, para que quede a mano. El texto original se guarda en la caché local y **Ver original** lo
  restaura tal cual estaba.
- **¿Se pierde el formato?** No. El motor cambia solo los textos del cuerpo; el resto del HTML
  (tablas, imágenes, estilos, enlaces) queda intacto.
- **¿Por qué unas palabras siguen en inglés?** Porque forman parte de una imagen o son nombres
  propios que Google conserva. Los textos ocultos de vista previa tampoco se traducen.
- **Quiero volver al original permanentemente.** Pulsa **Ver original** y guarda/cierra el correo.
- **El correo ya estaba en español.** El aviso indicará «Sin cambios de idioma» y el contenido
  se mantiene.
- **Idioma por defecto.** Español. Se puede cambiar por usuario desde el desplegable **Idioma**.
- **¿Tarda mucho?** Los correos normales tardan menos de un segundo. En correos largos aparece un
  panel de progreso con botón **Cancelar**. Las firmas y textos repetidos se recuerdan localmente.

## Privacidad y datos

Al traducir, se envía a Google por HTTPS el texto visible del cuerpo que necesita traducción.
Los encabezados y adjuntos no forman parte de esa solicitud, pero los datos personales o
empresariales incluidos en el cuerpo también se transmiten. Usa el complemento solo si la
política de tu organización lo permite.

El original y el HTML traducido se guardan sin cifrar en
`%LOCALAPPDATA%\TraductorOutlook\cache`. La memoria de traducción `memory.tsv` usa Base64,
que es reversible y no constituye cifrado. El registro de diagnóstico está en
`%LOCALAPPDATA%\TraductorOutlook\log.txt`; revísalo antes de compartirlo.

## Si algo no funciona

- **No aparece el grupo Traducción.** Reinicia Outlook. Si sigue sin aparecer, revisa
  `%LOCALAPPDATA%\TraductorOutlook\log.txt` y que el add-in esté en
  `Archivo → Opciones → Complementos → Complementos COM`.
  - Si en `%LOCALAPPDATA%\TraductorOutlook\log.txt` **no hay nada** (el add-in nunca arrancó) y en
    el registro `HKCU\Software\Microsoft\Office\Outlook\Addins\TraductorOutlook.Connect` el
    `LoadBehavior` quedó en **2**, casi siempre es porque falta el valor **`RuntimeVersion`** en
    `HKCU\Software\Classes\CLSID\{B7C2E9A4-3F1D-4A6E-9C2B-8D5F1E0A7B34}\InprocServer32`.
    Debe valer **`v4.0.30319`**. Vuelve a ejecutar
    `build\install-peruser.ps1` (ya lo escribe) y reinicia Outlook.
- **"No se pudo obtener la traducción".** Sin salida a Internet/443 hacia `translate.googleapis.com`,
  o un proxy que la bloquea.
- **No se puede restaurar el original.** La caché local
  (`%LOCALAPPDATA%\TraductorOutlook\cache`) se ha borrado o el correo se movió de equipo. Vuelve a
  traducir desde el mensaje original.
