# YssR traductor de correos

Add-in COM para **Microsoft Outlook** que traduce correos con **Google Translate**
**sin destruir el diseño original**. La traducción se aplica **en sitio**: se sustituyen
únicamente los textos del cuerpo del correo, conservando tablas, imágenes, enlaces, colores,
tipografías, estilos inline y el HTML original.

- **Traducción en contexto**: el correo se envía a Google por bloques con marcadores internos,
  de modo que el traductor ve frases completas y no fragmentos aislados.
- **Aviso superior minimalista** con idioma detectado, idioma destino, recuento de palabras,
  tiempo de lectura y fecha. El diseño del correo queda intacto debajo.
- **Botón en la cinta** (grupo *Traducción* en *Inicio* y en la ventana de lectura).
- **Menú contextual** (clic derecho sobre el correo): Traducir / Ver original / Copiar / Escuchar.
- **Estado en la cinta**: indica si el correo está traducido, el par de idiomas y permite
  *Ver original* / *Ver traducción* al instante (sin volver a llamar a Google).
- **Panel de progreso cancelable** mientras se traduce un correo largo.
- **Memoria de traducción local** para no repetir peticiones de firmas, avisos legales y textos
  ya traducidos.
- **Paso rápido** (Quick Step) mediante categoría marcador — ver guía.
- Traducción **de destino en español** (configurable) con detección automática del idioma origen.
- Funciona **sin depender del servidor Exchange** (solo necesita salida a Internet a Google) y se
  puede **desplegar en el dominio** por GPO.

## Vista previa

![Bandeja de Outlook con la cinta de traducción y un mensaje traducido](docs/images/outlook-main-preview.png)

![Mensaje abierto en Outlook con las acciones de traducción](docs/images/outlook-message-preview.png)

*Maquetas ilustrativas con contenido ficticio; no son capturas de un buzón real.*

---

## Estructura del proyecto

```
TraductorOutlook\
├─ src\                     Código C# del add-in
│  ├─ Connect.cs            IDTExtensibility2 + IRibbonExtensibility + lógica
│  ├─ HtmlTranslation.cs    Motor de traducción en sitio (solo nodos de texto del body)
│  ├─ GoogleTranslator.cs   Motor de traducción (endpoint público de Google, sin clave, POST)
│  ├─ TranslationHtml.cs    Aviso superior moderno + conversión HTML<->texto
│  ├─ TranslationMemory.cs  Memoria local de traducciones (firmas y textos repetidos)
│  ├─ ProgressForm.cs       Panel de progreso cancelable
│  ├─ RibbonXml.cs          Definición de la cinta (RibbonX)
│  ├─ LanguageCatalog.cs    Idiomas soportados
│  ├─ Settings.cs           Preferencias (HKCU) y caché local
│  ├─ IconFactory.cs        Iconos de los botones (dibujados en tiempo de ejecución)
│  ├─ Logger.cs             Log de diagnóstico
│  └─ AssemblyInfo.cs
├─ build\
│  ├─ build.ps1             Compila con csc.exe (NO requiere Visual Studio)
│  ├─ sign.ps1              Firma el DLL con un certificado elegido explícitamente
│  ├─ make-dist.ps1         Genera el paquete manual limpio (dist\manual + ZIP)
│  ├─ Instalar-Traductor.cmd  Lanzador del instalador manual
│  ├─ Desinstalar-Traductor.cmd
│  ├─ LEEME.txt              Instrucciones y aviso de privacidad del paquete
│  ├─ install-peruser.ps1   Registra para el usuario actual (HKCU, sin admin)
│  ├─ uninstall.ps1         Desinstala (usuario actual)
│  ├─ install-allusers.ps1  Registra para todos los usuarios (HKLM, requiere admin)
│  └─ uninstall-allusers.ps1
├─ docs\
│  ├─ GUIA-USUARIO.md       Cómo se usa
│  ├─ tutorial-cliente\      Fuente HTML de la guía (editable)
│  └─ COMPATIBILIDAD.md     Versiones de Outlook/Office soportadas
└─ tests\                   Pruebas locales (motor HTML, Google real, caché Outlook)
```

Los archivos internos de despliegue, registros, copias de seguridad, PDFs para clientes y
artefactos compilados se excluyen de este repositorio público.

---

## Requisitos

- Windows 7 SP1 o superior (probado en Windows 10 LTSC).
- **.NET Framework 4.x** (incluido en Windows 10/11).
- Office con Outlook 2013 o superior (probado en **Office 2016**).
- Salida a Internet (HTTPS/443) hacia `translate.googleapis.com`.

No requiere Visual Studio: se compila con el `csc.exe` que ya incluye Windows.

---

## Compilar e instalar (un equipo)

```powershell
# 1) Compilar
powershell -ExecutionPolicy Bypass -File C:\TraductorOutlook\build\build.ps1

# 2) Instalar para el usuario actual (sin admin)
powershell -ExecutionPolicy Bypass -File C:\TraductorOutlook\build\install-peruser.ps1

# 3) Reiniciar Outlook -> aparece el grupo "Traducción" en Inicio / Mensaje
```

Para desinstalar:

```powershell
powershell -ExecutionPolicy Bypass -File C:\TraductorOutlook\build\uninstall.ps1
```

Para **todos los usuarios del equipo** (ejecutar como Administrador):

```powershell
powershell -ExecutionPolicy Bypass -File C:\TraductorOutlook\build\install-allusers.ps1
```

---

## Pruebas locales

El proyecto incluye un arnés de pruebas que compila el motor junto con los fuentes y valida:

- que las etiquetas, atributos, estilos, tablas, imágenes, enlaces y comentarios no cambian;
- que solo se traducen los textos visibles del `body` (no scripts, estilos, preheaders ocultos,
  bloques `pre/code` ni elementos `notranslate`);
- espacios, entidades HTML, HTML mal formado, lotes largos, cancelación y recuperación;
- el XML de la cinta y que todos los callbacks existan;
- una traducción real con Google del correo de ejemplo (`tests\fixtures\newsletter.html`);
- opcionalmente, los HTML originales que Outlook haya dejado en la caché local (hasta 10).

```powershell
# Pruebas rápidas (sin red)
powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1

# Pruebas + traducción real con Google
powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1 -Live

# AVISO: traduce con Google texto de hasta 10 mensajes reales en caché
powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1 -Cache

# Un HTML concreto
powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1 -File "C:\ruta\correo.html"
```

La vista previa del correo traducido se genera en
`tests\out\preview\preview-index.html` (original y traducción uno al lado del otro).

`-Live` utiliza un fixture sintético. `-Cache` puede enviar a Google texto visible de
mensajes reales en la caché; ejecútalo solo si la política de tu organización lo permite.
Revisa los registros antes de compartirlos.

> La prueba automática contra Outlook (`tests\OutlookRoundTrip.ps1 -Full`) crea un correo
> temporal y lo descarta. Si Outlook tiene activada la protección de acceso programático,
> mostrará un aviso y la prueba esperará confirmación; en ese caso conviene ejecutarla
> manualmente con Outlook en primer plano.

---

## Instalación manual en OTRO equipo (sin dominio, sin admin)

Genera el paquete limpio en **`dist\manual\`** y el archivo **`TraductorOutlook-Manual.zip`**
con `build\make-dist.ps1`:

1. Copia solo `dist\manual` o descomprime el ZIP en el equipo destino; no distribuyas otros
   archivos que puedan existir en `dist`.
2. Cierra Outlook.
3. Doble clic en **`Instalar-Traductor.cmd`**.
   - Instala **solo para el usuario actual** (HKCU), **sin permisos de administrador**.
   - Copia el DLL a `%LOCALAPPDATA%\TraductorOutlook\bin` y registra el add-in.
4. Abre Outlook → pestaña **Inicio** → grupo **Traducción** (o clic derecho sobre el correo).

Para desinstalar: doble clic en **`Desinstalar-Traductor.cmd`**.

Requisitos del equipo destino: Windows + .NET Framework 4.5+, Outlook 2013 o superior
(32/64 bits) y Office con "soporte de programabilidad .NET" (los PIAs, que vienen por defecto).
El instalador comprueba .NET y los PIAs y avisa si faltan.

Regenerar el paquete tras cambiar el código:

```powershell
powershell -ExecutionPolicy Bypass -File C:\TraductorOutlook\build\make-dist.ps1 -Thumbprint "REPLACE_WITH_CERTIFICATE_THUMBPRINT"
# O crear explícitamente un paquete sin firma:
powershell -ExecutionPolicy Bypass -File C:\TraductorOutlook\build\make-dist.ps1 -SkipSign
```

---

## Despliegue en dominio

Los scripts y parámetros específicos de despliegue en dominio no se distribuyen en este
repositorio público. Para generar un paquete de instalación local, consulta la sección anterior.

---

## Notas técnicas

- **¿Por qué un add-in y no VBA?** Outlook **no permite personalizar la cinta con VBA**; el botón
  en la cinta obliga a usar un add-in (COM/VSTO). El add-in se compila aquí sin Visual Studio.
- **Registro crítico (`RuntimeVersion`).** Al registrar el CLSID se escribe
  `RuntimeVersion = v4.0.30319` en `...\InprocServer32`. Es **imprescindible**: sin ese valor,
  `mscoree` resuelve al CLR **v2** que Office puede tener ya cargado y la activación de un
  ensamblado **.NET 4** falla con `0x8013101B` → Outlook **no carga el add-in** (deja
  `LoadBehavior` en 2 y no genera log). Los instaladores actuales ya lo incluyen.
- **Iconos.** Se dibujan en tiempo de ejecución con GDI+ (`src\IconFactory.cs`) y se entregan a
  Office mediante el callback `getImage` (`GetIcon`). La conversión a `IPictureDisp` usa
  `stdole.dll`. Así no dependemos de `imageMso` (que varía entre versiones de Office) ni de
  ficheros de imagen externos. Iconos: globo (Traducir), flecha (Ver original), hojas (Copiar),
  altavoz (Escuchar).
- **Cómo se traduce sin perder el formato.** `HtmlTranslation.cs` tokeniza el HTML, se queda
  con los nodos de texto que están dentro del `body` (fuera de `script`, `style`, `head`, `pre`,
  `code`, `textarea`, `svg`, elementos ocultos y `notranslate`) y los sustituye por su traducción.
  Las etiquetas, atributos y estilos no se tocan. Para no traducir frases sueltas se agrupan los
  nodos en lotes con marcadores internos (`[[TRZ…_n]]`) que Google conserva; si por lo que sea
  los perdiera, el motor reintenta nodo a nodo.
- El aviso superior es **presentacional** y mínimo (idioma, palabras, fecha). Outlook elimina los
  scripts de los correos, así que las acciones (ver original, copiar, escuchar, cambiar idioma)
  se ofrecen en la **cinta** y en el **menú contextual**, no como botones dentro del HTML.
- El **original** se guarda en `%LOCALAPPDATA%\TraductorOutlook\cache` (`*.orig.html`) y el HTML
  traducido en `*.trad.html`, para alternar *Ver original / Ver traducción* al instante.
- La **memoria de traducción** vive en `%LOCALAPPDATA%\TraductorOutlook\cache\memory.tsv` y evita
  repetir peticiones de firmas y avisos legales.
- El estado del mensaje (*traducido*, idioma, clave de caché) se guarda como **propiedades de
  usuario** del propio correo (`TraductorActive`, `TraductorReady`, `TraductorKey`,
  `TraductorTarget`, `TraductorSource`, `TraductorWhen`). Los nombres no llevan `_` ni `[]`
  porque Outlook no los admite.
- Log de diagnóstico en `%LOCALAPPDATA%\TraductorOutlook\log.txt`.

### Dos trampas de RibbonX/Outlook (ya resueltas en este código)

- **No mezclar `label` con `getLabel` en el mismo control.** Si un `<button>` declara a la vez
  `label="..."` y `getLabel="..."`, Office **descarta por completo** la personalización de esa
  cinta (el grupo desaparece, sin error visible). El botón *Ver original / Ver traducción* usa
  solo `getLabel` (sin `label` estático). Lo mismo aplica a `getEnabled`/`getItemLabel`, etc.
- **Los nombres de propiedades de usuario de Outlook no pueden contener `[`, `]`, `_` ni `#`.**
  Por eso las propiedades internas se llaman `TraductorKey`, `TraductorActive`, `TraductorReady`,
  `TraductorTarget`, `TraductorSource` y `TraductorWhen` (sin guion bajo). Un nombre inválido hace
  que el guardado falle con `COMException` y rompe *Ver original*, *Copiar* y *Escuchar*.

## Privacidad y datos

Al traducir, el complemento envía a Google por HTTPS el texto visible del cuerpo que necesita
traducción. Los encabezados del mensaje y los adjuntos no forman parte de esa solicitud; si el
cuerpo incluye datos personales, comerciales o confidenciales, también se envían. Usa el
complemento solo si esto está permitido por la política de tu organización.

El original y el HTML traducido se guardan en la carpeta local
`%LOCALAPPDATA%\TraductorOutlook\cache` sin cifrar. La memoria de traducción `memory.tsv`
codifica sus valores en Base64, que es reversible y no constituye cifrado. El registro de
diagnóstico se guarda en `%LOCALAPPDATA%\TraductorOutlook\log.txt`; revísalo antes de compartirlo.
