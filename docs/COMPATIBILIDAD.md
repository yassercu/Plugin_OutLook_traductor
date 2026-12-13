# Compatibilidad

## Resumen

| Componente | Mínimo | Notas |
|------------|--------|-------|
| Windows | 7 SP1 (x86/x64) | Probado en Windows 10 Enterprise LTSC |
| .NET Framework | 4.0 | En Windows 10/11 ya viene 4.8 |
| Outlook | **2013** | Probado en **2016 (Office16)** |
| Arquitectura | 32 y 64 bits | El DLL se compila `AnyCPU` |
| Exchange | Cualquiera (incluido on-prem 2013/2016/2019) | El add-in es de cliente; no toca el servidor |

## Por qué es compatible con versiones superiores

- Se referencia la **PIA de Office 15.0** (`Microsoft.Office.Interop.Outlook 15.0.0.0`), que es la
  que está en la GAC de este equipo. Las PIAs de Office son **compatibles hacia adelante**: el mismo
  binario funciona con Outlook 2013, 2016, 2019, 2021 y Microsoft 365 (Outlook clásico).
- El add-in usa **interoperabilidad COM por interfaces** (`IDTExtensibility2` + `IRibbonExtensibility`),
  no APIs retiradas, y el **esquema RibbonX 2009/07** (válido desde Office 2010).
- Compila para **.NET Framework 4.0**, presente en todas las versiones de Windows soportadas.

## Matriz de versión de Office

| Office | Outlook clásico | Add-in funciona |
|--------|-----------------|-----------------|
| 2013 | 15.x | ✔ |
| 2016 | 16.x | ✔ (probado) |
| 2019 | 16.x | ✔ |
| 2021 (LTSC) | 16.x | ✔ |
| Microsoft 365 Apps (clásico) | 16.x | ✔ |
| **Nuevo Outlook para Windows ("Monarch")** | — | ❌ **No**: no soporta add-ins COM |

> El **nuevo Outlook para Windows** (el con interfaz web) **no carga add-ins COM**. Si la
> organización migra a ese cliente, habría que portar la solución a un *Office Add-in* (web)
> o usar la traducción nativa de Microsoft 365.

## Requisitos de red

- Acceso HTTPS (443) a `translate.googleapis.com` (y resolución DNS).
- Si hay **proxy**, debe permitir el tráfico del proceso `OUTLOOK.EXE`. El add-in usa
  `HttpWebRequest` (pila WinHTTP/WinINET del sistema), por lo que respeta el proxy del sistema.
- Firewall: no se abre ningún puerto entrante; el add-in inicia la conexión saliente.

## Consumo de recursos

- El add-in no escanea buzones ni carpetas: solo actúa **cuando el usuario pulsa una acción**.
  El único punto de fondo es el evento de categoría (paso rápido), que solo lee la categoría del
  elemento modificado.
- La traducción se cachea en `%LOCALAPPDATA%\TraductorOutlook\cache`, por lo que repetir
  *Ver traducción* o *Copiar* no vuelve a llamar a Google.
