using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

namespace TraductorOutlook.Tests
{
    internal static class TestProgram
    {
        private static int passed;
        private static int failed;
        private static readonly List<string> failures = new List<string>();

        private static readonly Dictionary<string, string> Words =
            new Dictionary<string, string>(StringComparer.Ordinal)
        {
            { "Hello", "Hola" }, { "hello", "hola" },
            { "World", "Mundo" }, { "world", "mundo" },
            { "Dear", "Estimado" }, { "team", "equipo" },
            { "Please", "Por favor" }, { "please", "por favor" },
            { "review", "revise" }, { "the", "el" }, { "The", "El" },
            { "attached", "adjunto" }, { "report", "informe" },
            { "before", "antes de" }, { "Friday", "viernes" },
            { "This", "Este" }, { "this", "este" }, { "is", "es" },
            { "a", "un" }, { "test", "prueba" },
            { "Second", "Segundo" }, { "paragraph", "párrafo" },
            { "link", "enlace" }, { "again", "otra vez" },
            { "Best", "Atentamente" }, { "regards", "saludos" },
            { "Open", "Abrir" }
        };

        private static int Main(string[] args)
        {
            try { Console.OutputEncoding = Encoding.UTF8; } catch { }

            bool live = false;
            string file = null;
            bool cache = false;
            for (int i = 0; i < args.Length; i++)
            {
                if (string.Equals(args[i], "--live", StringComparison.OrdinalIgnoreCase)) live = true;
                if (string.Equals(args[i], "--cache", StringComparison.OrdinalIgnoreCase)) cache = true;
                if (string.Equals(args[i], "--file", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                {
                    file = args[i + 1];
                    i++;
                }
            }

            TranslationMemory.Enabled = false;

            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string outDir = Path.Combine(baseDir, "preview");
            string fixture = Path.GetFullPath(Path.Combine(baseDir, "..", "fixtures", "newsletter.html"));
            Directory.CreateDirectory(outDir);

            Console.WriteLine("TraductorOutlook - pruebas locales");
            Console.WriteLine("Salida: " + outDir);
            Console.WriteLine();

            Run("Estructura y formato intactos", TestStructure);
            Run("Formato inline y enlaces", TestInlineFormatting);
            Run("Scripts, estilos ocultos y no traducibles", TestSkips);
            Run("Espacios y entidades HTML", TestWhitespaceAndEntities);
            Run("Recuperacion si el traductor pierde marcadores", TestFallback);
            Run("Aviso superior y restauracion exacta", TestBanner);
            Run("HTML mal formado", TestMalformed);
            Run("Correo largo por lotes", TestChunking);
            Run("Cancelacion", TestCancellation);
            Run("Codificacion de texto", TestEncoding);
            Run("Cache de HTML traducido", TestCache);
            Run("XML de la cinta y callbacks", TestRibbon);

            if (live)
                Run("Traduccion real con Google + correo de ejemplo", delegate { TestLiveGoogle(fixture, outDir); });
            else
                Console.WriteLine("[SKIP] Traduccion real con Google (usa --live)");

            if (!string.IsNullOrEmpty(file))
                Run("Archivo HTML real: " + Path.GetFileName(file), delegate { TestRealFile(file, true); });

            if (cache)
                Run("Cache real de Outlook", delegate { TestRealCache(); });

            Console.WriteLine();
            Console.WriteLine("Resultado: " + passed + " correctas, " + failed + " fallidas.");
            if (failed > 0)
            {
                Console.WriteLine();
                foreach (string f in failures) Console.WriteLine("FALLO: " + f);
                return 1;
            }
            return 0;
        }

        // =====================================================================
        //  Pruebas
        // =====================================================================

        private static void TestStructure()
        {
            string html =
                "<!DOCTYPE html><html><head><title>Hello world</title><style>.x{color:red}</style></head>" +
                "<body bgcolor=\"#ffffff\">" +
                "<table width=\"600\" border=\"0\" cellpadding=\"0\" cellspacing=\"0\" style=\"border-collapse:collapse\">" +
                "<tr><td style=\"padding:10px;font-family:Arial\">" +
                "<p style=\"color:#333333\">Hello <b>world</b>!</p>" +
                "<a href=\"https://example.com/?a=1&amp;b=2\" style=\"color:#2563eb\">link</a>" +
                "</td></tr></table>" +
                "<img src=\"logo.png\" alt=\"Hello world\" width=\"120\">" +
                "<script>var x = 'Hello world';</script>" +
                "<pre>Hello world</pre>" +
                "</body></html>";

            HtmlTranslationResult r = HtmlTranslation.Translate(html, "es", FakeProvider, CancellationToken.None);
            Check(r.Ok, "La traduccion debe completarse");
            Check(r.Html.Contains("Hola <b>mundo</b>!"), "Debe traducir el texto conservando <b>");
            Check(r.Html.Contains(">enlace</a>"), "Debe traducir el texto del enlace");
            Check(r.Html.Contains("<table width=\"600\" border=\"0\" cellpadding=\"0\" cellspacing=\"0\" style=\"border-collapse:collapse\">"),
                  "Los atributos de la tabla no deben cambiar");
            Check(r.Html.Contains("<a href=\"https://example.com/?a=1&amp;b=2\" style=\"color:#2563eb\">"),
                  "El href y el estilo del enlace no deben cambiar");
            Check(r.Html.Contains("<img src=\"logo.png\" alt=\"Hello world\" width=\"120\">"),
                  "La imagen y su alt deben quedar intactos");
            Check(r.Html.Contains("var x = 'Hello world';"), "El script no debe traducirse");
            Check(r.Html.Contains("<pre>Hello world</pre>"), "El bloque pre no debe traducirse");
            Check(Count(r.Html, "<table") == 1, "Debe seguir habiendo una tabla");
            Check(Count(r.Html, "<style") == 1, "Debe seguir habiendo un style");
        }

        private static void TestInlineFormatting()
        {
            string html = "<html><body><p>Hello <b>world</b> and <i>Hello</i> <a href=\"#\">link</a>.</p></body></html>";
            HtmlTranslationResult r = HtmlTranslation.Translate(html, "es", FakeProvider, CancellationToken.None);

            Check(r.Ok, "Debe completarse");
            Check(r.Html.Contains("Hola <b>mundo</b>"), "Debe conservar <b> dentro de la frase");
            Check(r.Html.Contains("<i>Hola</i>"), "Debe conservar <i> dentro de la frase");
            Check(r.Html.Contains(">enlace</a>."), "Debe conservar el cierre del enlace y el punto");
        }

        private static void TestSkips()
        {
            string html =
                "<html><body>" +
                "<div style=\"display:none;max-height:0;overflow:hidden\">Hello hidden preheader</div>" +
                "<div class=\"notranslate\">Hello not translate</div>" +
                "<span translate=\"no\">Hello keep too</span>" +
                "<div style=\"visibility:hidden\">Hello hidden two</div>" +
                "<!-- Hello comment -->" +
                "<p>Hello visible</p>" +
                "</body></html>";

            HtmlTranslationResult r = HtmlTranslation.Translate(html, "es", FakeProvider, CancellationToken.None);

            Check(r.Ok, "Debe completarse");
            Check(r.Html.Contains("Hello hidden preheader"), "El preheader oculto no debe traducirse");
            Check(r.Html.Contains("Hello not translate"), "notranslate no debe traducirse");
            Check(r.Html.Contains("Hello keep too"), "translate=no no debe traducirse");
            Check(r.Html.Contains("Hello hidden two"), "visibility:hidden no debe traducirse");
            Check(r.Html.Contains("<!-- Hello comment -->"), "Los comentarios deben quedar intactos");
            Check(r.Html.Contains(">Hola visible<"), "El texto visible si debe traducirse");
        }

        private static void TestWhitespaceAndEntities()
        {
            string html = "<html><body><p>  Hello&nbsp;&amp;&nbsp;world  </p><p>&aacute;rbol Hello</p></body></html>";
            HtmlTranslationResult r = HtmlTranslation.Translate(html, "es", FakeProvider, CancellationToken.None);

            Check(r.Ok, "Debe completarse");
            Check(r.Html.Contains(">  Hola&nbsp;&amp;&nbsp;mundo  <"),
                  "Debe conservar espacios, &nbsp; y &amp;");
            Check(r.Html.Contains("árbol Hola"), "Debe conservar acentos y traducir solo el texto");
            Check(!r.Html.Contains("Hello&nbsp;"), "No debe quedar el texto original");
        }

        private static void TestFallback()
        {
            string html = "<html><body><p>Hello world</p><p>Second paragraph</p></body></html>";

            HtmlTranslation.TranslationProvider lossy = delegate(string text, string target, CancellationToken token)
            {
                token.ThrowIfCancellationRequested();
                if (text.IndexOf("[[", StringComparison.Ordinal) >= 0)
                {
                    return new TranslationResult
                    {
                        Ok = true,
                        Text = Regex.Replace(text, @"\[\[[^\]]*\]\]", string.Empty),
                        SourceLang = "en",
                        TargetLang = target
                    };
                }
                return new TranslationResult
                {
                    Ok = true,
                    Text = "«" + FakeTranslate(text) + "»",
                    SourceLang = "en",
                    TargetLang = target
                };
            };

            HtmlTranslationResult r = HtmlTranslation.Translate(html, "es", lossy, CancellationToken.None);

            Check(r.Ok, "Debe recuperarse aunque se pierdan los marcadores");
            Check(r.Html.Contains("«Hola mundo»"), "Debe traducir el primer parrafo nodo a nodo");
            Check(r.Html.Contains("«Segundo párrafo»"), "Debe traducir el segundo parrafo nodo a nodo");
            Check(r.Html.Contains("<p>"), "Debe conservar los parrafos");
        }

        private static void TestBanner()
        {
            string html = "<html><body><p>Hello</p></body></html>";
            HtmlTranslationResult r = HtmlTranslation.Translate(html, "es", FakeProvider, CancellationToken.None);
            Check(r.Ok, "Debe completarse");

            string banner = TranslationHtml.BuildBanner(
                "Inglés", "Español", "es", new DateTime(2026, 12, 7, 10, 30, 0), 412);

            Check(banner.Contains("Traducci&oacute;n autom&aacute;tica"), "El aviso debe tener titulo");
            Check(banner.Contains("Inglés"), "El aviso debe indicar el idioma de origen");
            Check(banner.Contains("Español"), "El aviso debe indicar el idioma destino");
            Check(banner.Contains("412"), "El aviso debe indicar el numero de palabras");
            Check(banner.Contains("07/12/2026 10:30"), "El aviso debe indicar la fecha");
            Check(banner.Contains(">ES<"), "El aviso debe mostrar el codigo de idioma");
            Check(banner.Contains("Google Translate"), "El aviso debe indicar el motor de traduccion");

            string inserted = TranslationHtml.InsertBlock(r.Html, banner);
            Check(TranslationHtml.HasBlock(inserted), "El correo debe quedar marcado como traducido");
            Check(inserted.IndexOf(banner, StringComparison.Ordinal) > inserted.IndexOf("<body", StringComparison.OrdinalIgnoreCase),
                  "El aviso debe insertarse dentro del body");
            Check(inserted.IndexOf(banner, StringComparison.Ordinal) < inserted.IndexOf("<p>", StringComparison.Ordinal),
                  "El aviso debe quedar antes del contenido");

            Check(TranslationHtml.StripBlock(inserted) == r.Html, "StripBlock debe restaurar el HTML exacto");

            string twice = TranslationHtml.InsertBlock(TranslationHtml.InsertBlock(r.Html, banner), banner);
            Check(TranslationHtml.StripBlock(twice) == r.Html, "StripBlock debe quitar avisos duplicados");

            string fragment = "<html><head><title>x</title></head><div>Hello</div></html>";
            string fragmentInserted = TranslationHtml.InsertBlock(fragment, banner);
            Check(fragmentInserted.IndexOf("</head>", StringComparison.OrdinalIgnoreCase) <
                  fragmentInserted.IndexOf(banner, StringComparison.Ordinal),
                  "Sin <body>, el aviso debe insertarse despues de </head>");

            string tricky = "<html><head><!--[if mso]><body class=\"fake\"><![endif]--></head>" +
                            "<body class=\"real\"><p>Hello</p></body></html>";
            string trickyInserted = TranslationHtml.InsertBlock(tricky, banner);
            int realBody = trickyInserted.IndexOf("<body class=\"real\">", StringComparison.OrdinalIgnoreCase);
            int bannerPos = trickyInserted.IndexOf(banner, StringComparison.Ordinal);
            Check(realBody >= 0 && realBody < bannerPos, "El aviso debe ir tras el <body> real");
            Check(bannerPos < trickyInserted.IndexOf("<p>Hello</p>", StringComparison.Ordinal),
                  "El aviso no debe insertarse dentro de un comentario condicional");
        }

        private static void TestMalformed()
        {
            string html = "<html><body><p>Hello <b>world</p><div>Hello < world</div></body></html>";
            HtmlTranslationResult r = HtmlTranslation.Translate(html, "es", FakeProvider, CancellationToken.None);

            Check(r.Ok, "Debe tolerar HTML mal formado");
            Check(r.Html.Contains("Hola "), "Debe traducir el primer texto");
            Check(r.Html.Contains("mundo"), "Debe traducir el texto en negrita sin cierre");
            Check(r.Html.Contains("Hola &lt; mundo"), "El < suelto debe quedar escapado y el texto traducido");
        }

        private static void TestChunking()
        {
            StringBuilder html = new StringBuilder("<html><body>");
            for (int i = 0; i < 120; i++)
                html.Append("<p>Hello world paragraph test ").Append(i).Append(".</p>");
            html.Append("</body></html>");

            int calls = 0;
            HtmlTranslation.TranslationProvider counting = delegate(string text, string target, CancellationToken token)
            {
                calls++;
                return FakeProvider(text, target, token);
            };

            HtmlTranslationResult r = HtmlTranslation.Translate(html.ToString(), "es", counting, CancellationToken.None);

            Check(r.Ok, "Debe completarse un correo largo");
            Check(calls >= 2, "Un correo largo debe dividirse en varios lotes (llamadas=" + calls + ")");
            Check(r.TranslatedSegments == 120, "Debe traducir los 120 parrafos (real=" + r.TranslatedSegments + ")");
            Check(Count(r.Html, "<p>") == 120, "Debe conservar los 120 parrafos");
            Check(!r.Html.Contains(">Hello world"), "No debe quedar texto sin traducir");
        }

        private static void TestCancellation()
        {
            CancellationTokenSource cts = new CancellationTokenSource();
            cts.Cancel();

            HtmlTranslationResult r = HtmlTranslation.Translate(
                "<html><body><p>Hello</p></body></html>", "es", FakeProvider, cts.Token);

            Check(!r.Ok, "La traduccion cancelada no debe marcarse como correcta");
            Check(r.Cancelled, "Debe informar de la cancelacion");
        }

        private static void TestEncoding()
        {
            Check(HtmlTranslation.EncodeText("a & b < c > d \u00a0") == "a &amp; b &lt; c &gt; d &nbsp;",
                  "EncodeText debe escapar solo lo necesario");
            Check(TranslationHtml.HtmlToText("<p>Hello&nbsp;<b>world</b></p>") == "Hello world",
                  "HtmlToText debe convertir el HTML del correo a texto");
            Check(TranslationHtml.HtmlToText("<div style=\"display:none\">Hello hidden</div><p>Hello</p>") == "Hello",
                  "HtmlToText no debe copiar el texto oculto del preheader");
        }

        private static void TestCache()
        {
            string key = "test" + Guid.NewGuid().ToString("N");
            string path = Path.Combine(Settings.DataDir, key + ".trad.html");
            try
            {
                Settings.SaveTranslatedHtml(key, "<p>Hola</p>");
                Check(Settings.LoadTranslatedHtml(key) == "<p>Hola</p>", "La cache de HTML traducido debe funcionar");
            }
            finally
            {
                try { if (File.Exists(path)) File.Delete(path); } catch { }
            }
        }

        private static void TestRibbon()
        {
            string[] names = new string[] { "MailRead", "Explorer", "MailCompose" };
            string[] callbacks = new string[]
            {
                "onLoad", "onAction", "getImage", "getLabel", "getEnabled",
                "getScreentip", "getSupertip", "getItemCount", "getItemLabel",
                "getItemID", "getSelectedItemIndex"
            };

            foreach (string name in names)
            {
                FieldInfo field = typeof(RibbonXml).GetField(
                    name, BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic);
                Check(field != null, "Debe existir RibbonXml." + name);

                string xml = (string)field.GetValue(null);
                XmlDocument doc = new XmlDocument();
                doc.LoadXml(xml);

                Dictionary<string, bool> ids = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
                foreach (XmlNode node in doc.SelectNodes("//*"))
                {
                    XmlElement el = node as XmlElement;
                    if (el == null) continue;

                    string id = el.GetAttribute("id");
                    if (!string.IsNullOrEmpty(id))
                    {
                        Check(!ids.ContainsKey(id), name + ": id duplicado «" + id + "»");
                        ids[id] = true;
                    }

                    string label = el.GetAttribute("label");
                    string getLabel = el.GetAttribute("getLabel");
                    Check(!(label.Length > 0 && getLabel.Length > 0),
                          name + ": «" + el.Name + "» no puede tener label y getLabel a la vez");

                    for (int i = 0; i < callbacks.Length; i++)
                    {
                        string value = el.GetAttribute(callbacks[i]);
                        if (string.IsNullOrEmpty(value)) continue;

                        MethodInfo method = typeof(Connect).GetMethod(
                            value, BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic);
                        Check(method != null, name + ": falta el callback " + value);
                    }
                }
            }
        }

        private static void TestLiveGoogle(string fixturePath, string outDir)
        {
            if (!File.Exists(fixturePath))
                throw new Exception("No se encuentra el fixture: " + fixturePath);

            string html = File.ReadAllText(fixturePath, Encoding.UTF8);

            // 1) El endpoint real debe conservar los marcadores de lote.
            string marked = "[[TRZTEST_0]]Hello world[[TRZTEST_1]]Please review the report before Friday.";
            TranslationResult direct = GoogleTranslator.TranslateText(marked, "es", CancellationToken.None);
            Check(direct.Ok, "Google debe responder: " + direct.Error);
            Check(direct.Text.IndexOf("Hola", StringComparison.OrdinalIgnoreCase) >= 0 ||
                  direct.Text.IndexOf("hola", StringComparison.OrdinalIgnoreCase) >= 0,
                  "Google debe traducir Hello. Respuesta: " + direct.Text);
            Check(Regex.IsMatch(direct.Text, @"\[\[\s*TRZTEST\s*[_\-\s]*\s*0\s*\]\]", RegexOptions.IgnoreCase),
                  "Google debe conservar el marcador 0. Respuesta: " + direct.Text);
            Check(Regex.IsMatch(direct.Text, @"\[\[\s*TRZTEST\s*[_\-\s]*\s*1\s*\]\]", RegexOptions.IgnoreCase),
                  "Google debe conservar el marcador 1. Respuesta: " + direct.Text);

            // 2) Traduccion completa del correo de ejemplo.
            DateTime started = DateTime.Now;
            HtmlTranslationResult r = HtmlTranslation.Translate(html, "es", CancellationToken.None);
            TimeSpan elapsed = DateTime.Now - started;

            string banner = TranslationHtml.BuildBanner(
                LanguageCatalog.NameFromCode(r.SourceLang), "Español", "es",
                DateTime.Now, r.WordCount);
            string preview = TranslationHtml.InsertBlock(r.Html, banner);

            File.WriteAllText(Path.Combine(outDir, "preview-original.html"), html, new UTF8Encoding(false));
            File.WriteAllText(Path.Combine(outDir, "preview-es.html"), preview, new UTF8Encoding(false));
            File.WriteAllText(Path.Combine(outDir, "preview-index.html"), BuildPreviewIndex(), new UTF8Encoding(false));

            Check(r.Ok, "La traduccion real debe completarse: " + r.Error);
            Check(r.TranslatedSegments >= 15, "Debe traducir varios segmentos (real=" + r.TranslatedSegments + ")");
            Check(r.Html.IndexOf(">Dear team,</p>", StringComparison.OrdinalIgnoreCase) < 0,
                  "El saludo visible debe estar traducido");
            Check(r.Html.IndexOf("Estimado", StringComparison.OrdinalIgnoreCase) >= 0 ||
                  r.Html.IndexOf("equipo", StringComparison.OrdinalIgnoreCase) >= 0,
                  "Debe aparecer la traduccion de Dear team");

            Check(Count(html, "<table") == Count(r.Html, "<table"), "El numero de tablas debe conservarse");
            Check(Count(html, "<img") == Count(r.Html, "<img"), "El numero de imagenes debe conservarse");
            Check(Count(html, "<style") == Count(r.Html, "<style"), "El numero de bloques style debe conservarse");
            Check(Count(html, "class=") == Count(r.Html, "class="), "Las clases CSS deben conservarse");
            Check(Count(html, "href=") == Count(r.Html, "href="), "Los enlaces deben conservarse");
            Check(Count(html, "style=") == Count(r.Html, "style="), "Los estilos inline deben conservarse");
            Check(ExtractStyle(html) == ExtractStyle(r.Html), "El contenido del bloque style debe ser identico");
            Check(r.Html.Contains("alt=\"Quarterly Update banner\""), "El atributo alt de la imagen no debe cambiar");
            Check(r.Html.Contains("bgcolor=\"#1e3a8a\""), "Los atributos de color deben conservarse");
            Check(r.Html.Contains("hidden preview text"), "El preheader oculto no debe traducirse");
            Check(r.Html.Contains("© 2026"), "El simbolo de copyright debe conservarse");
            Check(r.Html.Contains("ACME"), "Los nombres propios deben conservarse");

            Console.WriteLine("  idioma detectado : " + LanguageCatalog.NameFromCode(r.SourceLang) + " (" + r.SourceLang + ")");
            Console.WriteLine("  segmentos        : " + r.TranslatedSegments);
            Console.WriteLine("  palabras         : " + r.WordCount);
            Console.WriteLine("  tiempo           : " + elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture) + " s");
            Console.WriteLine("  preview          : " + Path.Combine(outDir, "preview-index.html"));
        }

        /// <summary>
        /// Prueba el motor con un HTML real generado por Outlook. El texto visible del
        /// cuerpo se envía a Google para traducir; el resultado no se guarda en disco.
        /// </summary>
        private static void TestRealFile(string path, bool verbose)
        {
            if (!File.Exists(path)) throw new Exception("No existe el archivo: " + path);

            string html = File.ReadAllText(path, Encoding.UTF8);
            DateTime started = DateTime.Now;
            HtmlTranslationResult r = HtmlTranslation.Translate(html, "es", CancellationToken.None);
            TimeSpan elapsed = DateTime.Now - started;

            Check(r.Ok, "La traduccion real debe completarse: " + r.Error);
            CheckStructure(html, r.Html, "archivo real");

            if (verbose)
            {
                Console.WriteLine("  bytes            : " + html.Length);
                Console.WriteLine("  segmentos        : " + r.TranslatedSegments);
                Console.WriteLine("  palabras         : " + r.WordCount);
                Console.WriteLine("  idioma detectado : " + LanguageCatalog.NameFromCode(r.SourceLang) + " (" + r.SourceLang + ")");
                Console.WriteLine("  tiempo           : " + elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture) + " s");
            }
        }

        private static void TestRealCache()
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "TraductorOutlook", "cache");

            if (!Directory.Exists(dir))
                throw new Exception("No existe el cache local: " + dir);

            string[] files = Directory.GetFiles(dir, "*.orig.html");
            if (files.Length == 0)
                throw new Exception("No hay originales en el cache.");

            Array.Sort(files, delegate(string a, string b)
            {
                return new FileInfo(b).Length.CompareTo(new FileInfo(a).Length);
            });

            int tested = 0;
            for (int i = 0; i < files.Length && tested < 10; i++)
            {
                string name = Path.GetFileName(files[i]);
                try
                {
                    TestRealFile(files[i], false);
                    tested++;
                    Console.WriteLine("  [OK] " + name + " (" + new FileInfo(files[i]).Length + " bytes)");
                }
                catch (Exception ex)
                {
                    throw new Exception(name + ": " + ex.Message);
                }
            }

            Check(tested > 0, "Debe probarse al menos un correo real");
        }

        private static void CheckStructure(string before, string after, string context)
        {
            string[] needles = new string[]
            {
                "<table", "<img", "<style", "<a ", "<td", "<tr", "<script",
                "class=", "style=", "href=", "bgcolor=", "<!--[if"
            };

            foreach (string needle in needles)
            {
                int a = Count(before, needle);
                int b = Count(after, needle);
                Check(a == b, context + ": debe conservarse «" + needle + "» (" + a + " -> " + b + ")");
            }

            Check(after.Length > before.Length / 2, context + ": el HTML no debe quedar truncado");
            Check(after.Length < before.Length * 3, context + ": el HTML no debe crecer de forma anomala");
        }

        private static string BuildPreviewIndex()
        {
            return
                "<!DOCTYPE html><html lang=\"es\"><head><meta charset=\"utf-8\"><title>Vista previa</title>" +
                "<style>body{margin:0;background:#e5e7eb;font-family:Segoe UI,Arial,sans-serif;}" +
                "header{padding:18px 24px;background:#0f172a;color:#fff;}h1{margin:0;font-size:18px;}" +
                ".wrap{display:flex;gap:18px;padding:18px;align-items:flex-start;}" +
                ".col{flex:1;min-width:0;background:#fff;border:1px solid #cbd5e1;border-radius:8px;overflow:hidden;}" +
                ".col h2{margin:0;padding:10px 14px;font-size:13px;background:#f1f5f9;border-bottom:1px solid #e2e8f0;color:#334155;}" +
                "iframe{width:100%;height:calc(100vh - 140px);border:0;background:#fff;}" +
                "@media(max-width:900px){.wrap{display:block}.col{margin-bottom:18px}iframe{height:70vh}}</style></head>" +
                "<body><header><h1>TraductorOutlook · comparación original / traducción</h1></header>" +
                "<div class=\"wrap\"><div class=\"col\"><h2>Original</h2><iframe src=\"preview-original.html\"></iframe></div>" +
                "<div class=\"col\"><h2>Traducción al español (formato conservado)</h2><iframe src=\"preview-es.html\"></iframe></div></div>" +
                "</body></html>";
        }

        // =====================================================================
        //  Proveedores y utilidades
        // =====================================================================

        private static TranslationResult FakeProvider(string text, string target, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            return new TranslationResult
            {
                Ok = true,
                Text = FakeTranslate(text),
                SourceLang = "en",
                TargetLang = target
            };
        }

        private static string FakeTranslate(string text)
        {
            return Regex.Replace(text, @"\b[A-Za-z]+\b", delegate(Match m)
            {
                string value;
                return Words.TryGetValue(m.Value, out value) ? value : m.Value;
            });
        }

        private static void Run(string name, Action test)
        {
            try
            {
                test();
                passed++;
                Console.WriteLine("[OK]    " + name);
            }
            catch (Exception ex)
            {
                failed++;
                string message = name + ": " + ex.Message;
                failures.Add(message);
                Console.WriteLine("[FALLO] " + name);
                Console.WriteLine("        " + ex.Message);
            }
        }

        private static void Check(bool condition, string message)
        {
            if (!condition) throw new Exception(message);
        }

        private static int Count(string text, string needle)
        {
            int count = 0;
            int index = 0;
            while ((index = text.IndexOf(needle, index, StringComparison.OrdinalIgnoreCase)) >= 0)
            {
                count++;
                index += needle.Length;
            }
            return count;
        }

        private static string ExtractStyle(string html)
        {
            Match m = Regex.Match(html, "<style[^>]*>(.*?)</style>",
                                  RegexOptions.IgnoreCase | RegexOptions.Singleline);
            return m.Success ? m.Groups[1].Value : string.Empty;
        }
    }
}
