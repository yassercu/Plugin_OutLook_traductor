using System;
using System.Globalization;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace TraductorOutlook
{
    /// <summary>
    /// Utilidades del aviso de traduccion y conversion HTML <-> texto.
    /// El aviso es deliberadamente ligero: la traduccion ya no se muestra como un bloque
    /// de texto plano, sino aplicada sobre el propio HTML del correo.
    /// </summary>
    internal static class TranslationHtml
    {
        public const string StartMarker = "<!--TRADUCTOR-START-->";
        public const string EndMarker = "<!--TRADUCTOR-END-->";

        private const string FontStack =
            "'Segoe UI',-apple-system,BlinkMacSystemFont,'Helvetica Neue',Arial,sans-serif";

        private static readonly CultureInfo BannerCulture = CultureInfo.GetCultureInfo("es-ES");

        private static readonly Regex HiddenBlockRegex = new Regex(
            @"<([a-zA-Z][a-zA-Z0-9]*)\b[^>]*(?:display\s*:\s*none|visibility\s*:\s*hidden|mso-hide\s*:\s*all)[^>]*>.*?</\1\s*>",
            RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.Compiled);

        public static bool HasBlock(string html)
        {
            return !string.IsNullOrEmpty(html) &&
                   html.IndexOf(StartMarker, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        /// <summary>Devuelve el HTML original limpio (sin el aviso de traduccion).</summary>
        public static string StripBlock(string html)
        {
            if (string.IsNullOrEmpty(html)) return html ?? string.Empty;

            string s = html;
            while (true)
            {
                int a = s.IndexOf(StartMarker, StringComparison.OrdinalIgnoreCase);
                if (a < 0) break;

                int b = s.IndexOf(EndMarker, a, StringComparison.OrdinalIgnoreCase);
                if (b < 0)
                {
                    // Marcador de apertura sin cierre: se recorta desde el aviso hasta el final.
                    s = s.Remove(a);
                    break;
                }

                s = s.Remove(a, b + EndMarker.Length - a);
            }
            return s;
        }

        /// <summary>Inserta el aviso justo despues de &lt;body ...&gt; para conservar la estructura.</summary>
        public static string InsertBlock(string html, string block)
        {
            if (string.IsNullOrEmpty(html)) return block;

            // Se busca el <body> real con el tokenizador: un comentario condicional puede
            // contener texto "<body ...>" que un regex ingenuo confundiria con el bueno.
            int bodyEnd = HtmlTranslation.FindBodyOpenTagEnd(html);
            if (bodyEnd >= 0)
                return html.Insert(bodyEnd, block);

            // Fragmento sin <body>: se intenta colocar tras <head> o tras <html>.
            Match head = Regex.Match(html, "</head\\s*>", RegexOptions.IgnoreCase);
            if (head.Success)
                return html.Insert(head.Index + head.Length, block);

            Match root = Regex.Match(html, "<html(?:\\s[^>]*)?>", RegexOptions.IgnoreCase);
            if (root.Success)
                return html.Insert(root.Index + root.Length, block);

            return block + html;
        }

        /// <summary>
        /// Aviso superior minimalista. Se integra en el correo sin taparlo: solo informa del
        /// par de idiomas, del recuento y de que el formato original se ha conservado.
        /// </summary>
        public static string BuildBanner(string sourceName, string targetName, string targetCode,
                                         DateTime when, int wordCount)
        {
            string sourceRaw = string.IsNullOrEmpty(sourceName) ? "Idioma detectado" : sourceName;
            string targetRaw = string.IsNullOrEmpty(targetName) ? "Español" : targetName;

            string src = Escape(sourceRaw);
            string dst = Escape(targetRaw);
            string code = Escape(string.IsNullOrEmpty(targetCode) ? "ES" : targetCode.ToUpperInvariant());

            StringBuilder meta = new StringBuilder();
            if (string.Equals(sourceRaw, targetRaw, StringComparison.OrdinalIgnoreCase))
                meta.Append(src).Append(" &middot; Sin cambios de idioma");
            else
                meta.Append(src).Append(" &rarr; ").Append(dst);

            if (wordCount > 0)
            {
                int minutes = Math.Max(1, (int)Math.Ceiling(wordCount / 220.0));
                meta.Append(" &middot; ").Append(wordCount.ToString("N0", BannerCulture)).Append(" palabras");
                meta.Append(" &middot; ~").Append(minutes).Append(" min de lectura");
            }
            meta.Append(" &middot; Formato original conservado");
            meta.Append(" &middot; ").Append(when.ToString("dd/MM/yyyy HH:mm", BannerCulture));

            StringBuilder sb = new StringBuilder();
            sb.Append(StartMarker);
            sb.Append("<table role=\"presentation\" width=\"100%\" border=\"0\" cellpadding=\"0\" cellspacing=\"0\" ");
            sb.Append("style=\"width:100%;border-collapse:collapse;table-layout:fixed;margin:0 0 14px 0;");
            sb.Append("font-family:").Append(FontStack).Append(";background-color:#F8FAFC;");
            sb.Append("border-top:2px solid #2563EB;border-bottom:1px solid #E2E8F0;\">");
            sb.Append("<tr>");

            // Barra de acento + insignia del idioma destino.
            sb.Append("<td width=\"4\" bgcolor=\"#2563EB\" style=\"width:4px;background-color:#2563EB;font-size:1px;line-height:1px;\">&nbsp;</td>");

            sb.Append("<td style=\"padding:10px 14px;vertical-align:middle;\">");
            sb.Append("<div style=\"font-size:11px;line-height:16px;font-weight:700;color:#1D4ED8;");
            sb.Append("letter-spacing:.06em;text-transform:uppercase;\">");
            sb.Append("Traducci&oacute;n autom&aacute;tica");
            sb.Append("<span style=\"display:inline-block;margin-left:8px;padding:1px 6px;background-color:#2563EB;");
            sb.Append("color:#FFFFFF;font-size:10px;font-weight:700;letter-spacing:.04em;border-radius:3px;\">");
            sb.Append(code).Append("</span>");
            sb.Append("<span style=\"margin-left:8px;font-weight:400;color:#64748B;");
            sb.Append("letter-spacing:0;text-transform:none;\">Google Translate</span>");
            sb.Append("</div>");
            sb.Append("<div style=\"font-size:11px;line-height:17px;color:#64748B;padding-top:2px;\">");
            sb.Append(meta.ToString());
            sb.Append("</div>");
            sb.Append("</td>");

            sb.Append("<td align=\"right\" valign=\"middle\" width=\"190\" style=\"width:190px;padding:10px 14px;vertical-align:middle;\">");
            sb.Append("<div style=\"font-size:10px;line-height:15px;color:#94A3B8;text-align:right;\">");
            sb.Append("Volver al original:<br><b style=\"color:#64748B;\">grupo Traducción &middot; Ver original</b>");
            sb.Append("</div>");
            sb.Append("</td>");

            sb.Append("</tr></table>");
            sb.Append(EndMarker);
            return sb.ToString();
        }

        public static string TextToHtml(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            string norm = text.Replace("\r\n", "\n").Replace('\r', '\n');
            string[] paras = norm.Split(new string[] { "\n\n" }, StringSplitOptions.None);

            StringBuilder sb = new StringBuilder();
            foreach (string p in paras)
            {
                string t = p.Trim();
                if (t.Length == 0) continue;
                sb.Append("<p style=\"margin:0 0 10px 0;\">")
                  .Append(Escape(t).Replace("\n", "<br>"))
                  .Append("</p>");
            }
            return sb.ToString();
        }

        public static string HtmlToText(string html)
        {
            if (string.IsNullOrEmpty(html)) return string.Empty;

            string s = html;

            // Fuera el contenido oculto (preheaders, textos de vista previa, fallbacks).
            s = HiddenBlockRegex.Replace(s, " ");

            s = Regex.Replace(s, "<!--.*?-->", " ", RegexOptions.Singleline);
            s = Regex.Replace(s, "<(script|style|head|title)[^>]*>.*?</\\1>", " ",
                              RegexOptions.IgnoreCase | RegexOptions.Singleline);
            s = Regex.Replace(s, "<br\\s*/?>", "\n", RegexOptions.IgnoreCase);
            s = Regex.Replace(s, "</(p|div|tr|li|h[1-6]|blockquote|section|article)\\s*>", "\n", RegexOptions.IgnoreCase);
            s = Regex.Replace(s, "</t[dh]\\s*>", "\t", RegexOptions.IgnoreCase);
            s = Regex.Replace(s, "<[^>]+>", string.Empty);
            s = WebUtility.HtmlDecode(s);
            s = s.Replace("\u00a0", " ");
            s = Regex.Replace(s, "[ \t]+", " ");
            s = Regex.Replace(s, " *\n *", "\n");
            s = Regex.Replace(s, "\n{3,}", "\n\n");
            return s.Trim();
        }

        public static string Escape(string s)
        {
            if (string.IsNullOrEmpty(s)) return string.Empty;
            return s.Replace("&", "&amp;")
                    .Replace("<", "&lt;")
                    .Replace(">", "&gt;")
                    .Replace("\"", "&quot;");
        }
    }
}
