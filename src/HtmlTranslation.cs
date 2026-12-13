using System;
using System.Collections.Generic;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace TraductorOutlook
{
    /// <summary>Resultado de traducir un documento HTML conservando su estructura.</summary>
    internal sealed class HtmlTranslationResult
    {
        public bool Ok;
        public bool Cancelled;
        public string Html = string.Empty;
        public string PlainText = string.Empty;
        public string SourceLang = string.Empty;
        public string Error;
        public int WordCount;
        public int TranslatedSegments;
        public int TotalSegments;
    }

    /// <summary>
    /// Traduce un correo "en sitio": recorre el HTML, localiza los nodos de texto del body
    /// y sustituye solo esos textos por su traduccion. Las etiquetas, atributos, estilos,
    /// imagenes, tablas, enlaces y el resto de la estructura quedan intactos.
    ///
    /// La traduccion se agrupa en una sola peticion por lote (con marcadores que permiten
    /// devolver cada traduccion a su nodo original), de modo que Google ve el contexto
    /// completo del correo y no frases sueltas.
    /// </summary>
    internal static class HtmlTranslation
    {
        internal delegate TranslationResult TranslationProvider(string text, string targetLang, CancellationToken token);

        private const int MaxBatchChars = 3500;

        private static readonly HashSet<string> SkipTags =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "script", "style", "head", "title", "pre", "code", "textarea", "xmp",
            "svg", "math", "object", "template", "noscript", "select", "option"
        };

        // Etiquetas que separan bloques de texto: entre dos bloques distintos se envia un
        // salto de parrafo al traductor para que respete la estructura del correo.
        private static readonly HashSet<string> BlockTags =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "address", "article", "aside", "blockquote", "body", "caption", "center",
            "dd", "div", "dl", "dt", "fieldset", "figcaption", "figure", "footer",
            "form", "h1", "h2", "h3", "h4", "h5", "h6", "header", "hr", "li", "main",
            "nav", "ol", "p", "section", "table", "tbody", "td", "tfoot", "th",
            "thead", "tr", "ul"
        };

        private static readonly HashSet<string> VoidTags =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "area", "base", "br", "col", "embed", "hr", "img", "input", "link",
            "meta", "param", "source", "track", "wbr"
        };

        private static readonly Regex UrlRegex = new Regex(
            @"^\s*(?:(?:https?|ftp)://|www\.)\S+\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex EmailRegex = new Regex(
            @"^\s*[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex HiddenRegex = new Regex(
            @"(?:display\s*:\s*none|visibility\s*:\s*hidden|mso-hide\s*:\s*all)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex NoTranslateRegex = new Regex(
            @"notranslate|translate\s*=\s*[""']?no\b|data-notranslate\s*=\s*[""']?(?:1|true|yes)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // =====================================================================
        //  API publica (interna)
        // =====================================================================

        public static HtmlTranslationResult Translate(string html, string targetLang, CancellationToken token)
        {
            return Translate(html, targetLang, new TranslationProvider(GoogleProvider), token);
        }

        private static TranslationResult GoogleProvider(string text, string targetLang, CancellationToken token)
        {
            return GoogleTranslator.TranslateText(text, targetLang, token);
        }

        public static HtmlTranslationResult Translate(string html, string targetLang,
                                                      TranslationProvider provider, CancellationToken token)
        {
            HtmlTranslationResult result = new HtmlTranslationResult();
            result.Html = html ?? string.Empty;

            if (string.IsNullOrEmpty(html))
            {
                result.Ok = true;
                return result;
            }

            try
            {
                List<HtmlToken> tokens = Tokenize(html);
                int from, to;
                FindBodyRange(tokens, out from, out to);

                List<TextUnit> units = CollectTextUnits(html, tokens, from, to);
                result.TotalSegments = units.Count;

                string plainOriginal = TranslationHtml.HtmlToText(html);
                result.WordCount = CountWords(plainOriginal);

                if (units.Count == 0)
                {
                    result.Ok = true;
                    result.PlainText = plainOriginal;
                    return result;
                }

                // 1) Traduccion memorizada (firmas, avisos legales, textos repetidos).
                List<BatchItem> pending = new List<BatchItem>();
                for (int i = 0; i < units.Count; i++)
                {
                    string cached;
                    if (TranslationMemory.Enabled && ShouldRemember(units[i].Core) &&
                        TranslationMemory.TryGet(targetLang, units[i].Core, out cached))
                    {
                        units[i].Translated = cached;
                        units[i].HasTranslation = true;
                    }
                    else
                    {
                        pending.Add(new BatchItem(i, units[i]));
                    }
                }

                string detected = string.Empty;

                if (pending.Count > 0)
                {
                    string batchToken = "TRZ" + Guid.NewGuid().ToString("N").Substring(0, 8).ToUpperInvariant();
                    List<List<BatchItem>> batches = BuildBatches(pending, batchToken);

                    for (int b = 0; b < batches.Count; b++)
                    {
                        token.ThrowIfCancellationRequested();

                        List<BatchItem> batch = batches[b];
                        string source = BuildBatchText(batch, batchToken);

                        TranslationResult tr = provider(source, targetLang, token);
                        if (tr == null || !tr.Ok)
                        {
                            result.Ok = false;
                            result.Error = tr != null && !string.IsNullOrEmpty(tr.Error)
                                ? tr.Error
                                : "No se pudo obtener la traduccion.";
                            return result;
                        }

                        if (detected.Length == 0) detected = tr.SourceLang;

                        string[] parsed;
                        if (TryParseBatch(tr.Text, batchToken, batch.Count, out parsed))
                        {
                            for (int i = 0; i < batch.Count; i++)
                            {
                                AssignTranslation(batch[i].Unit, parsed[i]);
                                if (TranslationMemory.Enabled && ShouldRemember(batch[i].Unit.Core))
                                    TranslationMemory.Put(targetLang, batch[i].Unit.Core, batch[i].Unit.Translated);
                            }
                        }
                        else
                        {
                            // Si el traductor altero los marcadores, se traduce nodo a nodo.
                            // Es mas lento, pero garantiza que no se pierde ningun texto.
                            for (int i = 0; i < batch.Count; i++)
                            {
                                token.ThrowIfCancellationRequested();
                                TranslationResult one = provider(batch[i].Unit.Core, targetLang, token);
                                if (one == null || !one.Ok)
                                {
                                    result.Ok = false;
                                    result.Error = one != null && !string.IsNullOrEmpty(one.Error)
                                        ? one.Error
                                        : "No se pudo obtener la traduccion.";
                                    return result;
                                }
                                if (detected.Length == 0) detected = one.SourceLang;
                                AssignTranslation(batch[i].Unit, one.Text);
                                if (TranslationMemory.Enabled && ShouldRemember(batch[i].Unit.Core))
                                    TranslationMemory.Put(targetLang, batch[i].Unit.Core, batch[i].Unit.Translated);
                            }
                        }
                    }

                    TranslationMemory.Flush();
                }

                result.SourceLang = detected;
                result.TranslatedSegments = units.Count;
                result.Html = ApplyTranslations(html, tokens, units);
                result.PlainText = TranslationHtml.HtmlToText(result.Html);
                result.Ok = true;

                Logger.Write("HtmlTranslation: segments=" + units.Count +
                             " pending=" + pending.Count +
                             " words=" + result.WordCount +
                             " source=" + detected +
                             " target=" + targetLang);
                return result;
            }
            catch (OperationCanceledException)
            {
                result.Ok = false;
                result.Cancelled = true;
                result.Error = "Traduccion cancelada.";
                return result;
            }
            catch (Exception ex)
            {
                Logger.Write(ex, "HtmlTranslation");
                result.Ok = false;
                result.Error = ex.Message;
                return result;
            }
        }

        private static void AssignTranslation(TextUnit unit, string translated)
        {
            string value = translated == null ? string.Empty : translated.Trim();
            unit.Translated = value.Length == 0 ? unit.Core : value;
            unit.HasTranslation = true;
        }

        // =====================================================================
        //  Tokenizador HTML (sin dependencias externas)
        // =====================================================================

        private enum TokenKind { Text, Tag, Comment, Special }

        private sealed class HtmlToken
        {
            public TokenKind Kind;
            public int Start;
            public int Length;
            public string TagName = string.Empty;
            public bool IsOpen;
            public bool IsClose;
            public bool IsSelfClosing;
            public string Raw = string.Empty;
        }

        private sealed class TextUnit
        {
            public int TokenIndex;
            public int BlockId;
            public string Leading = string.Empty;
            public string Core = string.Empty;
            public string Trailing = string.Empty;
            public string Translated = string.Empty;
            public bool HasTranslation;
        }

        private sealed class BatchItem
        {
            public readonly int UnitIndex;
            public readonly TextUnit Unit;
            public BatchItem(int unitIndex, TextUnit unit) { UnitIndex = unitIndex; Unit = unit; }
        }

        private static List<HtmlToken> Tokenize(string html)
        {
            List<HtmlToken> tokens = new List<HtmlToken>();
            int i = 0;
            int n = html.Length;

            while (i < n)
            {
                int lt = html.IndexOf('<', i);
                if (lt < 0)
                {
                    AddText(tokens, html, i, n - i);
                    break;
                }
                if (lt > i) AddText(tokens, html, i, lt - i);

                if (StartsWith(html, lt, "<!--"))
                {
                    int end = html.IndexOf("-->", lt + 4, StringComparison.Ordinal);
                    end = end < 0 ? n : end + 3;
                    AddSpecial(tokens, TokenKind.Comment, html, lt, end - lt);
                    i = end;
                    continue;
                }
                if (StartsWith(html, lt, "<![CDATA["))
                {
                    int end = html.IndexOf("]]>", lt + 9, StringComparison.Ordinal);
                    end = end < 0 ? n : end + 3;
                    AddSpecial(tokens, TokenKind.Special, html, lt, end - lt);
                    i = end;
                    continue;
                }
                if (StartsWith(html, lt, "<!") || StartsWith(html, lt, "<?"))
                {
                    int end = html.IndexOf('>', lt + 2);
                    end = end < 0 ? n : end + 1;
                    AddSpecial(tokens, TokenKind.Special, html, lt, end - lt);
                    i = end;
                    continue;
                }

                int p = lt + 1;
                bool close = false;
                if (p < n && html[p] == '/')
                {
                    close = true;
                    p++;
                }

                int nameStart = p;
                while (p < n && (char.IsLetterOrDigit(html[p]) || html[p] == ':' || html[p] == '-' || html[p] == '_'))
                    p++;

                if (p == nameStart)
                {
                    // Un '<' que no inicia una etiqueta es texto normal.
                    int next = html.IndexOf('<', lt + 1);
                    int end = next < 0 ? n : next;
                    AddText(tokens, html, lt, end - lt);
                    i = end;
                    continue;
                }

                string name = html.Substring(nameStart, p - nameStart).ToLowerInvariant();
                bool inQuote = false;
                char quoteChar = '\0';
                int q = p;
                while (q < n)
                {
                    char ch = html[q];
                    if (inQuote)
                    {
                        if (ch == quoteChar) inQuote = false;
                    }
                    else if (ch == '"' || ch == '\'')
                    {
                        inQuote = true;
                        quoteChar = ch;
                    }
                    else if (ch == '>')
                    {
                        break;
                    }
                    q++;
                }

                int tagEnd = q < n ? q + 1 : n;
                bool selfClose = false;
                if (q < n)
                {
                    int k = q - 1;
                    while (k > p && char.IsWhiteSpace(html[k])) k--;
                    if (k > p && html[k] == '/') selfClose = true;
                }

                HtmlToken tok = new HtmlToken();
                tok.Kind = TokenKind.Tag;
                tok.Start = lt;
                tok.Length = tagEnd - lt;
                tok.Raw = html.Substring(lt, tagEnd - lt);
                tok.TagName = name;
                tok.IsOpen = !close;
                tok.IsClose = close;
                tok.IsSelfClosing = selfClose;
                tokens.Add(tok);
                i = tagEnd;
            }

            return tokens;
        }

        private static bool StartsWith(string s, int index, string value)
        {
            if (index < 0 || index + value.Length > s.Length) return false;
            return string.Compare(s, index, value, 0, value.Length, StringComparison.OrdinalIgnoreCase) == 0;
        }

        private static void AddText(List<HtmlToken> tokens, string html, int start, int length)
        {
            if (length <= 0) return;
            HtmlToken t = new HtmlToken();
            t.Kind = TokenKind.Text;
            t.Start = start;
            t.Length = length;
            t.Raw = html.Substring(start, length);
            tokens.Add(t);
        }

        private static void AddSpecial(List<HtmlToken> tokens, TokenKind kind, string html, int start, int length)
        {
            HtmlToken t = new HtmlToken();
            t.Kind = kind;
            t.Start = start;
            t.Length = length;
            t.Raw = html.Substring(start, length);
            tokens.Add(t);
        }

        /// <summary>
        /// Posicion justo despues de la etiqueta &lt;body ...&gt; real (ignora comentarios
        /// condicionales y etiquetas que aparezcan dentro de scripts o estilos).
        /// Devuelve -1 si el HTML no tiene body.
        /// </summary>
        internal static int FindBodyOpenTagEnd(string html)
        {
            if (string.IsNullOrEmpty(html)) return -1;

            List<HtmlToken> tokens = Tokenize(html);
            for (int i = 0; i < tokens.Count; i++)
            {
                HtmlToken t = tokens[i];
                if (t.Kind == TokenKind.Tag && t.IsOpen && !t.IsClose &&
                    string.Equals(t.TagName, "body", StringComparison.OrdinalIgnoreCase))
                    return t.Start + t.Length;
            }
            return -1;
        }

        private static void FindBodyRange(List<HtmlToken> tokens, out int from, out int to)
        {
            int bodyOpen = -1;
            int bodyClose = -1;

            for (int i = 0; i < tokens.Count; i++)
            {
                HtmlToken t = tokens[i];
                if (t.Kind != TokenKind.Tag) continue;
                if (!string.Equals(t.TagName, "body", StringComparison.OrdinalIgnoreCase)) continue;
                if (t.IsOpen && bodyOpen < 0) bodyOpen = i;
                if (t.IsClose && bodyOpen >= 0) { bodyClose = i; break; }
            }

            if (bodyOpen >= 0)
            {
                from = bodyOpen + 1;
                to = bodyClose >= 0 ? bodyClose - 1 : tokens.Count - 1;
            }
            else
            {
                from = 0;
                to = tokens.Count - 1;
            }
        }

        private sealed class Frame
        {
            public string TagName;
            public bool Skip;
            public bool Hidden;
        }

        private static List<TextUnit> CollectTextUnits(string html, List<HtmlToken> tokens, int from, int to)
        {
            List<TextUnit> units = new List<TextUnit>();
            List<Frame> stack = new List<Frame>();
            int skipDepth = 0;
            int hiddenDepth = 0;
            int blockId = 0;

            if (from < 0) from = 0;
            if (to >= tokens.Count) to = tokens.Count - 1;

            for (int i = from; i <= to; i++)
            {
                HtmlToken t = tokens[i];

                if (t.Kind == TokenKind.Text)
                {
                    if (skipDepth == 0 && hiddenDepth == 0)
                        CollectOne(html, t, i, blockId, units);
                    continue;
                }

                if (t.Kind != TokenKind.Tag) continue;

                bool isBlock = BlockTags.Contains(t.TagName);
                if (isBlock) blockId++;
                if (string.Equals(t.TagName, "br", StringComparison.OrdinalIgnoreCase)) blockId++;

                if (t.IsClose)
                {
                    // Cierra la ultima etiqueta abierta con el mismo nombre (HTML tolerante).
                    for (int s = stack.Count - 1; s >= 0; s--)
                    {
                        if (!string.Equals(stack[s].TagName, t.TagName, StringComparison.OrdinalIgnoreCase))
                            continue;

                        for (int k = stack.Count - 1; k >= s; k--)
                        {
                            if (stack[k].Skip && skipDepth > 0) skipDepth--;
                            if (stack[k].Hidden && hiddenDepth > 0) hiddenDepth--;
                        }
                        stack.RemoveRange(s, stack.Count - s);
                        break;
                    }
                    continue;
                }

                if (!t.IsOpen) continue;

                bool skip = SkipTags.Contains(t.TagName);
                bool hidden = HiddenRegex.IsMatch(t.Raw) || NoTranslateRegex.IsMatch(t.Raw);

                if (!t.IsSelfClosing && !VoidTags.Contains(t.TagName))
                {
                    Frame f = new Frame();
                    f.TagName = t.TagName;
                    f.Skip = skip;
                    f.Hidden = hidden;
                    stack.Add(f);
                    if (skip) skipDepth++;
                    if (hidden) hiddenDepth++;
                }
            }

            return units;
        }

        private static void CollectOne(string html, HtmlToken token, int tokenIndex, int blockId, List<TextUnit> units)
        {
            string raw = token.Raw;
            string decoded = WebUtility.HtmlDecode(raw);

            int s = 0;
            while (s < decoded.Length && char.IsWhiteSpace(decoded[s])) s++;

            int e = decoded.Length;
            while (e > s && char.IsWhiteSpace(decoded[e - 1])) e--;

            if (e <= s) return;

            string core = decoded.Substring(s, e - s);
            if (!HasLetter(core)) return;
            if (UrlRegex.IsMatch(core) || EmailRegex.IsMatch(core)) return;

            TextUnit unit = new TextUnit();
            unit.TokenIndex = tokenIndex;
            unit.BlockId = blockId;
            unit.Leading = decoded.Substring(0, s);
            unit.Core = core;
            unit.Trailing = decoded.Substring(e);
            units.Add(unit);
        }

        private static bool HasLetter(string text)
        {
            for (int i = 0; i < text.Length; i++)
                if (char.IsLetter(text[i])) return true;
            return false;
        }

        // =====================================================================
        //  Lotes y marcadores
        // =====================================================================

        private static List<List<BatchItem>> BuildBatches(List<BatchItem> pending, string markerToken)
        {
            List<List<BatchItem>> batches = new List<List<BatchItem>>();
            List<BatchItem> current = new List<BatchItem>();
            int size = 0;
            int markerLen = markerToken.Length + 8;

            for (int i = 0; i < pending.Count; i++)
            {
                BatchItem item = pending[i];
                int add = item.Unit.Core.Length + markerLen + 2;

                if (current.Count > 0 && size + add > MaxBatchChars)
                {
                    batches.Add(current);
                    current = new List<BatchItem>();
                    size = 0;
                }

                current.Add(item);
                size += add;
            }

            if (current.Count > 0) batches.Add(current);
            return batches;
        }

        private static string Marker(string token, int index)
        {
            return "[[" + token + "_" + index.ToString() + "]]";
        }

        private static string BuildBatchText(List<BatchItem> batch, string token)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < batch.Count; i++)
            {
                if (i > 0)
                    sb.Append(batch[i - 1].Unit.BlockId == batch[i].Unit.BlockId ? " " : "\n\n");

                sb.Append(Marker(token, i));
                sb.Append(batch[i].Unit.Core);
            }
            return sb.ToString();
        }

        private static bool TryParseBatch(string translated, string token, int count, out string[] results)
        {
            results = new string[count];
            if (string.IsNullOrEmpty(translated)) return false;

            string pattern = @"\[\[\s*" + Regex.Escape(token) + @"\s*[_\-\s]*\s*(\d+)\s*\]\]";
            MatchCollection matches = Regex.Matches(translated, pattern, RegexOptions.IgnoreCase);
            if (matches.Count != count) return false;

            for (int i = 0; i < matches.Count; i++)
            {
                int index;
                if (!int.TryParse(matches[i].Groups[1].Value, out index)) return false;
                if (index != i) return false;

                int start = matches[i].Index + matches[i].Length;
                int end = (i + 1 < matches.Count) ? matches[i + 1].Index : translated.Length;
                if (end < start) return false;

                results[i] = translated.Substring(start, end - start).Trim();
            }
            return true;
        }

        private static string ApplyTranslations(string html, List<HtmlToken> tokens, List<TextUnit> units)
        {
            StringBuilder sb = new StringBuilder(html.Length + 128);
            int cursor = 0;

            for (int i = 0; i < units.Count; i++)
            {
                TextUnit unit = units[i];
                HtmlToken token = tokens[unit.TokenIndex];

                if (token.Start < cursor) continue;

                sb.Append(html, cursor, token.Start - cursor);
                sb.Append(unit.Leading);
                sb.Append(EncodeText(unit.HasTranslation ? unit.Translated : unit.Core));
                sb.Append(unit.Trailing);
                cursor = token.Start + token.Length;
            }

            if (cursor < html.Length) sb.Append(html, cursor, html.Length - cursor);
            return sb.ToString();
        }

        public static string EncodeText(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            return text
                .Replace("&", "&amp;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;")
                .Replace("\u00a0", "&nbsp;");
        }

        /// <summary>
        /// Solo se memorizan fragmentos con contexto suficiente. Así se evita reutilizar
        /// la traducción de palabras ambiguas ("bank", "right", "order"…) fuera de contexto.
        /// </summary>
        private static bool ShouldRemember(string core)
        {
            if (string.IsNullOrEmpty(core) || core.Length < 30) return false;
            return CountWords(core) >= 4;
        }

        private static int CountWords(string text)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            int count = 0;
            bool inWord = false;
            for (int i = 0; i < text.Length; i++)
            {
                if (char.IsLetterOrDigit(text[i]))
                {
                    if (!inWord) { count++; inWord = true; }
                }
                else
                {
                    inWord = false;
                }
            }
            return count;
        }
    }
}
