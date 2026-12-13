using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace TraductorOutlook
{
    internal sealed class TranslationResult
    {
        public string Text = string.Empty;
        public string SourceLang = string.Empty;
        public string TargetLang = string.Empty;
        public bool Ok;
        public string Error;
    }

    /// <summary>Motor de traduccion basado en el endpoint publico de Google (sin clave).</summary>
    internal static class GoogleTranslator
    {
        private const int ChunkSize = 3000; // caracteres por peticion al traducir selecciones largas
        private const string Endpoint = "https://translate.googleapis.com/translate_a/single";

        public static TranslationResult TranslateLong(string text, string targetLang)
        {
            return TranslateLong(text, targetLang, CancellationToken.None);
        }

        public static TranslationResult TranslateLong(string text, string targetLang, CancellationToken token)
        {
            TranslationResult final = new TranslationResult();
            final.TargetLang = targetLang;

            if (text == null || text.Trim().Length == 0)
            {
                final.Ok = true;
                return final;
            }

            StringBuilder sb = new StringBuilder();
            string detected = string.Empty;

            foreach (string chunk in Chunk(text, ChunkSize))
            {
                token.ThrowIfCancellationRequested();

                TranslationResult r = TranslateText(chunk, targetLang, token);
                if (!r.Ok)
                {
                    final.Ok = false;
                    final.Error = r.Error;
                    return final;
                }
                sb.Append(r.Text);
                if (detected.Length == 0) detected = r.SourceLang;
            }

            final.Text = sb.ToString();
            final.SourceLang = detected;
            final.Ok = true;
            return final;
        }

        /// <summary>
        /// Traduce un texto (normalmente un lote de nodos separados por marcadores) en una
        /// sola peticion POST. POST evita el limite de longitud de la URL y permite enviar
        /// correos completos con todo su contexto.
        /// </summary>
        public static TranslationResult TranslateText(string text, string targetLang, CancellationToken token)
        {
            TranslationResult res = new TranslationResult();
            res.TargetLang = targetLang;

            if (text == null || string.IsNullOrEmpty(text.Trim()))
            {
                res.Ok = true;
                return res;
            }

            token.ThrowIfCancellationRequested();

            try
            {
                EnableTls12();

                string json = HttpPost(text, targetLang, token);
                res.Text = ParseTranslated(json);
                res.SourceLang = ParseSourceLang(json);

                if (string.IsNullOrEmpty(res.Text))
                {
                    res.Ok = false;
                    res.Error = "El traductor devolvió una respuesta vacía.";
                    return res;
                }

                res.Ok = true;
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (WebException wex)
            {
                if (token.IsCancellationRequested) throw new OperationCanceledException(token);
                res.Ok = false;
                res.Error = "Conexion: " + wex.Message;
                Logger.Write(wex, "TranslateText/WebException");
            }
            catch (Exception ex)
            {
                if (token.IsCancellationRequested) throw new OperationCanceledException(token);
                res.Ok = false;
                res.Error = ex.Message;
                Logger.Write(ex, "TranslateText");
            }

            return res;
        }

        private static void EnableTls12()
        {
            try
            {
                // 3072 == SecurityProtocolType.Tls12 (no existe en el enum de algunas versiones)
                object cur = ServicePointManager.SecurityProtocol;
                ServicePointManager.SecurityProtocol = (SecurityProtocolType)((int)cur | 3072);
            }
            catch { }
        }

        private static string HttpPost(string text, string targetLang, CancellationToken token)
        {
            string body = "client=gtx&sl=auto&tl=" + Uri.EscapeDataString(targetLang) +
                          "&dt=t&q=" + Uri.EscapeDataString(text);
            byte[] data = Encoding.UTF8.GetBytes(body);

            Exception last = null;

            for (int attempt = 0; attempt < 2; attempt++)
            {
                token.ThrowIfCancellationRequested();

                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(Endpoint);
                req.Method = "POST";
                req.ContentType = "application/x-www-form-urlencoded; charset=UTF-8";
                req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) TraductorOutlook/2.0";
                req.Accept = "*/*";
                req.Timeout = 30000;
                req.ReadWriteTimeout = 30000;
                req.KeepAlive = false;
                req.AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate;
                req.ContentLength = data.Length;

                using (token.Register(delegate { try { req.Abort(); } catch { } }))
                {
                    try
                    {
                        using (Stream stream = req.GetRequestStream())
                            stream.Write(data, 0, data.Length);

                        using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                        using (Stream stream = resp.GetResponseStream())
                        using (StreamReader reader = new StreamReader(stream, Encoding.UTF8))
                        {
                            return reader.ReadToEnd();
                        }
                    }
                    catch (WebException wex)
                    {
                        if (token.IsCancellationRequested) throw new OperationCanceledException(token);

                        last = wex;
                        HttpWebResponse errored = wex.Response as HttpWebResponse;
                        if (errored != null)
                        {
                            int code = (int)errored.StatusCode;
                            // Un 4xx (salvo 429) no se arregla reintentando.
                            if (code >= 400 && code < 500 && code != 429) throw;
                        }

                        if (attempt == 0)
                        {
                            try { Thread.Sleep(350); } catch { }
                            continue;
                        }
                        throw;
                    }
                    catch (Exception ex)
                    {
                        if (token.IsCancellationRequested) throw new OperationCanceledException(token);
                        last = ex;
                        if (attempt == 0)
                        {
                            try { Thread.Sleep(350); } catch { }
                            continue;
                        }
                        throw;
                    }
                }
            }

            throw new Exception(last != null ? last.Message : "Error de red desconocido.");
        }

        // ------- Parsers del JSON de Google -------
        // Respuesta: [[["trad1","orig1",null,null,10],["trad2","orig2",...]],null,"en",...]

        private static string ParseTranslated(string json)
        {
            if (string.IsNullOrEmpty(json)) return string.Empty;

            StringBuilder sb = new StringBuilder();
            int i = json.IndexOf("[[", StringComparison.Ordinal);
            if (i < 0) return string.Empty;
            i += 2;

            while (i < json.Length)
            {
                if (json[i] == '[')
                {
                    i++;
                    if (i < json.Length && json[i] == '"')
                        sb.Append(ReadJsonString(json, ref i));

                    // Saltar hasta el cierre del segmento actual.
                    int depth = 0;
                    while (i < json.Length)
                    {
                        char c = json[i];
                        if (c == '"') { ReadJsonString(json, ref i); continue; }
                        if (c == '[') { depth++; }
                        else if (c == ']')
                        {
                            if (depth == 0) { i++; break; }
                            depth--;
                        }
                        i++;
                    }

                    if (i < json.Length && json[i] == ',') { i++; continue; }
                    break;
                }
                if (json[i] == ']') break;
                i++;
            }

            return sb.ToString();
        }

        private static string ParseSourceLang(string json)
        {
            if (string.IsNullOrEmpty(json)) return string.Empty;
            Match m = Regex.Match(json, "\\]\\],null,\"([^\"]+)\"");
            return m.Success ? m.Groups[1].Value : string.Empty;
        }

        private static string ReadJsonString(string s, ref int i)
        {
            StringBuilder sb = new StringBuilder();
            i++; // comilla inicial
            while (i < s.Length)
            {
                char c = s[i++];
                if (c == '"') break;

                if (c == '\\' && i < s.Length)
                {
                    char e = s[i++];
                    switch (e)
                    {
                        case 'n': sb.Append('\n'); break;
                        case 't': sb.Append('\t'); break;
                        case 'r': sb.Append('\r'); break;
                        case 'b': sb.Append('\b'); break;
                        case 'f': sb.Append('\f'); break;
                        case '"': sb.Append('"'); break;
                        case '\\': sb.Append('\\'); break;
                        case '/': sb.Append('/'); break;
                        case 'u':
                            if (i + 3 < s.Length)
                            {
                                int code;
                                if (int.TryParse(s.Substring(i, 4), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out code))
                                    sb.Append((char)code);
                                i += 4;
                            }
                            break;
                        default: sb.Append(e); break;
                    }
                }
                else
                {
                    sb.Append(c);
                }
            }
            return sb.ToString();
        }

        // ------- Troceado -------
        private static IEnumerable<string> Chunk(string text, int max)
        {
            string norm = text.Replace("\r\n", "\n").Replace('\r', '\n');
            string[] lines = norm.Split('\n');

            StringBuilder cur = new StringBuilder();
            foreach (string line in lines)
            {
                if (line.Length > max)
                {
                    if (cur.Length > 0) { yield return cur.ToString(); cur.Length = 0; }

                    int pos = 0;
                    while (pos < line.Length)
                    {
                        int len = Math.Min(max, line.Length - pos);
                        // No cortar un par suplente (emoji) por la mitad.
                        if (pos + len < line.Length && char.IsHighSurrogate(line[pos + len - 1])) len--;
                        if (len <= 0) len = Math.Min(max, line.Length - pos);
                        yield return line.Substring(pos, len);
                        pos += len;
                    }
                    continue;
                }

                if (cur.Length + line.Length + 1 > max && cur.Length > 0)
                {
                    yield return cur.ToString();
                    cur.Length = 0;
                }
                cur.Append(line).Append('\n');
            }

            if (cur.Length > 0) yield return cur.ToString();
        }
    }
}
