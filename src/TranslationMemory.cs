using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace TraductorOutlook
{
    /// <summary>
    /// Memoria de traduccion local: evita volver a pedir a Google las mismas frases
    /// (firmas, avisos legales, saludos) y acelera las traducciones sucesivas.
    /// </summary>
    internal static class TranslationMemory
    {
        public static bool Enabled = true;

        private const int MaxEntries = 30000;
        private static readonly object sync = new object();
        private static Dictionary<string, string> map;
        private static bool dirty;

        private static string FilePath
        {
            get { return Path.Combine(Settings.DataDir, "memory.tsv"); }
        }

        public static bool TryGet(string targetLang, string source, out string translated)
        {
            translated = null;
            if (!Enabled || string.IsNullOrEmpty(source)) return false;

            lock (sync)
            {
                EnsureLoaded();
                return map.TryGetValue(Key(targetLang, source), out translated);
            }
        }

        public static void Put(string targetLang, string source, string translated)
        {
            if (!Enabled || string.IsNullOrEmpty(source) || string.IsNullOrEmpty(translated)) return;

            lock (sync)
            {
                EnsureLoaded();
                if (map.Count >= MaxEntries) map.Clear();
                map[Key(targetLang, source)] = translated;
                dirty = true;
            }
        }

        public static void Flush()
        {
            if (!Enabled) return;

            lock (sync)
            {
                if (!dirty || map == null) return;

                try
                {
                    string dir = Settings.DataDir;
                    string tmp = Path.Combine(dir, "memory.tsv.tmp");

                    using (StreamWriter w = new StreamWriter(tmp, false, new UTF8Encoding(false)))
                    {
                        foreach (KeyValuePair<string, string> kv in map)
                        {
                            string[] parts = kv.Key.Split('\u0001');
                            if (parts.Length != 2) continue;

                            w.Write(Convert.ToBase64String(Encoding.UTF8.GetBytes(parts[0])));
                            w.Write('\t');
                            w.Write(Convert.ToBase64String(Encoding.UTF8.GetBytes(parts[1])));
                            w.Write('\t');
                            w.Write(Convert.ToBase64String(Encoding.UTF8.GetBytes(kv.Value)));
                            w.Write('\n');
                        }
                    }

                    if (File.Exists(FilePath)) File.Delete(FilePath);
                    File.Move(tmp, FilePath);
                    dirty = false;
                }
                catch (Exception ex) { Logger.Write(ex, "TranslationMemory.Flush"); }
            }
        }

        private static string Key(string targetLang, string source)
        {
            return (targetLang ?? string.Empty) + "\u0001" + source;
        }

        private static void EnsureLoaded()
        {
            if (map != null) return;
            map = new Dictionary<string, string>(StringComparer.Ordinal);

            try
            {
                if (!File.Exists(FilePath)) return;

                foreach (string line in File.ReadAllLines(FilePath, Encoding.UTF8))
                {
                    if (string.IsNullOrEmpty(line)) continue;
                    string[] parts = line.Split('\t');
                    if (parts.Length != 3) continue;

                    try
                    {
                        string target = Encoding.UTF8.GetString(Convert.FromBase64String(parts[0]));
                        string source = Encoding.UTF8.GetString(Convert.FromBase64String(parts[1]));
                        string translated = Encoding.UTF8.GetString(Convert.FromBase64String(parts[2]));
                        map[Key(target, source)] = translated;
                    }
                    catch { }
                }
            }
            catch (Exception ex) { Logger.Write(ex, "TranslationMemory.Load"); }
        }
    }
}
