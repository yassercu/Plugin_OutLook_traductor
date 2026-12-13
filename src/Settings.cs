using System;
using System.IO;
using System.Text;
using Microsoft.Win32;

namespace TraductorOutlook
{
    /// <summary>Preferencias del usuario (idioma destino) y cache local de originales/traducciones.</summary>
    internal static class Settings
    {
        private const string RegPath = @"Software\TraductorOutlook";

        public static string TargetLang
        {
            get
            {
                try
                {
                    using (RegistryKey k = Registry.CurrentUser.OpenSubKey(RegPath))
                    {
                        if (k == null) return "es";
                        string v = k.GetValue("TargetLang") as string;
                        return string.IsNullOrEmpty(v) ? "es" : v;
                    }
                }
                catch { return "es"; }
            }
            set
            {
                try
                {
                    using (RegistryKey k = Registry.CurrentUser.CreateSubKey(RegPath))
                    {
                        if (k != null) k.SetValue("TargetLang", string.IsNullOrEmpty(value) ? "es" : value);
                    }
                }
                catch { }
            }
        }

        public static string DataDir
        {
            get
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "TraductorOutlook", "cache");
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                return dir;
            }
        }

        public static void SaveOriginal(string key, string html)
        {
            try { File.WriteAllText(Path.Combine(DataDir, key + ".orig.html"), html ?? string.Empty, new UTF8Encoding(false)); }
            catch (Exception ex) { Logger.Write(ex, "SaveOriginal"); }
        }

        public static string LoadOriginal(string key)
        {
            try
            {
                string p = Path.Combine(DataDir, key + ".orig.html");
                return File.Exists(p) ? File.ReadAllText(p, Encoding.UTF8) : null;
            }
            catch (Exception ex) { Logger.Write(ex, "LoadOriginal"); return null; }
        }

        public static void SaveTranslated(string key, string text)
        {
            try { File.WriteAllText(Path.Combine(DataDir, key + ".trad.txt"), text ?? string.Empty, new UTF8Encoding(false)); }
            catch (Exception ex) { Logger.Write(ex, "SaveTranslated"); }
        }

        public static string LoadTranslated(string key)
        {
            try
            {
                string p = Path.Combine(DataDir, key + ".trad.txt");
                return File.Exists(p) ? File.ReadAllText(p, Encoding.UTF8) : null;
            }
            catch (Exception ex) { Logger.Write(ex, "LoadTranslated"); return null; }
        }

        /// <summary>HTML completo ya traducido (con el aviso superior), tal como quedo en el correo.</summary>
        public static void SaveTranslatedHtml(string key, string html)
        {
            try { File.WriteAllText(Path.Combine(DataDir, key + ".trad.html"), html ?? string.Empty, new UTF8Encoding(false)); }
            catch (Exception ex) { Logger.Write(ex, "SaveTranslatedHtml"); }
        }

        public static string LoadTranslatedHtml(string key)
        {
            try
            {
                string p = Path.Combine(DataDir, key + ".trad.html");
                return File.Exists(p) ? File.ReadAllText(p, Encoding.UTF8) : null;
            }
            catch (Exception ex) { Logger.Write(ex, "LoadTranslatedHtml"); return null; }
        }
    }
}
