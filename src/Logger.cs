using System;
using System.IO;
using System.Text;

namespace TraductorOutlook
{
    /// <summary>Log simple a %LOCALAPPDATA%\TraductorOutlook\log.txt para diagnostico.</summary>
    internal static class Logger
    {
        private static readonly object Sync = new object();

        public static string LogPath
        {
            get
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "TraductorOutlook");
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                return Path.Combine(dir, "log.txt");
            }
        }

        public static void Write(string message)
        {
            try
            {
                lock (Sync)
                {
                    File.AppendAllText(LogPath,
                        DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + message + Environment.NewLine,
                        Encoding.UTF8);
                }
            }
            catch { /* el log nunca debe romper la app */ }
        }

        public static void Write(Exception ex, string context)
        {
            Write(context + " -> " + (ex == null ? "(null)" : ex.GetType().Name + ": " + ex.Message));
        }
    }
}
