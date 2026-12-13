using System;
using System.Collections.Generic;

namespace TraductorOutlook
{
    internal sealed class Language
    {
        public readonly string Code;
        public readonly string Name;
        public Language(string code, string name) { Code = code; Name = name; }
    }

    /// <summary>Idiomas soportados (codigos de Google Translate) y utilidades de nombre.</summary>
    internal static class LanguageCatalog
    {
        public static readonly Language[] All = new Language[]
        {
            new Language("es", "Español"),
            new Language("en", "Inglés"),
            new Language("pt", "Portugués"),
            new Language("fr", "Francés"),
            new Language("de", "Alemán"),
            new Language("it", "Italiano"),
            new Language("ru", "Ruso"),
            new Language("zh-CN", "Chino (simplificado)"),
            new Language("ja", "Japonés"),
            new Language("ar", "Árabe"),
            new Language("hi", "Hindi"),
            new Language("nl", "Neerlandés"),
            new Language("el", "Griego"),
            new Language("tr", "Turco"),
            new Language("pl", "Polaco"),
        };

        public static int IndexFromCode(string code)
        {
            if (string.IsNullOrEmpty(code)) return 0;
            for (int i = 0; i < All.Length; i++)
                if (string.Equals(All[i].Code, code, StringComparison.OrdinalIgnoreCase)) return i;
            return 0;
        }

        /// <summary>Nombre del idioma a partir del codigo ISO ("auto" incluido).</summary>
        public static string NameFromCode(string code)
        {
            if (string.IsNullOrEmpty(code)) return "Detectado";
            if (string.Equals(code, "auto", StringComparison.OrdinalIgnoreCase)) return "Detectado";

            // Google usa variantes: en, en-US, pt-BR, zh-CN, zh-TW...
            string baseCode = code;
            int dash = code.IndexOf('-');
            if (dash > 0) baseCode = code.Substring(0, dash);

            foreach (Language l in All)
            {
                if (string.Equals(l.Code, code, StringComparison.OrdinalIgnoreCase)) return l.Name;
                if (string.Equals(l.Code, baseCode, StringComparison.OrdinalIgnoreCase)) return l.Name;
            }

            Dictionary<string, string> extra = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "af","Afrikaans" }, { "sq","Albanés" }, { "de","Alemán" }, { "am","Amhárico" },
                { "hy","Armenio" }, { "az","Azerbaiyano" }, { "eu","Vasco" }, { "be","Bielorruso" },
                { "bn","Bengalí" }, { "bs","Bosnio" }, { "bg","Búlgaro" }, { "ca","Catalán" },
                { "ceb","Cebuano" }, { "ny","Chichewa" }, { "co","Corso" }, { "hr","Croata" },
                { "cs","Checo" }, { "da","Danés" }, { "eo","Esperanto" }, { "et","Estonio" },
                { "tl","Filipino" }, { "fi","Finlandés" }, { "fy","Frisón" }, { "gl","Gallego" },
                { "ka","Georgiano" }, { "gu","Guyaratí" }, { "ht","Criollo haitiano" }, { "ha","Hausa" },
                { "haw","Hawaiano" }, { "he","Hebreo" }, { "hmn","Hmong" }, { "hu","Húngaro" },
                { "is","Islandés" }, { "ig","Igbo" }, { "id","Indonesio" }, { "ga","Irlandés" },
                { "jv","Javanés" }, { "kn","Canarés" }, { "kk","Kazajo" }, { "km","Jemer" },
                { "rw","Kinyarwanda" }, { "ko","Coreano" }, { "ku","Kurdo" }, { "ky","Kirguís" },
                { "lo","Lao" }, { "la","Latín" }, { "lv","Letón" }, { "lt","Lituano" },
                { "lb","Luxemburgués" }, { "mk","Macedonio" }, { "mg","Malgache" }, { "ms","Malayo" },
                { "ml","Malayálam" }, { "mt","Maltés" }, { "mi","Maorí" }, { "mr","Maratí" },
                { "mn","Mongol" }, { "my","Birmano" }, { "ne","Nepalí" }, { "no","Noruego" },
                { "or","Odia" }, { "ps","Pastún" }, { "fa","Persa" }, { "pa","Panyabí" },
                { "ro","Rumano" }, { "sm","Samoano" }, { "gd","Gaélico escocés" }, { "sr","Serbio" },
                { "st","Sesoto" }, { "sn","Shona" }, { "sd","Sindi" }, { "si","Cingalés" },
                { "sk","Eslovaco" }, { "sl","Esloveno" }, { "so","Somalí" }, { "es","Español" },
                { "su","Sundanés" }, { "sw","Suajili" }, { "sv","Sueco" }, { "tg","Tayiko" },
                { "ta","Tamil" }, { "tt","Tártaro" }, { "te","Telugu" }, { "th","Tailandés" },
                { "uk","Ucraniano" }, { "ur","Urdu" }, { "ug","Uigur" }, { "uz","Uzbeko" },
                { "vi","Vietnamita" }, { "cy","Galés" }, { "xh","Xhosa" }, { "yi","Yidis" },
                { "yo","Yoruba" }, { "zu","Zulú" }
            };

            if (code.StartsWith("zh", StringComparison.OrdinalIgnoreCase))
                return code.IndexOf("TW", StringComparison.OrdinalIgnoreCase) >= 0 ? "Chino (tradicional)" : "Chino (simplificado)";
            if (code.StartsWith("pt", StringComparison.OrdinalIgnoreCase)) return "Portugués";

            string name;
            if (extra.TryGetValue(baseCode, out name)) return name;
            return code;
        }
    }
}
