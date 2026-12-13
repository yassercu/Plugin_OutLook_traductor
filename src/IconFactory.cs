using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Windows.Forms;

namespace TraductorOutlook
{
    /// <summary>
    /// Dibuja los iconos de los botones de la cinta en tiempo de ejecucion (32x32, fondo
    /// transparente). Asi no dependemos de recursos externos ni de que el equipo tenga
    /// instalada una fuente concreta, y los iconos se ven igual en cualquier version de Office.
    /// </summary>
    internal static class IconFactory
    {
        private static readonly Color Azul = Color.FromArgb(37, 99, 235);    // #2563EB (azul moderno)
        private static readonly Color Gris = Color.FromArgb(100, 116, 139);  // #64748B (slate)

        private static readonly Dictionary<string, Bitmap> cache =
            new Dictionary<string, Bitmap>(StringComparer.OrdinalIgnoreCase);

        /// <summary>Devuelve el icono que corresponde al id del control (o null si no aplica).</summary>
        public static Bitmap Get(string id)
        {
            if (string.IsNullOrEmpty(id)) return null;

            string kind;
            if (id.EndsWith("Original", StringComparison.OrdinalIgnoreCase)) kind = "original";
            else if (id.EndsWith("Copiar", StringComparison.OrdinalIgnoreCase)) kind = "copy";
            else if (id.EndsWith("Escuchar", StringComparison.OrdinalIgnoreCase)) kind = "speak";
            else if (id.EndsWith("Traducir", StringComparison.OrdinalIgnoreCase) ||
                     id.IndexOf("TradSel", StringComparison.OrdinalIgnoreCase) >= 0) kind = "translate";
            else return null;

            lock (cache)
            {
                Bitmap bmp;
                if (cache.TryGetValue(kind, out bmp)) return bmp;
                bmp = Draw(kind);
                cache[kind] = bmp;
                return bmp;
            }
        }

        private static Bitmap Draw(string kind)
        {
            Bitmap bmp = new Bitmap(32, 32, PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.Clear(Color.Transparent);

                switch (kind)
                {
                    case "translate": DrawTranslate(g); break;
                    case "original": DrawOriginal(g); break;
                    case "copy": DrawCopy(g); break;
                    case "speak": DrawSpeak(g); break;
                }
            }
            return bmp;
        }

        // Globo terraqueo: lenguaje / mundo / traduccion.
        private static void DrawTranslate(Graphics g)
        {
            using (Pen pen = new Pen(Azul, 2.4f))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                g.DrawEllipse(pen, 5f, 5f, 22f, 22f);
                g.DrawEllipse(pen, 12.5f, 5f, 7f, 22f);
                g.DrawLine(pen, 5f, 16f, 27f, 16f);
            }
        }

        // Flecha hacia la izquierda: volver al original.
        private static void DrawOriginal(Graphics g)
        {
            using (Pen pen = new Pen(Gris, 3f))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                g.DrawLine(pen, 8f, 16f, 26f, 16f);
            }
            using (SolidBrush brush = new SolidBrush(Gris))
            {
                g.FillPolygon(brush, new PointF[]
                {
                    new PointF(5f, 16f),
                    new PointF(12f, 10.5f),
                    new PointF(12f, 21.5f)
                });
            }
        }

        // Dos hojas superpuestas: copiar.
        private static void DrawCopy(Graphics g)
        {
            using (Pen pen = new Pen(Gris, 2.2f))
            {
                pen.LineJoin = LineJoin.Round;
                g.DrawRectangle(pen, 6f, 6f, 13f, 16f);
                g.DrawRectangle(pen, 13f, 10f, 13f, 16f);
            }
        }

        // Altavoz con ondas: escuchar.
        private static void DrawSpeak(Graphics g)
        {
            using (SolidBrush brush = new SolidBrush(Gris))
            {
                g.FillPolygon(brush, new PointF[]
                {
                    new PointF(4f, 12f),
                    new PointF(10f, 12f),
                    new PointF(17f, 6f),
                    new PointF(17f, 26f),
                    new PointF(10f, 20f),
                    new PointF(4f, 20f)
                });
            }
            using (Pen pen = new Pen(Gris, 2.2f))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                g.DrawArc(pen, 13f, 11f, 9f, 10f, -55f, 110f);
                g.DrawArc(pen, 13f, 7f, 15f, 18f, -50f, 100f);
            }
        }
    }

    /// <summary>
    /// Convierte un System.Drawing.Image en un IPictureDisp, que es lo que Office espera
    /// en el callback getImage de la cinta.
    /// </summary>
    internal sealed class PictureConverter : AxHost
    {
        private PictureConverter() : base("7BF80980-BF32-101A-8BBB-00AA00300CAB") { }

        public static object ToPictureDisp(Image image)
        {
            return GetIPictureDispFromPicture(image);
        }
    }
}