using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Extensibility;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace TraductorOutlook
{
    [ComVisible(true)]
    [Guid("B7C2E9A4-3F1D-4A6E-9C2B-8D5F1E0A7B34")]
    [ProgId("TraductorOutlook.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Connect : Extensibility.IDTExtensibility2, Office.IRibbonExtensibility
    {
        private Outlook.Application app;
        private Office.IRibbonUI ribbon;

        private Outlook.Explorer explorer;
        private Outlook.Items folderItems;
        private bool busy;

        private System.Windows.Forms.Timer statusTimer;
        private string statusFlash;
        private DateTime statusFlashUntil = DateTime.MinValue;
        private string copyFlash;
        private DateTime copyFlashUntil = DateTime.MinValue;

        private const string MarkerCategory = "Traducir";

        // =====================================================================
        //  IDTExtensibility2
        // =====================================================================

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            try
            {
                app = (Outlook.Application)Application;
                Logger.Write("OnConnection (" + ConnectMode + ")");
            }
            catch (Exception ex) { Logger.Write(ex, "OnConnection"); }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            try
            {
                if (statusTimer != null) { statusTimer.Stop(); statusTimer.Dispose(); statusTimer = null; }
                UnhookFolder();
                app = null;
                Logger.Write("OnDisconnection (" + RemoveMode + ")");
            }
            catch (Exception ex) { Logger.Write(ex, "OnDisconnection"); }
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnStartupComplete(ref Array custom)
        {
            try
            {
                HookFolder();
                Logger.Write("OnStartupComplete");
            }
            catch (Exception ex) { Logger.Write(ex, "OnStartupComplete"); }
        }

        public void OnBeginShutdown(ref Array custom)
        {
            try { UnhookFolder(); } catch { }
        }

        // =====================================================================
        //  IRibbonExtensibility
        // =====================================================================

        public string GetCustomUI(string RibbonID)
        {
            Logger.Write("GetCustomUI: " + RibbonID);
            switch (RibbonID)
            {
                case "Microsoft.Outlook.Mail.Read": return RibbonXml.MailRead;
                case "Microsoft.Outlook.Mail.Compose": return RibbonXml.MailCompose;
                case "Microsoft.Outlook.Explorer": return RibbonXml.Explorer;
                default: return null;
            }
        }

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            ribbon = ribbonUI;
        }

        private void Invalidate()
        {
            try { if (ribbon != null) ribbon.Invalidate(); } catch { }
        }

        // getImage de la cinta: dibuja y devuelve el icono del control.
        public stdole.IPictureDisp GetIcon(Office.IRibbonControl control)
        {
            try
            {
                string id = control != null ? control.Id : null;
                System.Drawing.Bitmap bmp = IconFactory.Get(id);
                if (bmp == null) return null;
                Logger.Write("GetIcon: " + id);
                return (stdole.IPictureDisp)PictureConverter.ToPictureDisp(bmp);
            }
            catch (Exception ex) { Logger.Write(ex, "GetIcon"); return null; }
        }

        // =====================================================================
        //  Callbacks de la cinta
        // =====================================================================

        public void OnTraducir(Office.IRibbonControl control)
        {
            try
            {
                Outlook.MailItem mail = ResolveMail(control);
                if (mail == null) { Info("Abre o selecciona un correo para traducir."); return; }
                TranslateItem(mail);
            }
            catch (Exception ex) { Fail(ex, "OnTraducir"); }
        }

        public void OnAlternar(Office.IRibbonControl control)
        {
            try
            {
                Outlook.MailItem mail = ResolveMail(control);
                if (mail == null) { Info("Abre o selecciona un correo."); return; }
                ToggleOriginal(mail);
            }
            catch (Exception ex) { Fail(ex, "OnAlternar"); }
        }

        public void OnCopiar(Office.IRibbonControl control)
        {
            try
            {
                Outlook.MailItem mail = ResolveMail(control);
                if (mail == null) { Info("Abre o selecciona un correo."); return; }

                string text = GetTranslatedText(mail);
                if (string.IsNullOrEmpty(text))
                {
                    Info("Todavía no hay una traducción. Pulsa «Traducir» primero.");
                    return;
                }

                Clipboard.SetText(text);
                FlashStatus("¡Copiado!", true);
            }
            catch (Exception ex) { Fail(ex, "OnCopiar"); }
        }

        public void OnEscuchar(Office.IRibbonControl control)
        {
            try
            {
                Outlook.MailItem mail = ResolveMail(control);
                if (mail == null) { Info("Abre o selecciona un correo."); return; }

                string text = GetTranslatedText(mail);
                if (string.IsNullOrEmpty(text))
                {
                    Info("Todavía no hay una traducción. Pulsa «Traducir» primero.");
                    return;
                }

                FlashStatus("Reproduciendo…");
                Speak(text);
            }
            catch (Exception ex) { Fail(ex, "OnEscuchar"); }
        }

        // --- Etiquetas dinamicas ---

        public string Traducir_Label(Office.IRibbonControl control)
        {
            try
            {
                Outlook.MailItem mail = ResolveMail(control);
                if (mail != null && IsActive(mail) && IsCurrentTarget(mail))
                    return "Actualizar";
            }
            catch (Exception ex) { Logger.Write(ex, "Traducir_Label"); }
            return "Traducir";
        }

        public bool Traducir_Enabled(Office.IRibbonControl control)
        {
            try { return ResolveMail(control) != null; }
            catch (Exception ex) { Logger.Write(ex, "Traducir_Enabled"); return false; }
        }

        public string Traducir_Screentip(Office.IRibbonControl control)
        {
            try
            {
                Outlook.MailItem mail = ResolveMail(control);
                if (mail != null && IsActive(mail)) return "Actualizar la traducción del correo";
            }
            catch { }
            return "Traducir el correo conservando su formato";
        }

        public string Traducir_Supertip(Office.IRibbonControl control)
        {
            return "Traduce solo los textos del cuerpo del correo. Las tablas, imágenes, enlaces, " +
                   "colores y estilos originales se conservan intactos. Los correos largos se " +
                   "traducen en contexto para no perder el sentido.";
        }

        public string Original_Label(Office.IRibbonControl control)
        {
            try
            {
                Outlook.MailItem mail = ResolveMail(control);
                if (mail != null && IsActive(mail)) return "Ver original";
            }
            catch (Exception ex) { Logger.Write(ex, "Original_Label"); }
            return "Ver traducción";
        }

        public bool Original_Enabled(Office.IRibbonControl control)
        {
            try
            {
                Outlook.MailItem mail = ResolveMail(control);
                if (mail == null) return false;
                return IsActive(mail) || IsReady(mail);
            }
            catch (Exception ex) { Logger.Write(ex, "Original_Enabled"); return false; }
        }

        public string Original_Screentip(Office.IRibbonControl control)
        {
            try
            {
                Outlook.MailItem mail = ResolveMail(control);
                if (mail != null && IsActive(mail)) return "Mostrar el correo original";
            }
            catch { }
            return "Mostrar la traducción guardada";
        }

        public bool Copiar_Enabled(Office.IRibbonControl control)
        {
            try
            {
                Outlook.MailItem mail = ResolveMail(control);
                return mail != null && IsReady(mail);
            }
            catch (Exception ex) { Logger.Write(ex, "Copiar_Enabled"); return false; }
        }

        public string Copiar_Label(Office.IRibbonControl control)
        {
            if (copyFlash != null && DateTime.Now < copyFlashUntil) return copyFlash;
            return "Copiar";
        }

        public bool Escuchar_Enabled(Office.IRibbonControl control)
        {
            try
            {
                Outlook.MailItem mail = ResolveMail(control);
                return mail != null && IsReady(mail);
            }
            catch (Exception ex) { Logger.Write(ex, "Escuchar_Enabled"); return false; }
        }

        public string Estado_Label(Office.IRibbonControl control)
        {
            if (statusFlash != null && DateTime.Now < statusFlashUntil) return statusFlash;

            try
            {
                Outlook.MailItem mail = ResolveMail(control);
                if (mail == null) return string.Empty;

                if (IsActive(mail))
                {
                    string src = ShortCode(GetProp(mail, "TraductorSource"));
                    string dst = ShortCode(GetProp(mail, "TraductorTarget"));
                    if (string.IsNullOrEmpty(src)) return "Traducido";
                    if (string.Equals(src, dst, StringComparison.OrdinalIgnoreCase)) return "Sin cambios · " + dst;
                    return "Traducido · " + src + " → " + dst;
                }
                if (IsReady(mail)) return "Traducción guardada";
            }
            catch (Exception ex) { Logger.Write(ex, "Estado_Label"); }
            return "Sin traducir";
        }

        // --- Combo idioma ---
        public int Idioma_Count(Office.IRibbonControl control) { return LanguageCatalog.All.Length; }

        public string Idioma_Label(Office.IRibbonControl control, int index)
        {
            if (index < 0 || index >= LanguageCatalog.All.Length) return string.Empty;
            return LanguageCatalog.All[index].Name;
        }

        public int Idioma_Selected(Office.IRibbonControl control)
        {
            return LanguageCatalog.IndexFromCode(Settings.TargetLang);
        }

        // Id (codigo) del idioma en la posicion indicada; lo usa el dropDown.
        public string Idioma_ID(Office.IRibbonControl control, int index)
        {
            if (index < 0 || index >= LanguageCatalog.All.Length) return string.Empty;
            return LanguageCatalog.All[index].Code;
        }

        // onAction del dropDown: (control, idSeleccionado, indiceSeleccionado)
        public void Idioma_OnChange(Office.IRibbonControl control, string selectedId, int index)
        {
            try
            {
                if (!string.IsNullOrEmpty(selectedId))
                    Settings.TargetLang = selectedId;
                else if (index >= 0 && index < LanguageCatalog.All.Length)
                    Settings.TargetLang = LanguageCatalog.All[index].Code;

                Invalidate();

                // Si el correo ya esta traducido, cambiar el idioma debe actualizarlo.
                Outlook.MailItem mail = ResolveMail(control);
                if (mail != null && IsActive(mail)) TranslateItem(mail);
            }
            catch (Exception ex) { Logger.Write(ex, "Idioma_OnChange"); }
        }

        // --- Redaccion: traducir seleccion ---
        public void OnTraducirSeleccion(Office.IRibbonControl control)
        {
            try { TranslateSelection(control, true); }
            catch (Exception ex) { Fail(ex, "OnTraducirSeleccion"); }
        }

        public void OnTraducirSeleccionCopiar(Office.IRibbonControl control)
        {
            try { TranslateSelection(control, false); }
            catch (Exception ex) { Fail(ex, "OnTraducirSeleccionCopiar"); }
        }

        // =====================================================================
        //  Logica de traduccion
        // =====================================================================

        private bool TranslateItem(Outlook.MailItem mail)
        {
            try
            {
                string target = Settings.TargetLang;
                string current = mail.HTMLBody ?? string.Empty;
                string key = GetOrCreateKey(mail);

                bool active = IsActive(mail) || TranslationHtml.HasBlock(current);
                string original;

                if (active)
                {
                    // Para volver a traducir hay que partir del original guardado: el cuerpo
                    // actual ya contiene la traduccion anterior.
                    original = Settings.LoadOriginal(key);
                    if (string.IsNullOrEmpty(original))
                    {
                        Warn("No se encontró una copia del correo original. Abre el mensaje original " +
                             "y vuelve a traducirlo para poder actualizar la traducción.");
                        return false;
                    }
                }
                else
                {
                    original = TranslationHtml.StripBlock(current);
                }

                string plain = TranslationHtml.HtmlToText(original);
                if (plain.Trim().Length == 0)
                {
                    Info("El mensaje no contiene texto para traducir.");
                    return false;
                }

                // Se guarda antes de modificar: «Ver original» siempre podrá restaurarlo.
                Settings.SaveOriginal(key, original);

                HtmlTranslationResult result = RunTranslationWithProgress(original, target);
                if (result == null) return false; // cancelado por el usuario

                if (!result.Ok)
                {
                    Warn("No se pudo obtener la traducción.\n" +
                         (string.IsNullOrEmpty(result.Error) ? "Revisa la conexión a Internet." : result.Error));
                    return false;
                }

                if (result.TranslatedSegments == 0)
                {
                    Info("No se encontró texto traducible en el cuerpo del correo.");
                    return false;
                }

                string sourceLang = result.SourceLang;
                if (string.IsNullOrEmpty(sourceLang)) sourceLang = GetProp(mail, "TraductorSource");

                string banner = TranslationHtml.BuildBanner(
                    LanguageCatalog.NameFromCode(sourceLang),
                    LanguageCatalog.NameFromCode(target),
                    target,
                    DateTime.Now,
                    result.WordCount);

                string finalHtml = TranslationHtml.InsertBlock(StripBannerNoise(result.Html), banner);

                Settings.SaveTranslatedHtml(key, finalHtml);
                Settings.SaveTranslated(key, TranslationHtml.HtmlToText(TranslationHtml.StripBlock(finalHtml)));

                mail.HTMLBody = finalHtml;
                SetProp(mail, "TraductorActive", "1");
                SetProp(mail, "TraductorReady", "1");
                SetProp(mail, "TraductorTarget", target);
                SetProp(mail, "TraductorSource", sourceLang ?? string.Empty);
                SetProp(mail, "TraductorWhen", DateTime.Now.ToString("yyyy-MM-dd HH:mm"));
                Save(mail);
                Invalidate();
                FlashStatus(result.SourceLang != null &&
                            string.Equals(result.SourceLang, target, StringComparison.OrdinalIgnoreCase)
                            ? "Sin cambios de idioma"
                            : "Traducido");
                return true;
            }
            catch (Exception ex)
            {
                Fail(ex, "TranslateItem");
                return false;
            }
        }

        private void ToggleOriginal(Outlook.MailItem mail)
        {
            string current = mail.HTMLBody ?? string.Empty;
            string key = GetProp(mail, "TraductorKey");
            bool active = IsActive(mail) || TranslationHtml.HasBlock(current);

            if (active)
            {
                string original = key != null ? Settings.LoadOriginal(key) : null;
                if (string.IsNullOrEmpty(original))
                {
                    Warn("No se encontró una copia del original en esta caché. Se mostrará el contenido " +
                         "actual y no será posible restaurar automáticamente el texto original. " +
                         "Vuelve a traducir desde el mensaje original para recuperar la función.");
                    mail.HTMLBody = TranslationHtml.StripBlock(current);
                    SetProp(mail, "TraductorActive", "0");
                    SetProp(mail, "TraductorReady", "0");
                    Save(mail);
                    Invalidate();
                    FlashStatus("Original no disponible");
                    return;
                }

                mail.HTMLBody = original;
                SetProp(mail, "TraductorActive", "0");
                Save(mail);
                Invalidate();
                FlashStatus("Original restaurado");
                return;
            }

            // Volver a mostrar la traduccion sin repetir la llamada a Google.
            string cachedTarget = GetProp(mail, "TraductorTarget");
            string translated = key != null ? Settings.LoadTranslatedHtml(key) : null;

            if (!string.IsNullOrEmpty(translated) &&
                string.Equals(cachedTarget, Settings.TargetLang, StringComparison.OrdinalIgnoreCase))
            {
                mail.HTMLBody = translated;
                SetProp(mail, "TraductorActive", "1");
                Save(mail);
                Invalidate();
                FlashStatus("Traducción restaurada");
                return;
            }

            TranslateItem(mail);
        }

        private HtmlTranslationResult RunTranslationWithProgress(string html, string target)
        {
            HtmlTranslationResult result = null;
            Exception error = null;
            bool cancelled = false;

            using (ProgressForm form = new ProgressForm(
                "Traduciendo el correo",
                "Detectando el idioma y sustituyendo solo los textos del cuerpo…"))
            {
                CancellationTokenSource cts = new CancellationTokenSource();
                bool started = false;

                form.CancelRequested += delegate { try { cts.Cancel(); } catch { } };

                Thread worker = new Thread(delegate()
                {
                    try
                    {
                        result = HtmlTranslation.Translate(html, target, cts.Token);
                        if (result != null && result.Cancelled) cancelled = true;
                    }
                    catch (OperationCanceledException) { cancelled = true; }
                    catch (Exception ex) { error = ex; }
                    finally
                    {
                        try
                        {
                            if (form.IsHandleCreated && !form.IsDisposed)
                                form.BeginInvoke(new Action(delegate { if (!form.IsDisposed) form.Finish(); }));
                        }
                        catch { }
                    }
                });
                worker.IsBackground = true;
                worker.Name = "TraductorOutlook.Translate";

                form.Shown += delegate
                {
                    started = true;
                    try { worker.Start(); }
                    catch (Exception ex) { error = ex; form.Finish(); }
                };

                form.ShowDialog();

                if (started)
                {
                    try { worker.Join(5000); } catch { }
                }
                if (form.Cancelled) cancelled = true;
                try { cts.Dispose(); } catch { }
            }

            if (cancelled) return null;
            if (error != null) throw error;
            return result;
        }

        private void TranslateSelection(Office.IRibbonControl control, bool replace)
        {
            Outlook.Inspector insp = ResolveInspector(control);
            dynamic selection = null;
            string selected = string.Empty;

            if (insp != null)
            {
                try
                {
                    dynamic wdDoc = insp.WordEditor;
                    if (wdDoc != null)
                    {
                        selection = wdDoc.Application.Selection;
                        selected = (string)selection.Text;
                    }
                }
                catch (Exception ex) { Logger.Write(ex, "TranslateSelection/selection"); }
            }

            if (string.IsNullOrEmpty(selected) || selected.Trim().Length == 0)
            {
                Info("Selecciona primero el texto que quieres traducir.");
                return;
            }

            Cursor previous = Cursor.Current;
            try
            {
                Cursor.Current = Cursors.WaitCursor;

                TranslationResult r = GoogleTranslator.TranslateLong(selected, Settings.TargetLang);
                if (r == null || !r.Ok || string.IsNullOrEmpty(r.Text))
                {
                    Warn("No se pudo traducir.\n" +
                         (r != null && !string.IsNullOrEmpty(r.Error) ? r.Error : "Revisa la conexión a Internet."));
                    return;
                }

                if (replace && selection != null)
                {
                    try { selection.Text = r.Text; }
                    catch (Exception ex) { Logger.Write(ex, "TranslateSelection/replace"); }
                }
                else
                {
                    Clipboard.SetText(r.Text);
                }
            }
            finally
            {
                try { Cursor.Current = previous; } catch { }
            }
        }

        // =====================================================================
        //  Resolucion de elementos / seleccion
        // =====================================================================

        private Outlook.Inspector ResolveInspector(Office.IRibbonControl control)
        {
            try
            {
                if (control != null)
                {
                    Outlook.Inspector insp = control.Context as Outlook.Inspector;
                    if (insp != null) return insp;
                }
                if (app != null) return app.ActiveInspector();
            }
            catch (Exception ex) { Logger.Write(ex, "ResolveInspector"); }
            return null;
        }

        private Outlook.MailItem ResolveMail(Office.IRibbonControl control)
        {
            try
            {
                if (control != null)
                {
                    Outlook.Inspector insp = control.Context as Outlook.Inspector;
                    if (insp != null) return insp.CurrentItem as Outlook.MailItem;

                    Outlook.Explorer exp = control.Context as Outlook.Explorer;
                    if (exp != null)
                    {
                        Outlook.Selection s = exp.Selection;
                        if (s != null && s.Count > 0) return s[1] as Outlook.MailItem;
                    }
                }
            }
            catch (Exception ex) { Logger.Write(ex, "ResolveMail/context"); }

            try
            {
                if (app == null) return null;
                Outlook.Inspector ins = app.ActiveInspector();
                if (ins != null) return ins.CurrentItem as Outlook.MailItem;

                Outlook.Explorer ex2 = app.ActiveExplorer();
                if (ex2 != null && ex2.Selection != null && ex2.Selection.Count > 0)
                    return ex2.Selection[1] as Outlook.MailItem;
            }
            catch (Exception ex) { Logger.Write(ex, "ResolveMail/active"); }

            return null;
        }

        // =====================================================================
        //  Quick Step (categoria marcador "Traducir")
        // =====================================================================

        private void HookFolder()
        {
            try
            {
                if (app == null) return;
                explorer = app.ActiveExplorer();
                if (explorer == null) return;
                explorer.FolderSwitch += new Outlook.ExplorerEvents_10_FolderSwitchEventHandler(OnFolderSwitch);
                explorer.SelectionChange += new Outlook.ExplorerEvents_10_SelectionChangeEventHandler(OnSelectionChange);
                HookItems(explorer.CurrentFolder);
            }
            catch (Exception ex) { Logger.Write(ex, "HookFolder"); }
        }

        private void UnhookFolder()
        {
            try
            {
                if (explorer != null)
                {
                    explorer.FolderSwitch -= new Outlook.ExplorerEvents_10_FolderSwitchEventHandler(OnFolderSwitch);
                    explorer.SelectionChange -= new Outlook.ExplorerEvents_10_SelectionChangeEventHandler(OnSelectionChange);
                }
            }
            catch { }
            UnhookItems();
            explorer = null;
        }

        private void HookItems(Outlook.MAPIFolder folder)
        {
            UnhookItems();
            try
            {
                if (folder == null) return;
                folderItems = folder.Items;
                folderItems.ItemChange += new Outlook.ItemsEvents_ItemChangeEventHandler(OnItemChange);
            }
            catch (Exception ex) { Logger.Write(ex, "HookItems"); }
        }

        private void UnhookItems()
        {
            try
            {
                if (folderItems != null)
                    folderItems.ItemChange -= new Outlook.ItemsEvents_ItemChangeEventHandler(OnItemChange);
            }
            catch { }
            folderItems = null;
        }

        private void OnFolderSwitch()
        {
            try { if (explorer != null) HookItems(explorer.CurrentFolder); }
            catch (Exception ex) { Logger.Write(ex, "OnFolderSwitch"); }
        }

        private void OnSelectionChange()
        {
            // Mantiene actualizados los botones y la etiqueta de estado al cambiar de correo.
            Invalidate();
        }

        private void OnItemChange(object Item)
        {
            if (busy) return;
            Outlook.MailItem mail = Item as Outlook.MailItem;
            if (mail == null) return;

            try
            {
                string cats = mail.Categories ?? string.Empty;
                if (cats.IndexOf(MarkerCategory, StringComparison.OrdinalIgnoreCase) < 0) return;

                busy = true;
                try
                {
                    TranslateItem(mail);
                }
                finally
                {
                    RemoveMarkerCategory(mail);
                    busy = false;
                }
            }
            catch (Exception ex)
            {
                busy = false;
                Logger.Write(ex, "OnItemChange");
            }
        }

        private static void RemoveMarkerCategory(Outlook.MailItem mail)
        {
            try
            {
                string cats = mail.Categories ?? string.Empty;
                if (cats.IndexOf(MarkerCategory, StringComparison.OrdinalIgnoreCase) < 0) return;

                List<string> keep = new List<string>();
                foreach (string c in cats.Split(','))
                {
                    string t = c.Trim();
                    if (t.Length > 0 && !string.Equals(t, MarkerCategory, StringComparison.OrdinalIgnoreCase))
                        keep.Add(t);
                }
                mail.Categories = string.Join(", ", keep.ToArray());
                Save(mail);
            }
            catch (Exception ex) { Logger.Write(ex, "RemoveMarkerCategory"); }
        }

        // =====================================================================
        //  Estado, voz (SAPI) y utilidades
        // =====================================================================

        private static bool IsActive(Outlook.MailItem mail)
        {
            return string.Equals(GetProp(mail, "TraductorActive"), "1", StringComparison.Ordinal);
        }

        private static bool IsReady(Outlook.MailItem mail)
        {
            return string.Equals(GetProp(mail, "TraductorReady"), "1", StringComparison.Ordinal) || IsActive(mail);
        }

        private static bool IsCurrentTarget(Outlook.MailItem mail)
        {
            return string.Equals(GetProp(mail, "TraductorTarget"), Settings.TargetLang,
                                 StringComparison.OrdinalIgnoreCase);
        }

        private void FlashStatus(string text)
        {
            FlashStatus(text, false);
        }

        private void FlashStatus(string text, bool copyButton)
        {
            statusFlash = text;
            statusFlashUntil = DateTime.Now.AddSeconds(2.5);

            if (copyButton)
            {
                copyFlash = text;
                copyFlashUntil = statusFlashUntil;
            }

            if (statusTimer == null)
            {
                statusTimer = new System.Windows.Forms.Timer();
                statusTimer.Interval = 2500;
                statusTimer.Tick += delegate
                {
                    try { statusTimer.Stop(); } catch { }
                    statusFlash = null;
                    copyFlash = null;
                    Invalidate();
                };
            }

            statusTimer.Stop();
            statusTimer.Start();
            Invalidate();
        }

        private static string ShortCode(string code)
        {
            if (string.IsNullOrEmpty(code)) return string.Empty;
            int dash = code.IndexOf('-');
            if (dash > 0) code = code.Substring(0, dash);
            return code.ToUpperInvariant();
        }

        private static string GetTranslatedText(Outlook.MailItem mail)
        {
            string key = GetProp(mail, "TraductorKey");
            if (key == null) return null;

            string text = Settings.LoadTranslated(key);
            if (!string.IsNullOrEmpty(text)) return text;

            string html = Settings.LoadTranslatedHtml(key);
            if (!string.IsNullOrEmpty(html))
                return TranslationHtml.HtmlToText(TranslationHtml.StripBlock(html));

            return null;
        }

        /// <summary>Limpia cualquier aviso duplicado que hubiera quedado de una version anterior.</summary>
        private static string StripBannerNoise(string html)
        {
            return TranslationHtml.StripBlock(html);
        }

        private static void Speak(string text)
        {
            try
            {
                Type t = Type.GetTypeFromProgID("SAPI.SpVoice");
                if (t == null) { Warn("El motor de voz (SAPI) no está disponible en este equipo."); return; }
                dynamic voice = Activator.CreateInstance(t);
                voice.Speak(text, 0);
                Marshal.ReleaseComObject(voice);
            }
            catch (Exception ex)
            {
                Logger.Write(ex, "Speak");
                Warn("No se pudo reproducir el audio.");
            }
        }

        private static void Save(Outlook.MailItem mail)
        {
            try { mail.Save(); }
            catch (Exception ex) { Logger.Write(ex, "Save"); }
        }

        private static string GetProp(Outlook.MailItem mail, string name)
        {
            try
            {
                foreach (Outlook.UserProperty p in mail.UserProperties)
                    if (string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase))
                        return p.Value == null ? null : p.Value.ToString();
            }
            catch (Exception ex) { Logger.Write(ex, "GetProp " + name); }
            return null;
        }

        private static void SetProp(Outlook.MailItem mail, string name, string value)
        {
            try
            {
                foreach (Outlook.UserProperty p in mail.UserProperties)
                {
                    if (string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase))
                    {
                        p.Value = value;
                        return;
                    }
                }
                mail.UserProperties.Add(name, Outlook.OlUserPropertyType.olText, false, false).Value = value;
            }
            catch (Exception ex) { Logger.Write(ex, "SetProp " + name); }
        }

        private static string GetOrCreateKey(Outlook.MailItem mail)
        {
            string k = GetProp(mail, "TraductorKey");
            if (string.IsNullOrEmpty(k))
            {
                k = Guid.NewGuid().ToString("N");
                SetProp(mail, "TraductorKey", k);
            }
            return k;
        }

        private static void Info(string msg)
        {
            MessageBox.Show(msg, "Traductor", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private static void Warn(string msg)
        {
            MessageBox.Show(msg, "Traductor", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private static void Fail(Exception ex, string context)
        {
            Logger.Write(ex, context);
            MessageBox.Show("Error en Traductor (" + context + "):" + Environment.NewLine + ex.Message,
                            "Traductor", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
