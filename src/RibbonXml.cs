namespace TraductorOutlook
{
    /// <summary>XML de personalizacion de la cinta (RibbonX) para Outlook.</summary>
    internal static class RibbonXml
    {
        // Grupo de botones. 'p' prefija los ids para que sean unicos por cinta.
        // OJO: un control NO puede llevar a la vez 'label' estatico y 'getLabel';
        // Office descarta TODA la personalizacion de la cinta si coinciden.
        private static string Group(string p)
        {
            return
                "<button id=\"" + p + "Traducir\" size=\"large\" getImage=\"GetIcon\" " +
                "getLabel=\"Traducir_Label\" getEnabled=\"Traducir_Enabled\" " +
                "getScreentip=\"Traducir_Screentip\" getSupertip=\"Traducir_Supertip\" " +
                "onAction=\"OnTraducir\"/>" +

                "<button id=\"" + p + "Original\" size=\"large\" getImage=\"GetIcon\" " +
                "getLabel=\"Original_Label\" getEnabled=\"Original_Enabled\" " +
                "getScreentip=\"Original_Screentip\" " +
                "supertip=\"Alterna entre el correo original y la traducción guardada.\" " +
                "onAction=\"OnAlternar\"/>" +

                "<button id=\"" + p + "Copiar\" size=\"large\" getImage=\"GetIcon\" " +
                "getLabel=\"Copiar_Label\" getEnabled=\"Copiar_Enabled\" " +
                "screentip=\"Copiar la traducción\" " +
                "supertip=\"Copia el texto traducido al portapapeles, sin el aviso superior.\" " +
                "onAction=\"OnCopiar\"/>" +

                "<button id=\"" + p + "Escuchar\" size=\"large\" label=\"Escuchar\" getImage=\"GetIcon\" " +
                "getEnabled=\"Escuchar_Enabled\" screentip=\"Escuchar la traducción\" " +
                "supertip=\"Reproduce la traducción con la voz del sistema.\" " +
                "onAction=\"OnEscuchar\"/>" +

                "<dropDown id=\"" + p + "Idioma\" label=\"Idioma\" getItemCount=\"Idioma_Count\" " +
                "getItemLabel=\"Idioma_Label\" getItemID=\"Idioma_ID\" getSelectedItemIndex=\"Idioma_Selected\" " +
                "onAction=\"Idioma_OnChange\" screentip=\"Idioma de destino\" " +
                "supertip=\"Selecciona el idioma al que se traduce el correo.\"/>" +

                "<labelControl id=\"" + p + "Estado\" getLabel=\"Estado_Label\"/>";
        }

        private static string ContextMenu(string p)
        {
            return "<contextMenus><contextMenu idMso=\"ContextMenuMailItem\">" +
                   "<button id=\"" + p + "CtxTraducir\" getImage=\"GetIcon\" " +
                   "getLabel=\"Traducir_Label\" getEnabled=\"Traducir_Enabled\" onAction=\"OnTraducir\"/>" +
                   "<button id=\"" + p + "CtxOriginal\" getImage=\"GetIcon\" " +
                   "getLabel=\"Original_Label\" getEnabled=\"Original_Enabled\" onAction=\"OnAlternar\"/>" +
                   "<button id=\"" + p + "CtxCopiar\" getImage=\"GetIcon\" " +
                   "getLabel=\"Copiar_Label\" getEnabled=\"Copiar_Enabled\" onAction=\"OnCopiar\"/>" +
                   "<button id=\"" + p + "CtxEscuchar\" label=\"Escuchar traducción\" getImage=\"GetIcon\" " +
                   "getEnabled=\"Escuchar_Enabled\" onAction=\"OnEscuchar\"/>" +
                   "</contextMenu></contextMenus>";
        }

        // Inspector de lectura de un correo
        public static string MailRead =
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" onLoad=\"Ribbon_Load\">" +
            "<ribbon><tabs><tab idMso=\"TabReadMessage\"><group id=\"grpTraductorRead\" label=\"Traducción\">" +
            Group("rd") +
            "</group></tab></tabs></ribbon>" + ContextMenu("rd") + "</customUI>";

        // Ventana principal de Outlook (lectura de un correo seleccionado)
        public static string Explorer =
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" onLoad=\"Ribbon_Load\">" +
            "<ribbon><tabs><tab idMso=\"TabMail\"><group id=\"grpTraductorMail\" label=\"Traducción\" insertAfterMso=\"GroupMailNew\">" +
            Group("ex") +
            "</group></tab></tabs></ribbon>" + ContextMenu("ex") + "</customUI>";

        // Redaccion de un correo nuevo/respuesta
        public static string MailCompose =
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" onLoad=\"Ribbon_Load\">" +
            "<ribbon><tabs><tab idMso=\"TabNewMailMessage\"><group id=\"grpTraductorCompose\" label=\"Traducción\">" +
            "<button id=\"cpTradSel\" label=\"Traducir selección\" size=\"large\" getImage=\"GetIcon\" onAction=\"OnTraducirSeleccion\" " +
            "screentip=\"Traducir el texto seleccionado\" supertip=\"Traduce el texto que tengas seleccionado y lo sustituye por la traducción.\"/>" +
            "<button id=\"cpTradSelCopiar\" label=\"Traducir y copiar\" getImage=\"GetIcon\" onAction=\"OnTraducirSeleccionCopiar\" " +
            "screentip=\"Traducir selección y copiar\" supertip=\"Traduce el texto seleccionado y lo copia al portapapeles sin modificar el mensaje.\"/>" +
            "</group></tab></tabs></ribbon></customUI>";
    }
}
