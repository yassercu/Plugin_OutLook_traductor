using System;
using System.Drawing;
using System.Windows.Forms;

namespace TraductorOutlook
{
    /// <summary>
    /// Pequeno panel de progreso mientras se traduce el correo. La traduccion se ejecuta
    /// en segundo plano para que la ventana siga respondiendo y se pueda cancelar.
    /// </summary>
    internal sealed class ProgressForm : Form
    {
        private readonly ProgressBar bar;
        private readonly Label detail;
        private readonly Button cancel;
        private readonly Timer fadeTimer;
        private bool finished;
        private bool cancelRaised;

        public bool Cancelled { get; private set; }

        public event EventHandler CancelRequested;

        public ProgressForm(string title, string message)
        {
            Text = "Traductor";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterScreen;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowIcon = false;
            ShowInTaskbar = true;
            TopMost = true;
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(460, 196);
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
            Opacity = 0; // Evita un parpadeo si la traduccion es muy rapida.

            Panel header = new Panel();
            header.Dock = DockStyle.Top;
            header.Height = 62;
            header.BackColor = Color.FromArgb(30, 58, 138); // #1E3A8A
            Controls.Add(header);

            Label heading = new Label();
            heading.AutoSize = false;
            heading.Dock = DockStyle.Fill;
            heading.Padding = new Padding(20, 0, 20, 0);
            heading.TextAlign = ContentAlignment.MiddleLeft;
            heading.ForeColor = Color.White;
            heading.Font = new Font("Segoe UI Semibold", 12F, FontStyle.Bold, GraphicsUnit.Point);
            heading.Text = title ?? "Traduciendo el correo";
            header.Controls.Add(heading);

            Label subtitle = new Label();
            subtitle.AutoSize = false;
            subtitle.Location = new Point(22, 76);
            subtitle.Size = new Size(416, 42);
            subtitle.ForeColor = Color.FromArgb(51, 65, 85); // #334155
            subtitle.Font = new Font("Segoe UI", 9.5F, FontStyle.Regular, GraphicsUnit.Point);
            subtitle.Text = message ?? "Detectando el idioma y conservando el formato original\u2026";
            Controls.Add(subtitle);

            bar = new ProgressBar();
            bar.Location = new Point(22, 124);
            bar.Size = new Size(416, 8);
            bar.Style = ProgressBarStyle.Marquee;
            bar.MarqueeAnimationSpeed = 28;
            Controls.Add(bar);

            detail = new Label();
            detail.AutoSize = false;
            detail.Location = new Point(22, 140);
            detail.Size = new Size(280, 22);
            detail.ForeColor = Color.FromArgb(100, 116, 139); // #64748B
            detail.Font = new Font("Segoe UI", 8.5F, FontStyle.Regular, GraphicsUnit.Point);
            detail.Text = "El correo original se conserva intacto.";
            Controls.Add(detail);

            cancel = new Button();
            cancel.Text = "Cancelar";
            cancel.Location = new Point(346, 150);
            cancel.Size = new Size(92, 28);
            cancel.FlatStyle = FlatStyle.System;
            cancel.Click += OnCancelClick;
            Controls.Add(cancel);

            AcceptButton = cancel;
            CancelButton = cancel;
            FormClosing += OnFormClosing;

            fadeTimer = new Timer();
            fadeTimer.Interval = 260;
            fadeTimer.Tick += delegate
            {
                try { fadeTimer.Stop(); Opacity = 1; } catch { }
            };
            Shown += delegate
            {
                if (!finished) { try { fadeTimer.Start(); } catch { } }
            };
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && fadeTimer != null)
            {
                try { fadeTimer.Stop(); fadeTimer.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }

        public void SetDetail(string text)
        {
            if (string.IsNullOrEmpty(text)) return;
            if (detail != null && !detail.IsDisposed) detail.Text = text;
        }

        public void Finish()
        {
            finished = true;
            try
            {
                DialogResult = DialogResult.OK;
                Close();
            }
            catch { }
        }

        private void OnCancelClick(object sender, EventArgs e)
        {
            RequestCancel();
        }

        private void RequestCancel()
        {
            if (cancelRaised) return;
            cancelRaised = true;
            Cancelled = true;

            try { if (bar != null) bar.MarqueeAnimationSpeed = 0; } catch { }
            try { if (detail != null) detail.Text = "Cancelando\u2026"; } catch { }
            try { if (cancel != null) cancel.Enabled = false; } catch { }

            EventHandler handler = CancelRequested;
            if (handler != null) handler(this, EventArgs.Empty);

            finished = true;
            try { Close(); } catch { }
        }

        private void OnFormClosing(object sender, FormClosingEventArgs e)
        {
            if (finished) return;
            e.Cancel = true;
            RequestCancel();
        }
    }
}
