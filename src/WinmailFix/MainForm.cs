using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace WinmailFix
{
    internal sealed class MainForm : Form
    {
        private enum PrimaryAction { Close, Disable, Restart, Start }

        private static readonly Color Ink = Color.FromArgb(24, 24, 27);
        private static readonly Color Muted = Color.FromArgb(100, 100, 110);
        private static readonly Color Page = Color.FromArgb(247, 246, 242);
        private static readonly Color Green = Color.FromArgb(22, 163, 74);
        private static readonly Color Amber = Color.FromArgb(217, 119, 6);
        private static readonly Color Grey = Color.FromArgb(120, 120, 130);

        private const string TestHint = "Schicken Sie zur Kontrolle eine Mail mit PDF-Anhang an einen Empfänger, bei dem bisher winmail.dat ankam.";

        private readonly StatusCard _status = new StatusCard();
        private readonly PillButton _primary = new PillButton();
        private readonly LinkLabel _remove = new LinkLabel();
        private PrimaryAction _action = PrimaryAction.Close;
        private bool _busy;
        // Clicks this soon after the button changed meaning are ignored (key repeat, double click).
        private DateTime _armedAt = DateTime.MinValue;

        public MainForm()
        {
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            Text = "Outlook – winmail.dat abstellen";
            Font = new Font("Segoe UI", 9.75F);
            BackColor = Page;
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(560, 460);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var card = new RoundPanel { Location = new Point(20, 20), Size = new Size(520, 420), BackColor = Color.White };
            Controls.Add(card);

            card.Controls.Add(new PictureBox
            {
                Location = new Point(28, 24), Size = new Size(124, 53), SizeMode = PictureBoxSizeMode.Zoom, BackColor = Color.White,
                Image = LoadLogo()
            });

            card.Controls.Add(new Label
            {
                Text = "Outlook-Hilfe", AutoSize = true, ForeColor = Muted, BackColor = Color.White,
                Font = new Font("Segoe UI", 9F), Location = new Point(410, 44)
            });

            card.Controls.Add(new Label
            {
                Text = "winmail.dat in Outlook abstellen", AutoSize = true, ForeColor = Ink, BackColor = Color.White,
                Font = new Font("Segoe UI Semibold", 16F), Location = new Point(26, 96)
            });

            card.Controls.Add(new Label
            {
                Text = "Erhalten Empfänger statt Ihres PDF-Anhangs nur eine Datei „winmail.dat“, " +
                       "verpackt Outlook die Mail in ein eigenes Format. Dieses Programm schaltet das " +
                       "für Ihr Windows-Benutzerkonto ab. Administratorrechte sind nicht nötig.",
                ForeColor = Muted, BackColor = Color.White, Location = new Point(28, 136), Size = new Size(464, 58)
            });

            _status.Location = new Point(28, 204);
            _status.Size = new Size(464, 104);
            card.Controls.Add(_status);

            _primary.Location = new Point(28, 326);
            _primary.Size = new Size(464, 44);
            _primary.Click += async (s, e) => await OnPrimaryAsync();
            card.Controls.Add(_primary);

            _remove.Text = "Einstellung wieder entfernen";
            _remove.AutoSize = true;
            _remove.LinkColor = Muted;
            _remove.ActiveLinkColor = Ink;
            _remove.BackColor = Color.White;
            _remove.Font = new Font("Segoe UI", 8.5F);
            _remove.Location = new Point(26, 384);
            _remove.LinkClicked += (s, e) => OnRemove();
            card.Controls.Add(_remove);

            card.Controls.Add(new Label
            {
                Text = "sütti.it · www.suetti.it", AutoSize = true, ForeColor = Muted, BackColor = Color.White,
                Font = new Font("Segoe UI", 8.5F), Location = new Point(340, 384)
            });

            ActiveControl = _primary;
            UpdateView();
        }

        private static Image LoadLogo()
        {
            using (var s = typeof(MainForm).Assembly.GetManifestResourceStream("logo.png"))
            {
                if (s == null) return null;
                // Image.FromStream needs its stream for the image's lifetime; a copy does not.
                using (var img = Image.FromStream(s)) return new Bitmap(img);
            }
        }

        private void ShowResult(Color accent, string symbol, string title, string detail, PrimaryAction action, string button, PillStyle style)
        {
            _status.Set(accent, symbol, title, detail);
            if (_action != action) _armedAt = DateTime.Now.AddMilliseconds(1200);
            _action = action;
            _primary.Set(button, style);
        }

        /// <summary>Shows the current registry state; returns it, or null if it could not be read.</summary>
        private TnefState? UpdateView()
        {
            TnefState state;
            bool running;
            try
            {
                state = OutlookSettings.ReadState();
                running = OutlookSettings.IsOutlookRunning();
            }
            catch (Exception ex)
            {
                _remove.Visible = false;
                ShowResult(Grey, "!", "Einstellung konnte nicht gelesen werden", ex.Message, PrimaryAction.Close, "Schließen", PillStyle.Secondary);
                return null;
            }

            _remove.Visible = state == TnefState.Disabled;
            switch (state)
            {
                case TnefState.OutlookMissing:
                    ShowResult(Grey, "?", "Outlook wurde nicht gefunden",
                        "Für dieses Benutzerkonto ist kein klassisches Outlook (2016 bis 2024 oder Microsoft 365) eingerichtet.",
                        PrimaryAction.Close, "Schließen", PillStyle.Secondary);
                    break;
                case TnefState.Active:
                    ShowResult(Amber, "!", "winmail.dat kann entstehen",
                        "Outlook darf Mails noch im eigenen Format verschicken. Ein Klick auf den Knopf unten schaltet das ab.",
                        PrimaryAction.Disable, "winmail.dat jetzt abschalten", PillStyle.Primary);
                    break;
                default:
                    if (running)
                        ShowResult(Green, "✓", "Eingestellt – Outlook bitte neu starten",
                            "Die Einstellung wirkt, sobald Outlook neu gestartet wurde. Speichern Sie vorher offene Mails.",
                            PrimaryAction.Restart, "Outlook jetzt neu starten", PillStyle.Primary);
                    else
                        ShowResult(Green, "✓", "Eingestellt",
                            "Beim nächsten Start von Outlook ist die Einstellung aktiv. " + TestHint,
                            PrimaryAction.Start, "Outlook starten", PillStyle.Primary);
                    break;
            }
            return state;
        }

        private async Task OnPrimaryAsync()
        {
            if (_busy || DateTime.Now < _armedAt) return;
            var action = _action;
            if (action == PrimaryAction.Close) { Close(); return; }

            try
            {
                // Act only if the state still matches what the button promised.
                var state = OutlookSettings.ReadState();
                var expected = action == PrimaryAction.Disable ? TnefState.Active : TnefState.Disabled;
                if (state != expected) { UpdateView(); return; }

                if (action == PrimaryAction.Disable)
                {
                    OutlookSettings.Disable();
                    UpdateView();
                    return;
                }

                SetBusy(true, action == PrimaryAction.Restart ? "Outlook wird geschlossen …" : "Outlook wird gestartet …");
                if (action == PrimaryAction.Restart)
                {
                    var closed = await Task.Run(() => OutlookSettings.CloseOutlook(TimeSpan.FromSeconds(30)));
                    if (!closed)
                    {
                        SetBusy(false, null);
                        ShowResult(Amber, "!", "Outlook ist noch geöffnet",
                            "Vermutlich ist noch eine Mail offen. Bitte speichern oder schließen Sie sie, beenden Outlook selbst und öffnen es wieder.",
                            PrimaryAction.Restart, "Erneut versuchen", PillStyle.Primary);
                        return;
                    }
                    await Task.Delay(1500);
                }

                var started = OutlookSettings.StartOutlook();
                SetBusy(false, null);
                _remove.Visible = true;
                if (started)
                    ShowResult(Green, "✓", "Eingestellt – Outlook wird geöffnet", TestHint,
                        PrimaryAction.Close, "Schließen", PillStyle.Secondary);
                else
                    ShowResult(Green, "✓", "Eingestellt – bitte Outlook öffnen",
                        "Outlook konnte nicht automatisch gestartet werden. Öffnen Sie es bitte wie gewohnt. " + TestHint,
                        PrimaryAction.Close, "Schließen", PillStyle.Secondary);
            }
            catch (Exception ex)
            {
                SetBusy(false, null);
                MessageBox.Show(this, "Das hat nicht geklappt:\n\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                UpdateView();
            }
        }

        private void OnRemove()
        {
            if (_busy) return;
            if (MessageBox.Show(this, "Die Einstellung wieder entfernen? Outlook kann danach wieder winmail.dat-Anhänge erzeugen.",
                    Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            try
            {
                if (OutlookSettings.ReadState() != TnefState.Disabled) { UpdateView(); return; }
                OutlookSettings.Remove();
                if (OutlookSettings.IsOutlookRunning())
                    MessageBox.Show(this, "Die Einstellung wurde entfernt. Sie wirkt nach dem nächsten Neustart von Outlook.",
                        Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Die Einstellung konnte nicht entfernt werden:\n\n" + ex.Message, Text,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            UpdateView();
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            // Swallow auto-repeat of Enter/Space: a held key triggers one action only, and the
            // next action (e.g. restarting Outlook) needs a fresh key press.
            const int WM_KEYDOWN = 0x0100;
            if (msg.Msg == WM_KEYDOWN && (keyData == Keys.Enter || keyData == Keys.Space) &&
                ((msg.LParam.ToInt64() >> 30) & 1) == 1)
                return true;
            return base.ProcessCmdKey(ref msg, keyData);
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            // Closing mid-restart would leave Outlook closed; Windows shutdown still wins.
            if (_busy && e.CloseReason == CloseReason.UserClosing) e.Cancel = true;
            base.OnFormClosing(e);
        }

        private void SetBusy(bool busy, string text)
        {
            _busy = busy;
            _primary.Enabled = !busy;
            if (busy) _remove.Visible = false;
            UseWaitCursor = busy;
            if (busy) _primary.Set(text, PillStyle.Secondary);
        }
    }

    internal enum PillStyle { Primary, Secondary }

    /// <summary>
    /// Rounded button in the brand gold; secondary style is a light outline. Derives from Button
    /// so Enter, Space, Tab and screen readers behave like a normal button.
    /// </summary>
    internal sealed class PillButton : Button
    {
        private PillStyle _style = PillStyle.Primary;
        private bool _hover;

        public PillButton()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint |
                     ControlStyles.ResizeRedraw, true);
            BackColor = Color.White;
            Cursor = Cursors.Hand;
            Font = new Font("Segoe UI Semibold", 11F);
        }

        public void Set(string text, PillStyle style) { Text = text; _style = style; Invalidate(); }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
        protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
        protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent?.BackColor ?? Color.White);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new Rectangle(2, 2, Width - 5, Height - 5);
            using (var path = Shapes.Round(r, r.Height / 2))
            {
                Color fill, text, border;
                if (_style == PillStyle.Primary && Enabled)
                {
                    fill = _hover ? Color.FromArgb(245, 176, 30) : Color.FromArgb(255, 191, 54);
                    text = Color.FromArgb(24, 24, 27);
                    border = fill;
                }
                else
                {
                    fill = _hover && Enabled ? Color.FromArgb(244, 244, 245) : Color.White;
                    text = Enabled ? Color.FromArgb(24, 24, 27) : Color.FromArgb(140, 140, 150);
                    border = Color.FromArgb(212, 212, 216);
                }
                using (var b = new SolidBrush(fill)) g.FillPath(b, path);
                using (var p = new Pen(border)) g.DrawPath(p, path);
                if (Focused && ShowFocusCues)
                {
                    var ring = new Rectangle(0, 0, Width - 1, Height - 1);
                    using (var ringPath = Shapes.Round(ring, ring.Height / 2))
                    using (var p = new Pen(Color.FromArgb(169, 118, 10), 2F)) g.DrawPath(p, ringPath);
                }
                TextRenderer.DrawText(g, Text, Font, r, text,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
            }
        }
    }

    /// <summary>Status card with coloured badge, headline and one or two lines of detail.</summary>
    internal sealed class StatusCard : Control
    {
        private Color _accent = Color.Gray;
        private string _symbol = "", _title = "", _detail = "";

        public StatusCard()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint |
                     ControlStyles.ResizeRedraw, true);
            BackColor = Color.White;
        }

        public void Set(Color accent, string symbol, string title, string detail)
        {
            _accent = accent; _symbol = symbol; _title = title; _detail = detail; Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new Rectangle(0, 0, Width - 1, Height - 1);
            var tint = Color.FromArgb(20, _accent);
            using (var path = Shapes.Round(r, 12))
            using (var bg = new SolidBrush(Color.White)) { g.FillPath(bg, path); }
            using (var path = Shapes.Round(r, 12))
            using (var b = new SolidBrush(tint)) { g.FillPath(b, path); }
            using (var path = Shapes.Round(r, 12))
            using (var p = new Pen(Color.FromArgb(90, _accent))) { g.DrawPath(p, path); }

            var scale = DeviceDpi / 96f;
            int pad = (int)(16 * scale), badge = (int)(36 * scale);
            var badgeRect = new Rectangle(pad, (Height - badge) / 2, badge, badge);
            using (var b = new SolidBrush(_accent)) g.FillEllipse(b, badgeRect);
            using (var f = new Font("Segoe UI Semibold", 14F))
                TextRenderer.DrawText(g, _symbol, f, badgeRect, Color.White,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);

            int textLeft = badgeRect.Right + pad;
            var textWidth = Width - textLeft - pad;
            using (var tf = new Font("Segoe UI Semibold", 11F))
            {
                var titleSize = TextRenderer.MeasureText(g, _title, tf, new Size(textWidth, int.MaxValue), TextFormatFlags.WordBreak);
                var detailFlags = TextFormatFlags.WordBreak | TextFormatFlags.NoPadding;
                var detailSize = TextRenderer.MeasureText(g, _detail, Font, new Size(textWidth, int.MaxValue), detailFlags);
                int top = (Height - titleSize.Height - detailSize.Height - (int)(2 * scale)) / 2;
                TextRenderer.DrawText(g, _title, tf, new Rectangle(textLeft, top, textWidth, titleSize.Height),
                    Color.FromArgb(24, 24, 27), TextFormatFlags.WordBreak | TextFormatFlags.NoPadding);
                TextRenderer.DrawText(g, _detail, Font,
                    new Rectangle(textLeft, top + titleSize.Height + (int)(2 * scale), textWidth, detailSize.Height),
                    Color.FromArgb(70, 70, 80), detailFlags);
            }
        }
    }

    /// <summary>White card with rounded corners on the page background.</summary>
    internal sealed class RoundPanel : Panel
    {
        public RoundPanel()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint |
                     ControlStyles.ResizeRedraw, true);
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(Parent?.BackColor ?? Color.White);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (var path = Shapes.Round(new Rectangle(0, 0, Width - 1, Height - 1), 18))
            using (var b = new SolidBrush(BackColor))
            using (var p = new Pen(Color.FromArgb(228, 228, 231)))
            {
                e.Graphics.FillPath(b, path);
                e.Graphics.DrawPath(p, path);
            }
        }
    }

    internal static class Shapes
    {
        public static GraphicsPath Round(Rectangle r, int radius)
        {
            int d = Math.Max(1, Math.Min(radius * 2, Math.Min(r.Width, r.Height)));
            var path = new GraphicsPath();
            path.AddArc(r.X, r.Y, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }
}
