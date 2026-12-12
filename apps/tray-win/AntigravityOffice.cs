using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.IO;
using System.Management;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

namespace AntigravityOfficeApp
{
    internal static class GdiHelpers
    {
        public static GraphicsPath CreateRoundedRectPath(RectangleF rect, float radius)
        {
            GraphicsPath path = new GraphicsPath();
            if (radius <= 0.5F)
            {
                path.AddRectangle(rect);
                return path;
            }
            float maxR = Math.Min(rect.Width, rect.Height) / 2.0F;
            float r = Math.Min(radius, maxR);
            float d = r * 2.0F;

            path.AddArc(rect.X, rect.Y, d, d, 180F, 90F);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270F, 90F);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0F, 90F);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90F, 90F);
            path.CloseFigure();
            return path;
        }
    }

    internal static class DwmChrome
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private const int DWMWA_USE_IMMERSIVE_DARK_MODE = 20;
        private const int DWMWA_WINDOW_CORNER_PREFERENCE = 33;
        private const int DWMWA_CAPTION_COLOR = 35;
        private const int DWMWA_TEXT_COLOR = 36;

        public static void ApplyDarkWindow(IntPtr handle)
        {
            try
            {
                int dark = 1;
                DwmSetWindowAttribute(handle, DWMWA_USE_IMMERSIVE_DARK_MODE, ref dark, sizeof(int));

                int rounded = 2; // DWMWCP_ROUND
                DwmSetWindowAttribute(handle, DWMWA_WINDOW_CORNER_PREFERENCE, ref rounded, sizeof(int));

                int captionCol = 0x001A100B; // #0b101a
                DwmSetWindowAttribute(handle, DWMWA_CAPTION_COLOR, ref captionCol, sizeof(int));

                int textCol = 0x00F9F5F1; // #f1f5f9
                DwmSetWindowAttribute(handle, DWMWA_TEXT_COLOR, ref textCol, sizeof(int));
            }
            catch
            {
            }
        }
    }

    internal sealed class RoundedCard : Panel
    {
        private Color fillColor = Color.FromArgb(19, 26, 44);
        private Color borderColor = Color.FromArgb(35, 47, 77);
        private float cornerRadius = 14F;

        public RoundedCard()
        {
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.UserPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw |
                ControlStyles.SupportsTransparentBackColor,
                true);
            BackColor = Color.Transparent;
        }

        public Color FillColor
        {
            get { return fillColor; }
            set { fillColor = value; Invalidate(); }
        }

        public Color BorderColor
        {
            get { return borderColor; }
            set { borderColor = value; Invalidate(); }
        }

        public float CornerRadius
        {
            get { return cornerRadius; }
            set { cornerRadius = value; Invalidate(); }
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            base.OnPaintBackground(e);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            RectangleF bounds = new RectangleF(0.5F, 0.5F, Width - 1.5F, Height - 1.5F);
            using (GraphicsPath path = GdiHelpers.CreateRoundedRectPath(bounds, cornerRadius))
            using (SolidBrush fillBrush = new SolidBrush(fillColor))
            using (Pen borderPen = new Pen(borderColor, 1F))
            {
                e.Graphics.FillPath(fillBrush, path);
                e.Graphics.DrawPath(borderPen, path);
            }
        }
    }

    internal sealed class RoundedButton : Control
    {
        private Color fillColor = Color.FromArgb(26, 35, 56);
        private Color hoverColor = Color.FromArgb(34, 46, 73);
        private Color pressColor = Color.FromArgb(20, 27, 44);
        private Color borderColor = Color.FromArgb(45, 59, 92);
        private Color textColor = Color.FromArgb(241, 245, 249);
        private bool useGradient;
        private float cornerRadius = 10F;
        private bool hovered;
        private bool pressed;

        public RoundedButton()
        {
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.UserPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw |
                ControlStyles.SupportsTransparentBackColor,
                true);
            BackColor = Color.Transparent;
            Cursor = Cursors.Hand;
        }

        public Color FillColor
        {
            get { return fillColor; }
            set { fillColor = value; Invalidate(); }
        }

        public Color HoverColor
        {
            get { return hoverColor; }
            set { hoverColor = value; Invalidate(); }
        }

        public Color PressColor
        {
            get { return pressColor; }
            set { pressColor = value; Invalidate(); }
        }

        public Color BorderColor
        {
            get { return borderColor; }
            set { borderColor = value; Invalidate(); }
        }

        public Color TextColor
        {
            get { return textColor; }
            set { textColor = value; Invalidate(); }
        }

        public bool UseGradient
        {
            get { return useGradient; }
            set { useGradient = value; Invalidate(); }
        }

        public float CornerRadius
        {
            get { return cornerRadius; }
            set { cornerRadius = value; Invalidate(); }
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            hovered = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            hovered = false;
            pressed = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                pressed = true;
                Invalidate();
            }
            base.OnMouseDown(e);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            pressed = false;
            Invalidate();
            base.OnMouseUp(e);
        }

        protected override void OnTextChanged(EventArgs e)
        {
            Invalidate();
            base.OnTextChanged(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            RectangleF bounds = new RectangleF(0.5F, 0.5F, Width - 1.5F, Height - 1.5F);
            using (GraphicsPath path = GdiHelpers.CreateRoundedRectPath(bounds, cornerRadius))
            {
                if (useGradient)
                {
                    Color c1 = Color.FromArgb(56, 189, 248);
                    Color c2 = Color.FromArgb(99, 120, 255);
                    Color c3 = Color.FromArgb(139, 92, 246);
                    if (pressed)
                    {
                        c1 = Color.FromArgb(40, 158, 214);
                        c2 = Color.FromArgb(78, 97, 224);
                        c3 = Color.FromArgb(116, 73, 217);
                    }
                    else if (hovered)
                    {
                        c1 = Color.FromArgb(80, 202, 252);
                        c2 = Color.FromArgb(115, 134, 255);
                        c3 = Color.FromArgb(153, 111, 250);
                    }
                    using (LinearGradientBrush grad = new LinearGradientBrush(
                        bounds,
                        c1,
                        c3,
                        LinearGradientMode.Horizontal))
                    {
                        ColorBlend blend = new ColorBlend(3);
                        blend.Colors = new Color[] { c1, c2, c3 };
                        blend.Positions = new float[] { 0.0F, 0.52F, 1.0F };
                        grad.InterpolationColors = blend;
                        e.Graphics.FillPath(grad, path);
                    }
                    using (Pen edgePen = new Pen(Color.FromArgb(85, 255, 255, 255), 1F))
                    {
                        e.Graphics.DrawPath(edgePen, path);
                    }
                }
                else
                {
                    Color currentFill = pressed ? pressColor : (hovered ? hoverColor : fillColor);
                    using (SolidBrush fillBrush = new SolidBrush(currentFill))
                    using (Pen edgePen = new Pen(borderColor, 1F))
                    {
                        e.Graphics.FillPath(fillBrush, path);
                        e.Graphics.DrawPath(edgePen, path);
                    }
                }
            }

            Color fg = Enabled ? textColor : Color.FromArgb(100, 116, 139);
            TextRenderer.DrawText(
                e.Graphics,
                Text,
                Font,
                new Rectangle(0, 0, Width, Height),
                fg,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
        }
    }

    internal sealed class StatusPill : Control
    {
        private Color pillFill = Color.FromArgb(20, 42, 36);
        private Color pillBorder = Color.FromArgb(34, 92, 69);
        private Color dotColor = Color.FromArgb(34, 197, 94);
        private Color labelColor = Color.FromArgb(134, 239, 172);
        private float dotSize = 7F;

        public StatusPill()
        {
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.UserPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw |
                ControlStyles.SupportsTransparentBackColor,
                true);
            BackColor = Color.Transparent;
        }

        public float DotSize
        {
            get { return dotSize; }
            set { dotSize = value; Invalidate(); }
        }

        public int RightEdge
        {
            get { return rightEdge; }
            set { rightEdge = value; }
        }
        private int rightEdge;

        public void SetAppearance(string text, Color fill, Color border, Color dot, Color label)
        {
            Text = text;
            pillFill = fill;
            pillBorder = border;
            dotColor = dot;
            labelColor = label;

            Size textSize = TextRenderer.MeasureText(
                text,
                Font,
                new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);
            float padX = Math.Max(8F, Height * 0.46F);
            float gap = dotSize * 0.85F;
            int newWidth = (int)Math.Ceiling((padX * 2.0F) + dotSize + gap + textSize.Width);
            if (rightEdge > 0)
            {
                Location = new Point(rightEdge - newWidth, Location.Y);
            }
            Width = newWidth;
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            RectangleF bounds = new RectangleF(0.5F, 0.5F, Width - 1.5F, Height - 1.5F);
            float radius = bounds.Height / 2.0F;

            using (GraphicsPath path = GdiHelpers.CreateRoundedRectPath(bounds, radius))
            using (SolidBrush fillBrush = new SolidBrush(pillFill))
            using (Pen borderPen = new Pen(pillBorder, 1F))
            {
                e.Graphics.FillPath(fillBrush, path);
                e.Graphics.DrawPath(borderPen, path);
            }

            Size textSize = TextRenderer.MeasureText(
                Text,
                Font,
                new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);
            float gap = dotSize * 0.85F;
            float contentW = dotSize + gap + textSize.Width;
            float startX = (Width - contentW) / 2.0F;
            float dotY = (Height - dotSize) / 2.0F;
            using (SolidBrush dotBrush = new SolidBrush(dotColor))
            {
                e.Graphics.FillEllipse(dotBrush, startX, dotY, dotSize, dotSize);
            }

            int textX = (int)Math.Round(startX + dotSize + gap);
            Rectangle textRect = new Rectangle(textX, 0, Math.Max(1, Width - textX), Height);
            TextRenderer.DrawText(
                e.Graphics,
                Text,
                Font,
                textRect,
                labelColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
        }
    }

    internal sealed class InlineStatusRow : Control
    {
        private Color dotColor = Color.FromArgb(34, 197, 94);
        private Color textColor = Color.FromArgb(148, 163, 184);
        private float dotSize = 8F;
        private float dotGap = 8F;

        public InlineStatusRow()
        {
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.UserPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw |
                ControlStyles.SupportsTransparentBackColor,
                true);
            BackColor = Color.Transparent;
        }

        public float DotSize
        {
            get { return dotSize; }
            set { dotSize = value; Invalidate(); }
        }

        public float DotGap
        {
            get { return dotGap; }
            set { dotGap = value; Invalidate(); }
        }

        public void SetStatus(string text, Color dot, Color fg)
        {
            Text = text;
            dotColor = dot;
            textColor = fg;
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            float dotY = (Height - dotSize) / 2.0F;
            using (SolidBrush dotBrush = new SolidBrush(dotColor))
            {
                e.Graphics.FillEllipse(dotBrush, 0F, dotY, dotSize, dotSize);
            }

            int textX = (int)Math.Ceiling(dotSize + dotGap);
            Rectangle textRect = new Rectangle(textX, 0, Math.Max(1, Width - textX), Height);
            TextRenderer.DrawText(
                e.Graphics,
                Text,
                Font,
                textRect,
                textColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
        }
    }

    internal sealed class ModernToggleSwitch : Control
    {
        private bool isChecked;
        private bool hovered;

        public event EventHandler Toggled;

        public ModernToggleSwitch()
        {
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.UserPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw |
                ControlStyles.SupportsTransparentBackColor,
                true);
            BackColor = Color.Transparent;
            Cursor = Cursors.Hand;
        }

        public bool Checked
        {
            get { return isChecked; }
            set
            {
                if (isChecked != value)
                {
                    isChecked = value;
                    Invalidate();
                }
            }
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            hovered = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            hovered = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnClick(EventArgs e)
        {
            isChecked = !isChecked;
            Invalidate();
            if (Toggled != null)
            {
                Toggled(this, EventArgs.Empty);
            }
            base.OnClick(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            RectangleF track = new RectangleF(1F, 1F, Width - 2.5F, Height - 2.5F);
            float radius = track.Height / 2.0F;

            using (GraphicsPath path = GdiHelpers.CreateRoundedRectPath(track, radius))
            {
                if (isChecked)
                {
                    Color c1 = hovered ? Color.FromArgb(78, 198, 250) : Color.FromArgb(56, 189, 248);
                    Color c2 = hovered ? Color.FromArgb(115, 134, 255) : Color.FromArgb(99, 120, 255);
                    using (LinearGradientBrush onBrush = new LinearGradientBrush(track, c1, c2, LinearGradientMode.Horizontal))
                    {
                        e.Graphics.FillPath(onBrush, path);
                    }
                }
                else
                {
                    Color offFill = hovered ? Color.FromArgb(48, 61, 94) : Color.FromArgb(39, 50, 77);
                    using (SolidBrush offBrush = new SolidBrush(offFill))
                    using (Pen offBorder = new Pen(Color.FromArgb(62, 78, 117), 1F))
                    {
                        e.Graphics.FillPath(offBrush, path);
                        e.Graphics.DrawPath(offBorder, path);
                    }
                }
            }

            float thumbPad = Math.Max(3F, track.Height * 0.14F);
            float thumbSize = track.Height - (thumbPad * 2.0F);
            float thumbX = isChecked ? (track.Right - thumbPad - thumbSize) : (track.X + thumbPad);
            float thumbY = track.Y + thumbPad;

            using (SolidBrush thumbBrush = new SolidBrush(Color.White))
            {
                e.Graphics.FillEllipse(thumbBrush, thumbX, thumbY, thumbSize, thumbSize);
            }
        }
    }

    internal sealed class DarkTrayColorTable : ProfessionalColorTable
    {
        private static readonly Color Bg = Color.FromArgb(19, 26, 44);
        private static readonly Color HoverBg = Color.FromArgb(31, 43, 71);
        private static readonly Color BorderCol = Color.FromArgb(38, 51, 84);
        private static readonly Color AccentBg = Color.FromArgb(44, 62, 102);

        public override Color ToolStripDropDownBackground { get { return Bg; } }
        public override Color MenuBorder { get { return BorderCol; } }
        public override Color MenuItemBorder { get { return HoverBg; } }
        public override Color MenuItemSelected { get { return HoverBg; } }
        public override Color MenuItemSelectedGradientBegin { get { return HoverBg; } }
        public override Color MenuItemSelectedGradientEnd { get { return HoverBg; } }
        public override Color ImageMarginGradientBegin { get { return Bg; } }
        public override Color ImageMarginGradientMiddle { get { return Bg; } }
        public override Color ImageMarginGradientEnd { get { return Bg; } }
        public override Color SeparatorDark { get { return BorderCol; } }
        public override Color SeparatorLight { get { return BorderCol; } }
        public override Color CheckBackground { get { return AccentBg; } }
        public override Color CheckSelectedBackground { get { return AccentBg; } }
    }

    internal sealed class DarkTrayMenuRenderer : ToolStripProfessionalRenderer
    {
        public DarkTrayMenuRenderer() : base(new DarkTrayColorTable())
        {
            RoundedEdges = true;
        }

        protected override void OnRenderItemText(ToolStripItemTextRenderEventArgs e)
        {
            if (e.Item.Enabled)
            {
                e.TextColor = Color.FromArgb(241, 245, 249);
            }
            else
            {
                e.TextColor = Color.FromArgb(148, 163, 184);
            }
            base.OnRenderItemText(e);
        }

        protected override void OnRenderItemCheck(ToolStripItemImageRenderEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            Rectangle r = e.ImageRectangle;
            using (SolidBrush bg = new SolidBrush(Color.FromArgb(56, 189, 248)))
            using (GraphicsPath box = GdiHelpers.CreateRoundedRectPath(new RectangleF(r.X + 2, r.Y + 2, r.Width - 4, r.Height - 4), 4F))
            {
                e.Graphics.FillPath(bg, box);
            }
            using (Pen tick = new Pen(Color.FromArgb(11, 16, 26), 2F))
            {
                tick.StartCap = LineCap.Round;
                tick.EndCap = LineCap.Round;
                e.Graphics.DrawLines(tick, new PointF[]
                {
                    new PointF(r.X + r.Width * 0.28F, r.Y + r.Height * 0.52F),
                    new PointF(r.X + r.Width * 0.44F, r.Y + r.Height * 0.68F),
                    new PointF(r.X + r.Width * 0.72F, r.Y + r.Height * 0.34F)
                });
            }
        }
    }

    internal sealed class GoogleAccountDialog : Form
    {
        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        private readonly string agyExePath;
        private readonly int port;
        private readonly float dpiScale;
        private readonly Action onAccountChanged;

        private Label headlineLabel;
        private Label subLabel;
        private InlineStatusRow statusRow;
        private RoundedCard codeCard;
        private TextBox codeBox;
        private RoundedButton sendCodeBtn;
        private RoundedButton primaryBtn;
        private RoundedButton secondaryBtn;
        private RoundedButton closeBtn;

        private Process loginProc;
        private string detectedLoginUrl;
        private bool signedIn;
        private string currentEmail;
        private bool inLoginFlow;
        private bool loginSuccess;
        private bool busy;
        private bool closing;

        public GoogleAccountDialog(
            string agyExePath,
            int port,
            Icon appIcon,
            float dpiScale,
            bool initialSignedIn,
            string initialEmail,
            Action onAccountChanged)
        {
            this.agyExePath = agyExePath;
            this.port = port;
            this.dpiScale = dpiScale;
            this.signedIn = initialSignedIn;
            this.currentEmail = initialEmail;
            this.onAccountChanged = onAccountChanged;

            DoubleBuffered = true;
            AutoScaleMode = AutoScaleMode.None;
            Text = "Akun Google";
            Icon = appIcon;
            BackColor = Color.FromArgb(11, 16, 26);
            ForeColor = Color.FromArgb(241, 245, 249);
            Font = new Font("Segoe UI", 9.5F, FontStyle.Regular);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;

            BuildUi();
            if (signedIn)
            {
                ApplySignedInState();
            }
            else
            {
                StartSilentBrowserLogin();
            }
        }

        private int S(int px)
        {
            return (int)Math.Round(px * dpiScale);
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            DwmChrome.ApplyDarkWindow(Handle);
        }

        private void BuildUi()
        {
            Color cardDark = Color.FromArgb(19, 26, 44);
            Color borderDark = Color.FromArgb(35, 47, 77);
            Color textPrimary = Color.FromArgb(241, 245, 249);
            Color textSecondary = Color.FromArgb(148, 163, 184);

            ClientSize = new Size(S(404), S(248));
            int pad = S(20);
            int contentW = S(364);

            Label title = new Label();
            title.Text = "Akun Google";
            title.Font = new Font("Segoe UI Semibold", 12.5F, FontStyle.Bold);
            title.ForeColor = textPrimary;
            title.BackColor = Color.Transparent;
            title.AutoSize = true;
            title.Location = new Point(pad, S(14));
            Controls.Add(title);

            Label subtitle = new Label();
            subtitle.Text = "Kelola akun Google untuk layanan AI di Microsoft Office";
            subtitle.Font = new Font("Segoe UI", 8.75F, FontStyle.Regular);
            subtitle.ForeColor = textSecondary;
            subtitle.BackColor = Color.Transparent;
            subtitle.AutoSize = true;
            subtitle.Location = new Point(pad, S(39));
            Controls.Add(subtitle);

            RoundedCard infoCard = new RoundedCard();
            infoCard.Location = new Point(pad, S(70));
            infoCard.Size = new Size(contentW, S(104));
            infoCard.FillColor = cardDark;
            infoCard.BorderColor = borderDark;
            infoCard.CornerRadius = S(13);
            Controls.Add(infoCard);

            headlineLabel = new Label();
            headlineLabel.Font = new Font("Segoe UI Semibold", 10.75F, FontStyle.Bold);
            headlineLabel.ForeColor = textPrimary;
            headlineLabel.BackColor = Color.Transparent;
            headlineLabel.TextAlign = ContentAlignment.MiddleLeft;
            headlineLabel.Location = new Point(S(16), S(14));
            headlineLabel.Size = new Size(S(332), S(24));
            infoCard.Controls.Add(headlineLabel);

            subLabel = new Label();
            subLabel.Font = new Font("Segoe UI", 8.75F, FontStyle.Regular);
            subLabel.ForeColor = textSecondary;
            subLabel.BackColor = Color.Transparent;
            subLabel.TextAlign = ContentAlignment.MiddleLeft;
            subLabel.Location = new Point(S(16), S(40));
            subLabel.Size = new Size(S(332), S(22));
            infoCard.Controls.Add(subLabel);

            Panel divider = new Panel();
            divider.Location = new Point(S(16), S(68));
            divider.Size = new Size(S(332), 1);
            divider.BackColor = Color.FromArgb(30, 41, 66);
            infoCard.Controls.Add(divider);

            statusRow = new InlineStatusRow();
            statusRow.Location = new Point(S(16), S(75));
            statusRow.Size = new Size(S(332), S(22));
            statusRow.DotSize = S(8);
            statusRow.DotGap = S(8);
            statusRow.Font = new Font("Segoe UI", 8.5F, FontStyle.Regular);
            infoCard.Controls.Add(statusRow);

            // Fallback kode otorisasi (hanya muncul jika diminta agy)
            codeCard = new RoundedCard();
            codeCard.Location = new Point(pad, S(186));
            codeCard.Size = new Size(contentW, S(46));
            codeCard.FillColor = cardDark;
            codeCard.BorderColor = borderDark;
            codeCard.CornerRadius = S(10);
            codeCard.Visible = false;
            Controls.Add(codeCard);

            codeBox = new TextBox();
            codeBox.BorderStyle = BorderStyle.None;
            codeBox.BackColor = cardDark;
            codeBox.ForeColor = textPrimary;
            codeBox.Font = new Font("Segoe UI", 9.5F, FontStyle.Regular);
            codeBox.Location = new Point(S(12), S(14));
            codeBox.Size = new Size(S(244), S(20));
            codeCard.Controls.Add(codeBox);

            sendCodeBtn = new RoundedButton();
            sendCodeBtn.Location = new Point(S(264), S(7));
            sendCodeBtn.Size = new Size(S(92), S(32));
            sendCodeBtn.CornerRadius = S(8);
            sendCodeBtn.Font = new Font("Segoe UI Semibold", 8.5F, FontStyle.Bold);
            sendCodeBtn.Text = "Kirim Kode";
            sendCodeBtn.UseGradient = true;
            sendCodeBtn.Click += OnSendCodeClick;
            codeCard.Controls.Add(sendCodeBtn);

            primaryBtn = new RoundedButton();
            primaryBtn.Location = new Point(pad, S(190));
            primaryBtn.Size = new Size(S(180), S(38));
            primaryBtn.CornerRadius = S(9);
            primaryBtn.Font = new Font("Segoe UI Semibold", 9.25F, FontStyle.Bold);
            primaryBtn.UseGradient = true;
            primaryBtn.Click += OnPrimaryClick;
            Controls.Add(primaryBtn);

            secondaryBtn = new RoundedButton();
            secondaryBtn.Location = new Point(pad + S(190), S(190));
            secondaryBtn.Size = new Size(S(98), S(38));
            secondaryBtn.CornerRadius = S(9);
            secondaryBtn.Font = new Font("Segoe UI", 9F, FontStyle.Regular);
            secondaryBtn.FillColor = Color.FromArgb(56, 23, 34);
            secondaryBtn.HoverColor = Color.FromArgb(74, 29, 44);
            secondaryBtn.PressColor = Color.FromArgb(44, 18, 27);
            secondaryBtn.BorderColor = Color.FromArgb(127, 39, 56);
            secondaryBtn.TextColor = Color.FromArgb(253, 164, 175);
            secondaryBtn.Click += OnSecondaryClick;
            Controls.Add(secondaryBtn);

            closeBtn = new RoundedButton();
            closeBtn.Location = new Point(pad + S(296), S(190));
            closeBtn.Size = new Size(S(68), S(38));
            closeBtn.CornerRadius = S(9);
            closeBtn.Font = new Font("Segoe UI", 9F, FontStyle.Regular);
            closeBtn.FillColor = Color.FromArgb(26, 35, 56);
            closeBtn.HoverColor = Color.FromArgb(36, 48, 76);
            closeBtn.PressColor = Color.FromArgb(20, 27, 44);
            closeBtn.BorderColor = Color.FromArgb(45, 59, 92);
            closeBtn.TextColor = textPrimary;
            closeBtn.Text = "Tutup";
            closeBtn.Click += OnCloseBtnClick;
            Controls.Add(closeBtn);
        }

        private void LayoutButtonsForMode(bool showSecondary, bool showCodeInput)
        {
            int pad = S(20);
            int contentW = S(364);
            int btnY = showCodeInput ? S(244) : S(190);
            ClientSize = new Size(S(404), showCodeInput ? S(302) : S(248));
            codeCard.Visible = showCodeInput;

            if (loginSuccess)
            {
                primaryBtn.Visible = true;
                primaryBtn.Location = new Point(pad, btnY);
                primaryBtn.Size = new Size(contentW, S(38));
                secondaryBtn.Visible = false;
                closeBtn.Visible = false;
            }
            else if (inLoginFlow)
            {
                if (!string.IsNullOrEmpty(detectedLoginUrl))
                {
                    primaryBtn.Visible = true;
                    primaryBtn.Location = new Point(pad, btnY);
                    primaryBtn.Size = new Size(S(244), S(38));
                    secondaryBtn.Visible = false;
                    closeBtn.Visible = true;
                    closeBtn.Location = new Point(pad + S(254), btnY);
                    closeBtn.Size = new Size(S(110), S(38));
                }
                else
                {
                    primaryBtn.Visible = false;
                    secondaryBtn.Visible = false;
                    closeBtn.Visible = true;
                    closeBtn.Location = new Point(pad, btnY);
                    closeBtn.Size = new Size(contentW, S(38));
                }
            }
            else if (showSecondary)
            {
                primaryBtn.Visible = true;
                primaryBtn.Location = new Point(pad, btnY);
                primaryBtn.Size = new Size(S(172), S(38));
                secondaryBtn.Visible = true;
                secondaryBtn.Location = new Point(pad + S(182), btnY);
                secondaryBtn.Size = new Size(S(96), S(38));
                closeBtn.Visible = true;
                closeBtn.Location = new Point(pad + S(288), btnY);
                closeBtn.Size = new Size(S(76), S(38));
            }
            else
            {
                primaryBtn.Visible = true;
                primaryBtn.Location = new Point(pad, btnY);
                primaryBtn.Size = new Size(S(268), S(38));
                secondaryBtn.Visible = false;
                closeBtn.Visible = true;
                closeBtn.Location = new Point(pad + S(278), btnY);
                closeBtn.Size = new Size(S(86), S(38));
            }
        }

        private void ApplySignedInState()
        {
            inLoginFlow = false;
            loginSuccess = false;
            busy = false;
            headlineLabel.Text = "Akun Google Terhubung";
            subLabel.Text = !string.IsNullOrEmpty(currentEmail)
                ? currentEmail
                : "Sesi langganan Google resmi aktif";
            statusRow.SetStatus(
                "Siap digunakan di Word, Excel & PowerPoint",
                Color.FromArgb(34, 197, 94),
                Color.FromArgb(148, 163, 184));
            primaryBtn.Text = "Ganti Akun";
            primaryBtn.UseGradient = true;
            primaryBtn.Enabled = true;
            secondaryBtn.Text = "Keluar Akun";
            secondaryBtn.Enabled = true;
            closeBtn.Text = "Tutup";
            closeBtn.Enabled = true;
            LayoutButtonsForMode(true, false);
        }

        private void ApplySignedOutState()
        {
            inLoginFlow = false;
            loginSuccess = false;
            busy = false;
            headlineLabel.Text = "Belum Login Akun Google";
            subLabel.Text = "Masuk menggunakan akun Google untuk memakai asisten AI";
            statusRow.SetStatus(
                "Akun Google saat ini dalam keadaan keluar",
                Color.FromArgb(245, 158, 11),
                Color.FromArgb(148, 163, 184));
            primaryBtn.Text = "Login Sekarang";
            primaryBtn.UseGradient = true;
            primaryBtn.Enabled = true;
            closeBtn.Text = "Tutup";
            closeBtn.Enabled = true;
            LayoutButtonsForMode(false, false);
        }

        private void StartSilentBrowserLogin()
        {
            KillLoginProcess();
            detectedLoginUrl = null;
            inLoginFlow = true;
            loginSuccess = false;
            busy = true;

            headlineLabel.Text = "Menunggu login di browser...";
            subLabel.Text = "Selesaikan masuk akun Google di browser yang terbuka otomatis.";
            statusRow.SetStatus(
                "Menghubungkan ke akun Google (tanpa jendela CMD)...",
                Color.FromArgb(245, 158, 11),
                Color.FromArgb(148, 163, 184));
            primaryBtn.Text = "Buka Ulang Browser";
            primaryBtn.UseGradient = true;
            primaryBtn.Enabled = true;
            closeBtn.Text = "Batal";
            closeBtn.Enabled = true;
            LayoutButtonsForMode(false, false);

            ThreadPool.QueueUserWorkItem(delegate
            {
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = agyExePath;
                    psi.Arguments = "login";
                    psi.UseShellExecute = false;
                    psi.CreateNoWindow = true;
                    psi.WindowStyle = ProcessWindowStyle.Hidden;
                    psi.RedirectStandardOutput = true;
                    psi.RedirectStandardError = true;
                    psi.RedirectStandardInput = true;

                    Process proc = new Process();
                    proc.StartInfo = psi;
                    proc.EnableRaisingEvents = true;
                    proc.OutputDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (!string.IsNullOrEmpty(e.Data))
                        {
                            HandleLoginOutputLine(e.Data);
                        }
                    };
                    proc.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (!string.IsNullOrEmpty(e.Data))
                        {
                            HandleLoginOutputLine(e.Data);
                        }
                    };
                    proc.Exited += delegate
                    {
                        int exitCode = -1;
                        try
                        {
                            exitCode = proc.ExitCode;
                        }
                        catch
                        {
                        }
                        HandleLoginProcessExited(exitCode);
                    };

                    loginProc = proc;
                    proc.Start();
                    proc.BeginOutputReadLine();
                    proc.BeginErrorReadLine();
                }
                catch (Exception ex)
                {
                    if (!closing && !IsDisposed && IsHandleCreated)
                    {
                        try
                        {
                            BeginInvoke(new MethodInvoker(delegate
                            {
                                inLoginFlow = false;
                                busy = false;
                                headlineLabel.Text = "Gagal Memulai Login";
                                subLabel.Text = ex.Message;
                                statusRow.SetStatus(
                                    "Pastikan aplikasi Google Antigravity terpasang",
                                    Color.FromArgb(239, 68, 68),
                                    Color.FromArgb(148, 163, 184));
                                primaryBtn.Text = "Coba Lagi";
                                closeBtn.Text = "Tutup";
                                LayoutButtonsForMode(false, false);
                            }));
                        }
                        catch
                        {
                        }
                    }
                }
            });
        }

        private void HandleLoginOutputLine(string line)
        {
            if (closing || IsDisposed)
            {
                return;
            }

            string foundUrl = null;
            int httpIdx = line.IndexOf("https://accounts.google.com/", StringComparison.OrdinalIgnoreCase);
            if (httpIdx >= 0)
            {
                int endIdx = line.IndexOf(' ', httpIdx);
                foundUrl = endIdx > httpIdx ? line.Substring(httpIdx, endIdx - httpIdx) : line.Substring(httpIdx).Trim();
            }

            bool asksCode =
                line.IndexOf("authorization code", StringComparison.OrdinalIgnoreCase) >= 0 ||
                line.IndexOf("paste", StringComparison.OrdinalIgnoreCase) >= 0;

            if (foundUrl != null || asksCode)
            {
                if (IsHandleCreated)
                {
                    try
                    {
                        BeginInvoke(new MethodInvoker(delegate
                        {
                            if (foundUrl != null && string.IsNullOrEmpty(detectedLoginUrl))
                            {
                                detectedLoginUrl = foundUrl;
                            }
                            if (asksCode)
                            {
                                subLabel.Text = "Tempel kode otorisasi dari browser jika diminta:";
                            }
                            LayoutButtonsForMode(false, codeCard.Visible || asksCode);
                        }));
                    }
                    catch
                    {
                    }
                }
            }
        }

        private void BringDialogToForeground()
        {
            if (closing || IsDisposed || !IsHandleCreated)
            {
                return;
            }
            try
            {
                if (Owner != null && !Owner.IsDisposed)
                {
                    if (!Owner.Visible)
                    {
                        Owner.Show();
                    }
                    if (Owner.WindowState == FormWindowState.Minimized)
                    {
                        Owner.WindowState = FormWindowState.Normal;
                    }
                    Owner.BringToFront();
                }

                if (WindowState == FormWindowState.Minimized)
                {
                    WindowState = FormWindowState.Normal;
                }
                TopMost = true;
                BringToFront();
                Activate();
                SetForegroundWindow(Handle);

                System.Windows.Forms.Timer resetTopTimer = new System.Windows.Forms.Timer();
                resetTopTimer.Interval = 150;
                resetTopTimer.Tick += delegate
                {
                    resetTopTimer.Stop();
                    resetTopTimer.Dispose();
                    if (!closing && !IsDisposed)
                    {
                        TopMost = false;
                    }
                };
                resetTopTimer.Start();
            }
            catch
            {
            }
        }

        private void HandleLoginProcessExited(int exitCode)
        {
            if (closing || IsDisposed)
            {
                return;
            }

            string email = null;
            bool ok = exitCode == 0;
            if (ok)
            {
                email = EngineControlForm.QueryGoogleEmailSync(agyExePath);
            }

            if (IsHandleCreated)
            {
                try
                {
                    BeginInvoke(new MethodInvoker(delegate
                    {
                        busy = false;
                        inLoginFlow = false;
                        if (ok)
                        {
                            signedIn = true;
                            currentEmail = email;
                            loginSuccess = true;
                            headlineLabel.Text = "Berhasil Terhubung!";
                            subLabel.Text = !string.IsNullOrEmpty(email)
                                ? email
                                : "Akun Google siap digunakan di Office.";
                            statusRow.SetStatus(
                                "Sesi Google aktif untuk Word, Excel & PowerPoint",
                                Color.FromArgb(34, 197, 94),
                                Color.FromArgb(148, 163, 184));
                            primaryBtn.Text = "Selesai";
                            primaryBtn.UseGradient = true;
                            LayoutButtonsForMode(false, false);
                            if (onAccountChanged != null)
                            {
                                onAccountChanged();
                            }
                            try
                            {
                                string successUrl = "https://localhost:" + port + "/auth-success";
                                if (!string.IsNullOrEmpty(email))
                                {
                                    successUrl += "?email=" + Uri.EscapeDataString(email);
                                }
                                Process.Start(successUrl);
                            }
                            catch
                            {
                                BringDialogToForeground();
                            }
                        }
                        else
                        {
                            headlineLabel.Text = "Login Belum Selesai";
                            subLabel.Text = "Proses login dibatalkan atau terputus.";
                            statusRow.SetStatus(
                                "Klik Coba Lagi untuk membuka browser",
                                Color.FromArgb(245, 158, 11),
                                Color.FromArgb(148, 163, 184));
                            primaryBtn.Text = "Coba Lagi";
                            primaryBtn.UseGradient = true;
                            closeBtn.Text = "Tutup";
                            LayoutButtonsForMode(false, false);
                            BringDialogToForeground();
                        }
                    }));
                }
                catch
                {
                }
            }
        }

        private void RunSilentLogout(bool startRelogin)
        {
            busy = true;
            primaryBtn.Enabled = false;
            secondaryBtn.Enabled = false;
            closeBtn.Enabled = false;
            headlineLabel.Text = "Mengeluarkan akun...";
            subLabel.Text = "Mohon tunggu sebentar...";
            statusRow.SetStatus(
                "Membersihkan sesi akun Google saat ini...",
                Color.FromArgb(245, 158, 11),
                Color.FromArgb(148, 163, 184));

            ThreadPool.QueueUserWorkItem(delegate
            {
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = agyExePath;
                    psi.Arguments = "logout";
                    psi.UseShellExecute = false;
                    psi.CreateNoWindow = true;
                    psi.WindowStyle = ProcessWindowStyle.Hidden;
                    using (Process p = Process.Start(psi))
                    {
                        if (p != null)
                        {
                            p.WaitForExit(5000);
                        }
                    }
                }
                catch
                {
                }

                if (!closing && !IsDisposed && IsHandleCreated)
                {
                    try
                    {
                        BeginInvoke(new MethodInvoker(delegate
                        {
                            signedIn = false;
                            currentEmail = null;
                            if (onAccountChanged != null)
                            {
                                onAccountChanged();
                            }
                            if (startRelogin)
                            {
                                StartSilentBrowserLogin();
                            }
                            else
                            {
                                ApplySignedOutState();
                            }
                        }));
                    }
                    catch
                    {
                    }
                }
            });
        }

        private void OnSendCodeClick(object sender, EventArgs e)
        {
            if (loginProc == null)
            {
                return;
            }
            string code = codeBox.Text != null ? codeBox.Text.Trim() : "";
            if (string.IsNullOrEmpty(code))
            {
                return;
            }
            try
            {
                loginProc.StandardInput.WriteLine(code);
                loginProc.StandardInput.Flush();
                sendCodeBtn.Enabled = false;
                statusRow.SetStatus(
                    "Memverifikasi kode otorisasi...",
                    Color.FromArgb(245, 158, 11),
                    Color.FromArgb(148, 163, 184));
            }
            catch
            {
            }
        }

        private void OnPrimaryClick(object sender, EventArgs e)
        {
            if (loginSuccess)
            {
                DialogResult = DialogResult.OK;
                Close();
                return;
            }
            if (inLoginFlow)
            {
                if (!string.IsNullOrEmpty(detectedLoginUrl))
                {
                    try
                    {
                        Process.Start(detectedLoginUrl);
                    }
                    catch
                    {
                    }
                }
                return;
            }
            if (busy)
            {
                return;
            }
            if (signedIn)
            {
                RunSilentLogout(true);
            }
            else
            {
                StartSilentBrowserLogin();
            }
        }

        private void OnSecondaryClick(object sender, EventArgs e)
        {
            if (!busy && signedIn)
            {
                RunSilentLogout(false);
            }
        }

        private void OnCloseBtnClick(object sender, EventArgs e)
        {
            Close();
        }

        private void KillLoginProcess()
        {
            if (loginProc != null)
            {
                try
                {
                    if (!loginProc.HasExited)
                    {
                        loginProc.Kill();
                        loginProc.WaitForExit(1500);
                    }
                }
                catch
                {
                }
                try
                {
                    loginProc.Dispose();
                }
                catch
                {
                }
                loginProc = null;
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            closing = true;
            KillLoginProcess();
            base.OnFormClosing(e);
        }
    }

    internal sealed class EngineControlForm : Form
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        private const string MutexName = "Local\\AntigravityOffice_Mutex";
        private const string ShowEventName = "Local\\AntigravityOffice_ShowGuiEvent";
        private const string RunRegPath = "Software\\Microsoft\\Windows\\CurrentVersion\\Run";
        private const string RunRegName = "AntigravityOffice";

        private readonly string rootDir;
        private readonly int port;
        private readonly string bridgeEntry;
        private readonly string logDir;
        private readonly string stdoutLog;
        private readonly string stderrLog;
        private readonly object logLock = new object();
        private readonly EventWaitHandle showGuiEvent;
        private float dpiScale = 1.0F;

        private NotifyIcon notifyIcon;
        private ContextMenuStrip trayMenu;
        private ToolStripMenuItem trayStatusItem;
        private ToolStripMenuItem trayOpenItem;
        private ToolStripMenuItem trayToggleEngineItem;
        private ToolStripMenuItem trayRestartItem;
        private ToolStripMenuItem trayLoginItem;
        private ToolStripMenuItem trayAutoStartItem;
        private ToolStripMenuItem trayExitItem;

        private Label statusHeadlineLabel;
        private Label statusDescLabel;
        private InlineStatusRow googleStatusRow;
        private StatusPill statusPill;
        private RoundedButton toggleServiceBtn;
        private RoundedButton reloadBtn;
        private ModernToggleSwitch autoStartSwitch;
        private RoundedButton loginBtn;
        private RoundedButton exitBtn;

        private System.Windows.Forms.Timer pollTimer;
        private Process bridgeProc;
        private int externalBridgePid;
        private bool userStopped;
        private bool isExiting;
        private bool hasShownHideTip;
        private bool syncingAutoStart;
        private bool healthCheckInFlight;
        private bool lastKnownActive;
        private bool lastAgyReady = true;
        private bool googleSignedIn;
        private string googleAccountEmail;
        private string lastHealthError;
        private int crashCount;
        private DateTime crashWindowStart = DateTime.UtcNow;
        private Icon appIcon;
        private Image logoImage;

        [STAThread]
        private static void Main(string[] args)
        {
            try
            {
                SetProcessDPIAware();
            }
            catch
            {
            }

            ServicePointManager.SecurityProtocol = (SecurityProtocolType)3072; // TLS 1.2
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string parsedRoot = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", ".."));
            int parsedPort = 3791;
            bool startMinimized = false;

            for (int i = 0; i < args.Length; i++)
            {
                string arg = args[i];
                if (string.Equals(arg, "--root", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                {
                    parsedRoot = args[++i];
                }
                else if (string.Equals(arg, "--port", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                {
                    int p;
                    if (int.TryParse(args[++i], out p) && p > 0 && p <= 65535)
                    {
                        parsedPort = p;
                    }
                }
                else if (string.Equals(arg, "--minimized", StringComparison.OrdinalIgnoreCase))
                {
                    startMinimized = true;
                }
            }

            bool createdNew = false;
            using (Mutex instanceMutex = new Mutex(true, MutexName, out createdNew))
            {
                if (!createdNew)
                {
                    try
                    {
                        using (EventWaitHandle existingEvent = EventWaitHandle.OpenExisting(ShowEventName))
                        {
                            existingEvent.Set();
                        }
                    }
                    catch
                    {
                    }
                    return;
                }

                EventWaitHandle showEvent = new EventWaitHandle(false, EventResetMode.AutoReset, ShowEventName);
                try
                {
                    using (EngineControlForm form = new EngineControlForm(parsedRoot, parsedPort, showEvent))
                    {
                        if (!startMinimized)
                        {
                            form.ShowControlPanel();
                        }
                        Application.Run();
                    }
                }
                finally
                {
                    showEvent.Dispose();
                }
            }
        }

        public EngineControlForm(string rootDir, int port, EventWaitHandle showGuiEvent)
        {
            this.rootDir = Path.GetFullPath(rootDir);
            this.port = port;
            this.showGuiEvent = showGuiEvent;
            this.bridgeEntry = Path.Combine(this.rootDir, "apps", "bridge", "dist", "index.js");
            this.logDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "AntigravityOffice",
                "logs");
            Directory.CreateDirectory(this.logDir);
            this.stdoutLog = Path.Combine(this.logDir, "bridge-stdout.log");
            this.stderrLog = Path.Combine(this.logDir, "bridge-stderr.log");

            using (Graphics g = Graphics.FromHwnd(IntPtr.Zero))
            {
                dpiScale = Math.Max(1.0F, g.DpiX / 96.0F);
            }

            DoubleBuffered = true;
            AutoScaleMode = AutoScaleMode.None;

            LoadIcons();
            InitializeUi();
            InitializeTray();
            if (!IsHandleCreated)
            {
                CreateHandle();
            }

            SyncAutoStartControls();
            StartShowEventListener();
            RefreshGoogleAccountStatusAsync();

            pollTimer = new System.Windows.Forms.Timer();
            pollTimer.Interval = 3000;
            pollTimer.Tick += OnPollTimerTick;
            pollTimer.Start();

            if (!File.Exists(this.bridgeEntry))
            {
                lastKnownActive = false;
                lastHealthError = "Komponen layanan belum tersedia. Jalankan installer ulang.";
                UpdateUiState();
            }
            else
            {
                StartEngine();
                TriggerHealthCheck();
            }
        }

        private int S(int px)
        {
            return (int)Math.Round(px * dpiScale);
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            DwmChrome.ApplyDarkWindow(Handle);
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            base.OnPaintBackground(e);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            try
            {
                int glowW = S(280);
                int glowH = S(220);
                using (GraphicsPath glowPath = new GraphicsPath())
                {
                    glowPath.AddEllipse(-S(70), -S(60), glowW, glowH);
                    using (PathGradientBrush glow = new PathGradientBrush(glowPath))
                    {
                        glow.CenterColor = Color.FromArgb(26, 99, 120, 255);
                        glow.SurroundColors = new Color[] { Color.FromArgb(0, 11, 16, 26) };
                        e.Graphics.FillRectangle(glow, 0, 0, glowW, glowH);
                    }
                }
            }
            catch
            {
            }
        }

        private void LoadIcons()
        {
            try
            {
                appIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch
            {
                appIcon = null;
            }

            if (appIcon == null)
            {
                string icon32 = ResolveAssetPath("antigravity-icon-32.png");
                if (icon32 != null)
                {
                    try
                    {
                        using (Bitmap bmp = new Bitmap(icon32))
                        {
                            appIcon = Icon.FromHandle(bmp.GetHicon());
                        }
                    }
                    catch
                    {
                        appIcon = SystemIcons.Application;
                    }
                }
                else
                {
                    appIcon = SystemIcons.Application;
                }
            }

            string icon80 = ResolveAssetPath("antigravity-icon-80.png");
            string icon64 = icon80 != null ? icon80 : ResolveAssetPath("antigravity-icon-64.png");
            if (icon64 != null)
            {
                try
                {
                    int target = S(44);
                    using (Bitmap raw = new Bitmap(icon64))
                    {
                        Bitmap scaled = new Bitmap(target, target);
                        using (Graphics g = Graphics.FromImage(scaled))
                        {
                            g.SmoothingMode = SmoothingMode.AntiAlias;
                            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                            g.DrawImage(raw, 0, 0, target, target);
                        }
                        logoImage = scaled;
                    }
                }
                catch
                {
                    logoImage = null;
                }
            }
            if (logoImage == null && appIcon != null)
            {
                try
                {
                    logoImage = appIcon.ToBitmap();
                }
                catch
                {
                    logoImage = null;
                }
            }
        }

        private string ResolveAssetPath(string fileName)
        {
            string[] candidates = new string[]
            {
                Path.Combine(rootDir, "apps", "addin", "dist", "assets", fileName),
                Path.Combine(rootDir, "apps", "addin", "public", "assets", fileName)
            };
            for (int i = 0; i < candidates.Length; i++)
            {
                if (File.Exists(candidates[i]))
                {
                    return candidates[i];
                }
            }
            return null;
        }

        private void InitializeUi()
        {
            Color bgDark = Color.FromArgb(11, 16, 26);         // #0b101a
            Color cardDark = Color.FromArgb(19, 26, 44);       // #131a2c
            Color borderDark = Color.FromArgb(35, 47, 77);     // #232f4d
            Color textPrimary = Color.FromArgb(241, 245, 249); // #f1f5f9
            Color textSecondary = Color.FromArgb(148, 163, 184); // #94a3b8
            Color textMuted = Color.FromArgb(100, 116, 139);   // #64748b

            Text = "Antigravity for Office";
            Icon = appIcon;
            BackColor = bgDark;
            ForeColor = textPrimary;
            Font = new Font("Segoe UI", 9.5F, FontStyle.Regular);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            MinimizeBox = true;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(S(436), S(432));

            int pad = S(22);
            int contentW = S(392);

            // Header
            PictureBox logoBox = new PictureBox();
            logoBox.Location = new Point(pad, S(16));
            logoBox.Size = new Size(S(44), S(44));
            logoBox.SizeMode = PictureBoxSizeMode.StretchImage;
            logoBox.BackColor = Color.Transparent;
            if (logoImage != null)
            {
                logoBox.Image = logoImage;
            }
            Controls.Add(logoBox);

            Label headerTitle = new Label();
            headerTitle.Text = "Antigravity for Office";
            headerTitle.Font = new Font("Segoe UI Semibold", 13.5F, FontStyle.Bold);
            headerTitle.ForeColor = textPrimary;
            headerTitle.BackColor = Color.Transparent;
            headerTitle.AutoSize = true;
            headerTitle.Location = new Point(pad + S(56), S(16));
            Controls.Add(headerTitle);

            Label headerSub = new Label();
            headerSub.Text = "Asisten AI untuk Word, Excel & PowerPoint";
            headerSub.Font = new Font("Segoe UI", 9F, FontStyle.Regular);
            headerSub.ForeColor = textSecondary;
            headerSub.BackColor = Color.Transparent;
            headerSub.AutoSize = true;
            headerSub.Location = new Point(pad + S(57), S(41));
            Controls.Add(headerSub);

            // Status Card
            RoundedCard statusCard = new RoundedCard();
            statusCard.Location = new Point(pad, S(78));
            statusCard.Size = new Size(contentW, S(114));
            statusCard.FillColor = cardDark;
            statusCard.BorderColor = borderDark;
            statusCard.CornerRadius = S(14);
            Controls.Add(statusCard);

            statusHeadlineLabel = new Label();
            statusHeadlineLabel.Text = "Sedang menyalakan layanan...";
            statusHeadlineLabel.Font = new Font("Segoe UI Semibold", 11F, FontStyle.Bold);
            statusHeadlineLabel.ForeColor = textPrimary;
            statusHeadlineLabel.BackColor = Color.Transparent;
            statusHeadlineLabel.TextAlign = ContentAlignment.MiddleLeft;
            statusHeadlineLabel.Location = new Point(S(16), S(14));
            statusHeadlineLabel.Size = new Size(S(248), S(26));
            statusCard.Controls.Add(statusHeadlineLabel);

            statusPill = new StatusPill();
            statusPill.Location = new Point(contentW - S(16) - S(96), S(14));
            statusPill.Size = new Size(S(96), S(26));
            statusPill.RightEdge = contentW - S(16);
            statusPill.DotSize = S(7);
            statusPill.Font = new Font("Segoe UI Semibold", 8.25F, FontStyle.Bold);
            statusCard.Controls.Add(statusPill);

            statusDescLabel = new Label();
            statusDescLabel.Text = "Mohon tunggu sebentar...";
            statusDescLabel.Font = new Font("Segoe UI", 8.75F, FontStyle.Regular);
            statusDescLabel.ForeColor = textSecondary;
            statusDescLabel.BackColor = Color.Transparent;
            statusDescLabel.TextAlign = ContentAlignment.MiddleLeft;
            statusDescLabel.Location = new Point(S(16), S(44));
            statusDescLabel.Size = new Size(S(360), S(20));
            statusCard.Controls.Add(statusDescLabel);

            Panel cardDivider = new Panel();
            cardDivider.Location = new Point(S(16), S(74));
            cardDivider.Size = new Size(S(360), 1);
            cardDivider.BackColor = Color.FromArgb(30, 41, 66);
            statusCard.Controls.Add(cardDivider);

            googleStatusRow = new InlineStatusRow();
            googleStatusRow.Location = new Point(S(16), S(82));
            googleStatusRow.Size = new Size(S(360), S(24));
            googleStatusRow.DotSize = S(8);
            googleStatusRow.DotGap = S(8);
            googleStatusRow.Font = new Font("Segoe UI", 8.5F, FontStyle.Regular);
            googleStatusRow.SetStatus("Memeriksa status akun Google...", Color.FromArgb(245, 158, 11), textSecondary);
            statusCard.Controls.Add(googleStatusRow);

            // Primary Action Row
            toggleServiceBtn = new RoundedButton();
            toggleServiceBtn.Location = new Point(pad, S(206));
            toggleServiceBtn.Size = new Size(S(254), S(42));
            toggleServiceBtn.CornerRadius = S(10);
            toggleServiceBtn.Font = new Font("Segoe UI Semibold", 9.75F, FontStyle.Bold);
            toggleServiceBtn.Text = "Aktifkan Layanan";
            toggleServiceBtn.UseGradient = true;
            toggleServiceBtn.Click += OnToggleEngineClick;
            Controls.Add(toggleServiceBtn);

            reloadBtn = new RoundedButton();
            reloadBtn.Location = new Point(pad + S(264), S(206));
            reloadBtn.Size = new Size(S(128), S(42));
            reloadBtn.CornerRadius = S(10);
            reloadBtn.Font = new Font("Segoe UI Semibold", 9.25F, FontStyle.Regular);
            reloadBtn.FillColor = Color.FromArgb(26, 35, 56);
            reloadBtn.HoverColor = Color.FromArgb(36, 48, 76);
            reloadBtn.PressColor = Color.FromArgb(20, 27, 44);
            reloadBtn.BorderColor = Color.FromArgb(45, 59, 92);
            reloadBtn.TextColor = textPrimary;
            reloadBtn.Text = "Muat Ulang";
            reloadBtn.Click += OnRestartEngineClick;
            Controls.Add(reloadBtn);

            // Auto-Start Settings Card
            RoundedCard settingsCard = new RoundedCard();
            settingsCard.Location = new Point(pad, S(262));
            settingsCard.Size = new Size(contentW, S(62));
            settingsCard.FillColor = cardDark;
            settingsCard.BorderColor = borderDark;
            settingsCard.CornerRadius = S(12);
            settingsCard.Cursor = Cursors.Hand;
            Controls.Add(settingsCard);

            Label autoStartTitle = new Label();
            autoStartTitle.Text = "Aktif otomatis saat komputer nyala";
            autoStartTitle.Font = new Font("Segoe UI Semibold", 9.25F, FontStyle.Bold);
            autoStartTitle.ForeColor = textPrimary;
            autoStartTitle.BackColor = Color.Transparent;
            autoStartTitle.Location = new Point(S(16), S(11));
            autoStartTitle.Size = new Size(S(300), S(20));
            autoStartTitle.Cursor = Cursors.Hand;
            settingsCard.Controls.Add(autoStartTitle);

            Label autoStartSub = new Label();
            autoStartSub.Text = "Berjalan tenang di latar belakang tanpa jendela";
            autoStartSub.Font = new Font("Segoe UI", 8.25F, FontStyle.Regular);
            autoStartSub.ForeColor = textMuted;
            autoStartSub.BackColor = Color.Transparent;
            autoStartSub.Location = new Point(S(16), S(33));
            autoStartSub.Size = new Size(S(300), S(18));
            autoStartSub.Cursor = Cursors.Hand;
            settingsCard.Controls.Add(autoStartSub);

            autoStartSwitch = new ModernToggleSwitch();
            autoStartSwitch.Location = new Point(S(330), S(19));
            autoStartSwitch.Size = new Size(S(46), S(24));
            autoStartSwitch.Toggled += OnAutoStartSwitchToggled;
            settingsCard.Controls.Add(autoStartSwitch);

            EventHandler toggleSettingRow = delegate
            {
                if (!syncingAutoStart)
                {
                    SetAutoStartEnabled(!autoStartSwitch.Checked);
                }
            };
            settingsCard.Click += toggleSettingRow;
            autoStartTitle.Click += toggleSettingRow;
            autoStartSub.Click += toggleSettingRow;

            // Quick Action Row
            loginBtn = new RoundedButton();
            loginBtn.Location = new Point(pad, S(338));
            loginBtn.Size = new Size(contentW, S(38));
            loginBtn.CornerRadius = S(9);
            loginBtn.Font = new Font("Segoe UI", 9.25F, FontStyle.Regular);
            loginBtn.FillColor = Color.FromArgb(22, 30, 50);
            loginBtn.HoverColor = Color.FromArgb(32, 43, 70);
            loginBtn.PressColor = Color.FromArgb(18, 25, 42);
            loginBtn.BorderColor = borderDark;
            loginBtn.TextColor = textPrimary;
            loginBtn.Text = "Login Akun Google";
            loginBtn.Click += OnLoginClick;
            Controls.Add(loginBtn);

            // Footer
            Panel footerLine = new Panel();
            footerLine.Location = new Point(pad, S(388));
            footerLine.Size = new Size(contentW, 1);
            footerLine.BackColor = Color.FromArgb(26, 35, 56);
            Controls.Add(footerLine);

            Label footerHint = new Label();
            footerHint.Text = "Tetap aktif di latar belakang saat ditutup";
            footerHint.Font = new Font("Segoe UI", 8.25F, FontStyle.Regular);
            footerHint.ForeColor = textMuted;
            footerHint.BackColor = Color.Transparent;
            footerHint.AutoSize = false;
            footerHint.TextAlign = ContentAlignment.MiddleLeft;
            footerHint.Location = new Point(pad, S(396));
            footerHint.Size = new Size(S(296), S(28));
            Controls.Add(footerHint);

            exitBtn = new RoundedButton();
            exitBtn.Location = new Point(pad + contentW - S(86), S(396));
            exitBtn.Size = new Size(S(86), S(28));
            exitBtn.CornerRadius = S(8);
            exitBtn.Font = new Font("Segoe UI Semibold", 8.5F, FontStyle.Bold);
            exitBtn.FillColor = Color.FromArgb(34, 19, 28);
            exitBtn.HoverColor = Color.FromArgb(52, 24, 36);
            exitBtn.PressColor = Color.FromArgb(28, 15, 22);
            exitBtn.BorderColor = Color.FromArgb(92, 35, 48);
            exitBtn.TextColor = Color.FromArgb(253, 164, 175);
            exitBtn.Text = "Keluar";
            exitBtn.Click += OnExitClick;
            Controls.Add(exitBtn);
        }

        private void InitializeTray()
        {
            trayMenu = new ContextMenuStrip();
            trayMenu.Renderer = new DarkTrayMenuRenderer();
            trayMenu.Font = new Font("Segoe UI", 9.25F, FontStyle.Regular);
            trayMenu.Padding = new Padding(4, 6, 4, 6);

            trayStatusItem = new ToolStripMenuItem("Menyiapkan Antigravity...");
            trayStatusItem.Enabled = false;
            trayMenu.Items.Add(trayStatusItem);

            trayOpenItem = new ToolStripMenuItem("Buka Antigravity for Office");
            trayOpenItem.Font = new Font(trayOpenItem.Font, FontStyle.Bold);
            trayOpenItem.Click += delegate { ShowControlPanel(); };
            trayMenu.Items.Add(trayOpenItem);

            trayMenu.Items.Add(new ToolStripSeparator());

            trayToggleEngineItem = new ToolStripMenuItem("Matikan Layanan");
            trayToggleEngineItem.Click += OnToggleEngineClick;
            trayMenu.Items.Add(trayToggleEngineItem);

            trayRestartItem = new ToolStripMenuItem("Muat Ulang Layanan");
            trayRestartItem.Click += OnRestartEngineClick;
            trayMenu.Items.Add(trayRestartItem);

            trayMenu.Items.Add(new ToolStripSeparator());

            trayLoginItem = new ToolStripMenuItem("Login Akun Google");
            trayLoginItem.Click += OnLoginClick;
            trayMenu.Items.Add(trayLoginItem);

            trayAutoStartItem = new ToolStripMenuItem("Aktif otomatis saat komputer nyala");
            trayAutoStartItem.CheckOnClick = false;
            trayAutoStartItem.Click += OnTrayAutoStartClick;
            trayMenu.Items.Add(trayAutoStartItem);

            trayMenu.Items.Add(new ToolStripSeparator());

            trayExitItem = new ToolStripMenuItem("Keluar Sepenuhnya");
            trayExitItem.Click += OnExitClick;
            trayMenu.Items.Add(trayExitItem);

            notifyIcon = new NotifyIcon();
            notifyIcon.Icon = appIcon;
            notifyIcon.Text = "Antigravity for Office";
            notifyIcon.ContextMenuStrip = trayMenu;
            notifyIcon.Visible = true;
            notifyIcon.MouseClick += delegate(object sender, MouseEventArgs e)
            {
                if (e.Button == MouseButtons.Left)
                {
                    ShowControlPanel();
                }
            };
            notifyIcon.DoubleClick += delegate { ShowControlPanel(); };
        }

        private void StartShowEventListener()
        {
            Thread listener = new Thread(delegate()
            {
                while (!isExiting)
                {
                    try
                    {
                        if (showGuiEvent.WaitOne(1000))
                        {
                            if (!isExiting && !IsDisposed)
                            {
                                BeginInvoke(new MethodInvoker(ShowControlPanel));
                            }
                        }
                    }
                    catch
                    {
                        break;
                    }
                }
            });
            listener.IsBackground = true;
            listener.Start();
        }

        public void ShowControlPanel()
        {
            if (IsDisposed)
            {
                return;
            }
            if (!Visible)
            {
                Show();
            }
            if (WindowState == FormWindowState.Minimized)
            {
                WindowState = FormWindowState.Normal;
            }
            Activate();
            BringToFront();
            UpdateUiState();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!isExiting && e.CloseReason == CloseReason.UserClosing)
            {
                e.Cancel = true;
                Hide();
                if (!hasShownHideTip && notifyIcon != null)
                {
                    hasShownHideTip = true;
                    notifyIcon.ShowBalloonTip(
                        2500,
                        "Antigravity for Office",
                        "Antigravity tetap aktif di ikon pojok kanan bawah agar siap dipakai di Office.",
                        ToolTipIcon.Info);
                }
                return;
            }
            base.OnFormClosing(e);
        }

        private string ResolveNodeExecutable()
        {
            string[] candidates = new string[]
            {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "nodejs", "node.exe"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "nodejs", "node.exe")
            };
            for (int i = 0; i < candidates.Length; i++)
            {
                if (File.Exists(candidates[i]))
                {
                    return candidates[i];
                }
            }
            return "node.exe";
        }

        private string ResolveAgyExecutable()
        {
            string localAgy = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "agy",
                "bin",
                "agy.exe");
            if (File.Exists(localAgy))
            {
                return localAgy;
            }
            return "agy.exe";
        }

        private int FindRunningBridgePid()
        {
            try
            {
                string query = "SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name = 'node.exe'";
                using (ManagementObjectSearcher searcher = new ManagementObjectSearcher(query))
                using (ManagementObjectCollection results = searcher.Get())
                {
                    foreach (ManagementObject obj in results)
                    {
                        object cmdObj = obj["CommandLine"];
                        if (cmdObj == null)
                        {
                            continue;
                        }
                        string cmd = cmdObj.ToString();
                        if (cmd.IndexOf("apps\\bridge\\dist\\index.js", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            cmd.IndexOf("apps/bridge/dist/index.js", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            return Convert.ToInt32(obj["ProcessId"]);
                        }
                    }
                }
            }
            catch
            {
            }
            return 0;
        }

        private bool IsEngineProcessRunning()
        {
            if (bridgeProc != null)
            {
                try
                {
                    if (!bridgeProc.HasExited)
                    {
                        return true;
                    }
                }
                catch
                {
                }
            }

            if (externalBridgePid > 0)
            {
                try
                {
                    Process p = Process.GetProcessById(externalBridgePid);
                    if (!p.HasExited)
                    {
                        return true;
                    }
                }
                catch
                {
                    externalBridgePid = 0;
                }
            }

            int foundPid = FindRunningBridgePid();
            if (foundPid > 0)
            {
                externalBridgePid = foundPid;
                return true;
            }
            return false;
        }

        private void StartEngine()
        {
            userStopped = false;
            lastHealthError = null;
            if (!File.Exists(bridgeEntry))
            {
                lastKnownActive = false;
                lastHealthError = "Komponen layanan tidak ditemukan. Jalankan installer ulang.";
                UpdateUiState();
                return;
            }

            if (IsEngineProcessRunning())
            {
                UpdateUiState();
                return;
            }

            try
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = ResolveNodeExecutable();
                psi.Arguments = "\"" + bridgeEntry + "\"";
                psi.WorkingDirectory = rootDir;
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.WindowStyle = ProcessWindowStyle.Hidden;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;

                Process proc = new Process();
                proc.StartInfo = psi;
                proc.EnableRaisingEvents = true;
                proc.OutputDataReceived += delegate(object s, DataReceivedEventArgs e)
                {
                    if (!string.IsNullOrEmpty(e.Data))
                    {
                        AppendLogLine(stdoutLog, e.Data);
                    }
                };
                proc.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e)
                {
                    if (!string.IsNullOrEmpty(e.Data))
                    {
                        AppendLogLine(stderrLog, e.Data);
                    }
                };
                proc.Start();
                proc.BeginOutputReadLine();
                proc.BeginErrorReadLine();

                bridgeProc = proc;
                externalBridgePid = 0;
                lastKnownActive = false;
                UpdateUiState();
            }
            catch (Exception ex)
            {
                lastKnownActive = false;
                lastHealthError = "Gagal menyalakan layanan: " + ex.Message;
                UpdateUiState();
            }
        }

        private void StopEngine(bool byUser)
        {
            userStopped = byUser;
            lastHealthError = null;

            if (bridgeProc != null)
            {
                try
                {
                    if (!bridgeProc.HasExited)
                    {
                        bridgeProc.Kill();
                        bridgeProc.WaitForExit(3000);
                    }
                }
                catch
                {
                }
                try
                {
                    bridgeProc.Dispose();
                }
                catch
                {
                }
                bridgeProc = null;
            }

            for (int attempt = 0; attempt < 2; attempt++)
            {
                int orphanPid = FindRunningBridgePid();
                if (orphanPid <= 0)
                {
                    break;
                }
                try
                {
                    Process p = Process.GetProcessById(orphanPid);
                    if (!p.HasExited)
                    {
                        p.Kill();
                        p.WaitForExit(2000);
                    }
                }
                catch
                {
                    break;
                }
            }

            externalBridgePid = 0;
            lastKnownActive = false;
            UpdateUiState();
        }

        private void AppendLogLine(string path, string line)
        {
            try
            {
                lock (logLock)
                {
                    File.AppendAllText(path, line + Environment.NewLine, Encoding.UTF8);
                }
            }
            catch
            {
            }
        }

        private void OnPollTimerTick(object sender, EventArgs e)
        {
            if (isExiting)
            {
                return;
            }

            if (!userStopped && !IsEngineProcessRunning())
            {
                DateTime now = DateTime.UtcNow;
                if ((now - crashWindowStart).TotalSeconds > 60)
                {
                    crashWindowStart = now;
                    crashCount = 0;
                }
                if (crashCount < 3)
                {
                    crashCount++;
                    StartEngine();
                }
                else
                {
                    lastKnownActive = false;
                    lastHealthError = "Layanan terhenti berulang kali. Coba klik Muat Ulang.";
                    UpdateUiState();
                    return;
                }
            }

            TriggerHealthCheck();
        }

        private void TriggerHealthCheck()
        {
            if (healthCheckInFlight || isExiting)
            {
                return;
            }
            healthCheckInFlight = true;

            ThreadPool.QueueUserWorkItem(delegate
            {
                bool active = false;
                bool agyReady = lastAgyReady;
                string errMsg = null;

                if (!userStopped || IsEngineProcessRunning())
                {
                    try
                    {
                        string url = "https://localhost:" + port + "/health";
                        HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                        req.Method = "GET";
                        req.Timeout = 2000;
                        req.ReadWriteTimeout = 2000;
                        using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                        using (Stream stream = resp.GetResponseStream())
                        using (StreamReader reader = new StreamReader(stream))
                        {
                            string body = reader.ReadToEnd();
                            bool ok = resp.StatusCode == HttpStatusCode.OK &&
                                      body.IndexOf("\"ok\":true", StringComparison.OrdinalIgnoreCase) >= 0;
                            if (ok)
                            {
                                active = true;
                                agyReady = body.IndexOf("\"agyFound\":true", StringComparison.OrdinalIgnoreCase) >= 0;
                            }
                            else
                            {
                                errMsg = "Layanan belum merespons dengan normal.";
                            }
                        }
                    }
                    catch
                    {
                        if (!userStopped && !IsEngineProcessRunning())
                        {
                            errMsg = "Layanan sedang tidak berjalan.";
                        }
                    }
                }

                if (!isExiting && !IsDisposed)
                {
                    try
                    {
                        BeginInvoke(new MethodInvoker(delegate
                        {
                            healthCheckInFlight = false;
                            lastKnownActive = active;
                            lastAgyReady = agyReady;
                            lastHealthError = errMsg;
                            UpdateUiState();
                        }));
                    }
                    catch
                    {
                        healthCheckInFlight = false;
                    }
                }
                else
                {
                    healthCheckInFlight = false;
                }
            });
        }

        private void UpdateUiState()
        {
            if (IsDisposed)
            {
                return;
            }

            bool procAlive = IsEngineProcessRunning();
            bool starting = !userStopped && !lastKnownActive && procAlive && string.IsNullOrEmpty(lastHealthError);

            if (userStopped && !procAlive)
            {
                statusHeadlineLabel.Text = "Layanan sedang dimatikan";
                statusDescLabel.Text = "Aktifkan kembali untuk memakai asisten AI di Office";
                statusPill.SetAppearance(
                    "Nonaktif",
                    Color.FromArgb(30, 38, 56),
                    Color.FromArgb(56, 70, 102),
                    Color.FromArgb(148, 163, 184),
                    Color.FromArgb(203, 213, 225));
                googleStatusRow.SetStatus(
                    "Asisten AI Office dalam keadaan jeda",
                    Color.FromArgb(100, 116, 139),
                    Color.FromArgb(148, 163, 184));

                toggleServiceBtn.Text = "Aktifkan Layanan";
                toggleServiceBtn.UseGradient = true;

                trayToggleEngineItem.Text = "Aktifkan Layanan";
                trayStatusItem.Text = "○ Layanan Nonaktif";
                notifyIcon.Text = "Antigravity for Office — Nonaktif";
            }
            else if (lastKnownActive)
            {
                statusHeadlineLabel.Text = "Siap digunakan di Office";
                statusDescLabel.Text = "Buka Word, Excel, atau PowerPoint lalu klik Antigravity";
                statusPill.SetAppearance(
                    "Aktif",
                    Color.FromArgb(16, 46, 36),
                    Color.FromArgb(30, 96, 72),
                    Color.FromArgb(34, 197, 94),
                    Color.FromArgb(134, 239, 172));
                bool googleOk = lastAgyReady && googleSignedIn;
                string googleMsg;
                if (googleOk)
                {
                    googleMsg = !string.IsNullOrEmpty(googleAccountEmail)
                        ? ("Terhubung: " + googleAccountEmail)
                        : "Akun Google siap digunakan";
                }
                else
                {
                    googleMsg = "Belum login akun Google";
                }
                googleStatusRow.SetStatus(
                    googleMsg,
                    googleOk ? Color.FromArgb(34, 197, 94) : Color.FromArgb(245, 158, 11),
                    Color.FromArgb(148, 163, 184));
                loginBtn.Text = googleOk ? "Kelola Akun Google" : "Login Akun Google";
                trayLoginItem.Text = googleOk ? "Kelola Akun Google" : "Login Akun Google";

                toggleServiceBtn.Text = "Matikan Layanan";
                toggleServiceBtn.UseGradient = false;
                toggleServiceBtn.FillColor = Color.FromArgb(56, 23, 34);
                toggleServiceBtn.HoverColor = Color.FromArgb(74, 29, 44);
                toggleServiceBtn.PressColor = Color.FromArgb(44, 18, 27);
                toggleServiceBtn.BorderColor = Color.FromArgb(127, 39, 56);
                toggleServiceBtn.TextColor = Color.FromArgb(253, 164, 175);

                trayToggleEngineItem.Text = "Matikan Layanan";
                trayStatusItem.Text = "● Aktif — Siap di Office";
                notifyIcon.Text = "Antigravity for Office — Siap digunakan";
            }
            else if (starting)
            {
                statusHeadlineLabel.Text = "Sedang menyalakan layanan...";
                statusDescLabel.Text = "Mohon tunggu sebentar...";
                statusPill.SetAppearance(
                    "Menyiapkan",
                    Color.FromArgb(46, 36, 18),
                    Color.FromArgb(107, 79, 32),
                    Color.FromArgb(245, 158, 11),
                    Color.FromArgb(253, 230, 138));
                googleStatusRow.SetStatus(
                    "Memeriksa koneksi ke aplikasi Office...",
                    Color.FromArgb(245, 158, 11),
                    Color.FromArgb(148, 163, 184));

                toggleServiceBtn.Text = "Matikan Layanan";
                toggleServiceBtn.UseGradient = false;
                toggleServiceBtn.FillColor = Color.FromArgb(56, 23, 34);
                toggleServiceBtn.HoverColor = Color.FromArgb(74, 29, 44);
                toggleServiceBtn.PressColor = Color.FromArgb(44, 18, 27);
                toggleServiceBtn.BorderColor = Color.FromArgb(127, 39, 56);
                toggleServiceBtn.TextColor = Color.FromArgb(253, 164, 175);

                trayToggleEngineItem.Text = "Matikan Layanan";
                trayStatusItem.Text = "◌ Sedang Menyalakan...";
                notifyIcon.Text = "Antigravity for Office — Menyiapkan...";
            }
            else
            {
                statusHeadlineLabel.Text = "Layanan belum aktif";
                statusDescLabel.Text = !string.IsNullOrEmpty(lastHealthError)
                    ? lastHealthError
                    : "Klik Aktifkan Layanan untuk mulai menggunakan di Office";
                statusPill.SetAppearance(
                    "Nonaktif",
                    Color.FromArgb(48, 24, 30),
                    Color.FromArgb(115, 42, 56),
                    Color.FromArgb(239, 68, 68),
                    Color.FromArgb(252, 165, 165));
                googleStatusRow.SetStatus(
                    "Layanan berhenti",
                    Color.FromArgb(239, 68, 68),
                    Color.FromArgb(148, 163, 184));

                toggleServiceBtn.Text = "Aktifkan Layanan";
                toggleServiceBtn.UseGradient = true;

                trayToggleEngineItem.Text = "Aktifkan Layanan";
                trayStatusItem.Text = "○ Layanan Belum Aktif";
                notifyIcon.Text = "Antigravity for Office — Nonaktif";
            }
        }

        private bool IsAutoStartEnabled()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(RunRegPath, false))
                {
                    if (key == null)
                    {
                        return false;
                    }
                    object val = key.GetValue(RunRegName);
                    return val != null && !string.IsNullOrEmpty(val.ToString());
                }
            }
            catch
            {
                return false;
            }
        }

        private void SetAutoStartEnabled(bool enable)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(RunRegPath))
                {
                    if (key == null)
                    {
                        return;
                    }
                    if (enable)
                    {
                        string cmd = "\"" + Application.ExecutablePath + "\" --root \"" + rootDir + "\" --port " + port + " --minimized";
                        key.SetValue(RunRegName, cmd, RegistryValueKind.String);
                    }
                    else
                    {
                        key.DeleteValue(RunRegName, false);
                    }
                    key.DeleteValue("AntigravityOfficeTray", false);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Gagal mengubah pengaturan nyala otomatis: " + ex.Message,
                    "Antigravity for Office",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
            SyncAutoStartControls();
        }

        private void SyncAutoStartControls()
        {
            syncingAutoStart = true;
            try
            {
                bool enabled = IsAutoStartEnabled();
                autoStartSwitch.Checked = enabled;
                trayAutoStartItem.Checked = enabled;
            }
            finally
            {
                syncingAutoStart = false;
            }
        }

        private void OnToggleEngineClick(object sender, EventArgs e)
        {
            if (!userStopped && (lastKnownActive || IsEngineProcessRunning()))
            {
                StopEngine(true);
            }
            else
            {
                crashCount = 0;
                StartEngine();
                TriggerHealthCheck();
            }
        }

        private void OnRestartEngineClick(object sender, EventArgs e)
        {
            crashCount = 0;
            StopEngine(false);
            StartEngine();
            TriggerHealthCheck();
            if (notifyIcon != null && !Visible)
            {
                notifyIcon.ShowBalloonTip(
                    2000,
                    "Antigravity for Office",
                    "Layanan Antigravity sedang dimuat ulang.",
                    ToolTipIcon.Info);
            }
        }

        private void OnAutoStartSwitchToggled(object sender, EventArgs e)
        {
            if (syncingAutoStart)
            {
                return;
            }
            SetAutoStartEnabled(autoStartSwitch.Checked);
        }

        private void OnTrayAutoStartClick(object sender, EventArgs e)
        {
            SetAutoStartEnabled(!trayAutoStartItem.Checked);
        }

        public static string QueryGoogleEmailSync(string agyExe)
        {
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = agyExe;
                psi.Arguments = "login --status";
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.WindowStyle = ProcessWindowStyle.Hidden;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                using (Process p = Process.Start(psi))
                {
                    if (p == null)
                    {
                        return null;
                    }
                    string output = p.StandardOutput.ReadToEnd();
                    if (!p.WaitForExit(5000) || p.ExitCode != 0)
                    {
                        return null;
                    }
                    string[] tokens = output.Split(new char[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                    for (int i = 0; i < tokens.Length; i++)
                    {
                        if (tokens[i].IndexOf('@') > 0)
                        {
                            return tokens[i].TrimEnd('.', ',', ';');
                        }
                    }
                    return "";
                }
            }
            catch
            {
                return null;
            }
        }

        private void RefreshGoogleAccountStatusAsync()
        {
            ThreadPool.QueueUserWorkItem(delegate
            {
                string email = QueryGoogleEmailSync(ResolveAgyExecutable());
                bool signedInNow = email != null;
                if (!isExiting && !IsDisposed && IsHandleCreated)
                {
                    try
                    {
                        BeginInvoke(new MethodInvoker(delegate
                        {
                            googleSignedIn = signedInNow;
                            googleAccountEmail = !string.IsNullOrEmpty(email) ? email : null;
                            UpdateUiState();
                        }));
                    }
                    catch
                    {
                    }
                }
            });
        }

        private void OnLoginClick(object sender, EventArgs e)
        {
            ShowControlPanel();
            string agyExe = ResolveAgyExecutable();
            using (GoogleAccountDialog dlg = new GoogleAccountDialog(
                agyExe,
                port,
                appIcon,
                dpiScale,
                googleSignedIn,
                googleAccountEmail,
                RefreshGoogleAccountStatusAsync))
            {
                dlg.ShowDialog(this);
            }
            RefreshGoogleAccountStatusAsync();
        }

        private void OnExitClick(object sender, EventArgs e)
        {
            isExiting = true;
            if (pollTimer != null)
            {
                pollTimer.Stop();
            }
            StopEngine(true);
            if (notifyIcon != null)
            {
                notifyIcon.Visible = false;
                notifyIcon.Dispose();
            }
            try
            {
                showGuiEvent.Set();
            }
            catch
            {
            }
            Application.Exit();
        }
    }
}
