using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.IO.Compression;
using System.Management;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("AntigravityOfficeSetup")]
[assembly: AssemblyProduct("Antigravity for Office")]
[assembly: AssemblyCompany("Antigravity Office")]
[assembly: AssemblyVersion("1.1.0.0")]
[assembly: AssemblyFileVersion("1.1.0.0")]

namespace AntigravityOfficeInstallerApp
{
    internal static class UserPreferences
    {
        public static string GetSettingsPath()
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "AntigravityOffice");
            return Path.Combine(dir, "settings.json");
        }

        public static string LoadLanguage()
        {
            try
            {
                string path = GetSettingsPath();
                if (!File.Exists(path))
                {
                    return "en";
                }
                string raw = File.ReadAllText(path, Encoding.UTF8);
                Match m = Regex.Match(raw, "\"language\"\\s*:\\s*\"([^\"]+)\"", RegexOptions.IgnoreCase);
                if (m.Success && string.Equals(m.Groups[1].Value.Trim(), "id", StringComparison.OrdinalIgnoreCase))
                {
                    return "id";
                }
            }
            catch
            {
            }
            return "en";
        }

        public static bool LoadAutoUpdate()
        {
            try
            {
                string path = GetSettingsPath();
                if (!File.Exists(path))
                {
                    return false;
                }
                string raw = File.ReadAllText(path, Encoding.UTF8);
                Match m = Regex.Match(raw, "\"autoUpdate\"\\s*:\\s*(true|false)", RegexOptions.IgnoreCase);
                if (m.Success)
                {
                    return string.Equals(m.Groups[1].Value.Trim(), "true", StringComparison.OrdinalIgnoreCase);
                }
            }
            catch
            {
            }
            return false;
        }

        public static void SaveLanguage(string lang)
        {
            string normalized = string.Equals(lang, "id", StringComparison.OrdinalIgnoreCase) ? "id" : "en";
            bool autoUpdate = LoadAutoUpdate();
            try
            {
                string path = GetSettingsPath();
                string dir = Path.GetDirectoryName(path);
                if (!string.IsNullOrEmpty(dir))
                {
                    Directory.CreateDirectory(dir);
                }
                string content =
                    "{\r\n" +
                    "  \"language\": \"" + normalized + "\",\r\n" +
                    "  \"autoUpdate\": " + (autoUpdate ? "true" : "false") + "\r\n" +
                    "}\r\n";
                File.WriteAllText(path, content, new UTF8Encoding(false));
            }
            catch
            {
            }
        }
    }

    internal sealed class LanguageToggle : Control
    {
        private string currentLanguage = "en";
        private int hoverIndex = -1;

        public event EventHandler LanguageChanged;

        public LanguageToggle()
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

        public string CurrentLanguage
        {
            get { return currentLanguage; }
            set
            {
                string next = string.Equals(value, "id", StringComparison.OrdinalIgnoreCase) ? "id" : "en";
                if (currentLanguage != next)
                {
                    currentLanguage = next;
                    Invalidate();
                }
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            int nextHover = Enabled ? (e.X < (Width / 2) ? 0 : 1) : -1;
            if (nextHover != hoverIndex)
            {
                hoverIndex = nextHover;
                Invalidate();
            }
            base.OnMouseMove(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            hoverIndex = -1;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            if (Enabled && e.Button == MouseButtons.Left)
            {
                string target = e.X < (Width / 2) ? "en" : "id";
                if (currentLanguage != target)
                {
                    currentLanguage = target;
                    Invalidate();
                    if (LanguageChanged != null)
                    {
                        LanguageChanged(this, EventArgs.Empty);
                    }
                }
            }
            base.OnMouseClick(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            RectangleF outer = new RectangleF(0.5F, 0.5F, Width - 1.5F, Height - 1.5F);
            using (GraphicsPath outerPath = GdiHelpers.CreateRoundedRectPath(outer, outer.Height / 2.0F))
            using (SolidBrush bg = new SolidBrush(Color.FromArgb(19, 26, 44)))
            using (Pen border = new Pen(Color.FromArgb(35, 47, 77), 1F))
            {
                e.Graphics.FillPath(bg, outerPath);
                e.Graphics.DrawPath(border, outerPath);
            }

            float halfW = (Width - 6F) / 2.0F;
            string[] labels = new string[] { "EN", "ID" };
            for (int i = 0; i < 2; i++)
            {
                bool active = (i == 0 && currentLanguage == "en") || (i == 1 && currentLanguage == "id");
                RectangleF pill = new RectangleF(3F + (i * halfW), 3F, halfW, Height - 6F);
                if (active)
                {
                    using (GraphicsPath pillPath = GdiHelpers.CreateRoundedRectPath(pill, pill.Height / 2.0F))
                    using (SolidBrush pillBrush = new SolidBrush(Color.FromArgb(76, 91, 230)))
                    {
                        e.Graphics.FillPath(pillBrush, pillPath);
                    }
                }
                else if (hoverIndex == i)
                {
                    using (GraphicsPath pillPath = GdiHelpers.CreateRoundedRectPath(pill, pill.Height / 2.0F))
                    using (SolidBrush hoverBrush = new SolidBrush(Color.FromArgb(32, 43, 70)))
                    {
                        e.Graphics.FillPath(hoverBrush, pillPath);
                    }
                }

                Rectangle textRect = new Rectangle((int)Math.Round(pill.X), 0, (int)Math.Round(pill.Width), Height);
                Color fg = active ? Color.White : Color.FromArgb(148, 163, 184);
                using (Font f = new Font("Segoe UI Semibold", 8F, active ? FontStyle.Bold : FontStyle.Regular))
                {
                    TextRenderer.DrawText(
                        e.Graphics,
                        labels[i],
                        f,
                        textRect,
                        fg,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                }
            }
        }
    }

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

                int rounded = 2;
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
                if (useGradient && Enabled)
                {
                    Color c1 = Color.FromArgb(59, 82, 217);
                    Color c2 = Color.FromArgb(76, 91, 230);
                    Color c3 = Color.FromArgb(109, 69, 217);
                    if (pressed)
                    {
                        c1 = Color.FromArgb(47, 66, 184);
                        c2 = Color.FromArgb(59, 72, 194);
                        c3 = Color.FromArgb(90, 54, 179);
                    }
                    else if (hovered)
                    {
                        c1 = Color.FromArgb(53, 70, 199);
                        c2 = Color.FromArgb(67, 85, 224);
                        c3 = Color.FromArgb(99, 66, 199);
                    }
                    using (LinearGradientBrush grad = new LinearGradientBrush(bounds, c1, c3, LinearGradientMode.Horizontal))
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
                    Color currentFill = !Enabled
                        ? Color.FromArgb(24, 31, 49)
                        : (pressed ? pressColor : (hovered ? hoverColor : fillColor));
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

    internal sealed class DarkProgressBar : Control
    {
        private int progressValue;

        public DarkProgressBar()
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

        public int Value
        {
            get { return progressValue; }
            set
            {
                int clamped = Math.Max(0, Math.Min(100, value));
                if (progressValue != clamped)
                {
                    progressValue = clamped;
                    Invalidate();
                }
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            RectangleF track = new RectangleF(0.5F, 0.5F, Width - 1.5F, Height - 1.5F);
            float r = track.Height / 2.0F;

            using (GraphicsPath trackPath = GdiHelpers.CreateRoundedRectPath(track, r))
            using (SolidBrush trackBrush = new SolidBrush(Color.FromArgb(20, 28, 48)))
            using (Pen borderPen = new Pen(Color.FromArgb(35, 47, 77), 1F))
            {
                e.Graphics.FillPath(trackBrush, trackPath);
                e.Graphics.DrawPath(borderPen, trackPath);
            }

            if (progressValue > 0)
            {
                float fillW = Math.Max(track.Height, (track.Width * progressValue) / 100.0F);
                RectangleF fillRect = new RectangleF(track.X, track.Y, Math.Min(track.Width, fillW), track.Height);
                using (GraphicsPath fillPath = GdiHelpers.CreateRoundedRectPath(fillRect, r))
                using (LinearGradientBrush grad = new LinearGradientBrush(
                    track,
                    Color.FromArgb(56, 189, 248),
                    Color.FromArgb(139, 92, 246),
                    LinearGradientMode.Horizontal))
                {
                    e.Graphics.FillPath(grad, fillPath);
                }
            }
        }
    }

    internal sealed class InstallerForm : Form
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        private const string PayloadResourceName = "AntigravityPayload.zip";
        private const string AppDisplayName = "Antigravity for Microsoft Office";
        private const string AppVersion = "1.1.0";
        private const string RunRegPath = "Software\\Microsoft\\Windows\\CurrentVersion\\Run";
        private const string UninstallRegPath = "Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\AntigravityOffice";
        private const string WefDevRegPath = "Software\\Microsoft\\Office\\16.0\\WEF\\Developer";
        private const string ManifestAddinId = "e6a3c742-9c8b-4a3e-942c-6f357e1b1001";
        private const string ConnectProgId = "AntigravityOffice.Connect";
        private const string TaskPaneHostProgId = "AntigravityOffice.TaskPaneHost";
        private const string ConnectClsid = "{A7B4E2D1-8F3C-4C9A-9D5E-1F2A3B4C5D01}";
        private const string TaskPaneHostClsid = "{A7B4E2D1-8F3C-4C9A-9D5E-1F2A3B4C5D02}";

        private readonly bool uninstallMode;
        private readonly bool autoUpdateMode;
        private string installDir;
        private readonly float dpiScale = 1.0F;
        private string currentLang = "en";
        private bool hasAgyCached;
        private Icon appIcon;
        private Image logoImage;

        private LanguageToggle langToggle;
        private Label headerSubLabel;
        private InlineStatusRow agyRow;
        private Label locLabel;
        private TextBox installDirBox;
        private RoundedButton browseBtn;
        private CheckBox autoStartCheck;
        private CheckBox shortcutCheck;
        private CheckBox launchCheck;
        private Label uninstallQuestionLabel;
        private Label uninstallDetailLabel;
        private Label statusLabel;
        private DarkProgressBar progressBar;
        private RoundedButton primaryBtn;
        private RoundedButton cancelBtn;

        private bool busy;
        private bool completed;
        private bool scheduleInstallDirCleanup;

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

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            bool isUninstall = false;
            bool isAutoUpdate = false;
            for (int i = 0; i < args.Length; i++)
            {
                if (string.Equals(args[i], "--uninstall", StringComparison.OrdinalIgnoreCase))
                {
                    isUninstall = true;
                }
                else if (string.Equals(args[i], "--auto-update", StringComparison.OrdinalIgnoreCase))
                {
                    isAutoUpdate = true;
                }
            }

            Application.Run(new InstallerForm(isUninstall, isAutoUpdate));
        }

        public InstallerForm(bool uninstallMode, bool autoUpdateMode)
        {
            this.uninstallMode = uninstallMode;
            this.autoUpdateMode = autoUpdateMode;
            this.installDir = ResolveInitialInstallDir(uninstallMode);

            using (Graphics g = Graphics.FromHwnd(IntPtr.Zero))
            {
                dpiScale = Math.Max(1.0F, g.DpiX / 96.0F);
            }

            currentLang = UserPreferences.LoadLanguage();
            DoubleBuffered = true;
            AutoScaleMode = AutoScaleMode.None;
            LoadAppIcons();

            if (uninstallMode)
            {
                BuildUninstallUi();
            }
            else
            {
                BuildInstallUi();
                if (autoUpdateMode)
                {
                    Shown += delegate { OnInstallPrimaryClick(null, EventArgs.Empty); };
                }
            }
            ApplyLanguage();
        }

        private int S(int px)
        {
            return (int)Math.Round(px * dpiScale);
        }

        private string T(string en, string id)
        {
            return currentLang == "id" ? id : en;
        }

        private void SetLanguage(string nextLang)
        {
            if (busy)
            {
                return;
            }
            string normalized = string.Equals(nextLang, "id", StringComparison.OrdinalIgnoreCase) ? "id" : "en";
            if (currentLang != normalized)
            {
                currentLang = normalized;
                ApplyLanguage();
            }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            DwmChrome.ApplyDarkWindow(Handle);
        }

        private void LoadAppIcons()
        {
            try
            {
                appIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch
            {
                appIcon = SystemIcons.Application;
            }
            if (appIcon != null)
            {
                try
                {
                    int target = S(44);
                    using (Bitmap raw = appIcon.ToBitmap())
                    {
                        Bitmap scaled = new Bitmap(target, target);
                        using (Graphics g = Graphics.FromImage(scaled))
                        {
                            g.SmoothingMode = SmoothingMode.AntiAlias;
                            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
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
        }

        private void BuildHeader(int pad, int contentW, string subtitleText)
        {
            Color textPrimary = Color.FromArgb(241, 245, 249);
            Color textSecondary = Color.FromArgb(148, 163, 184);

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

            Label title = new Label();
            title.UseMnemonic = false;
            title.Text = "Antigravity for Office";
            title.Font = new Font("Segoe UI Semibold", 13.5F, FontStyle.Bold);
            title.ForeColor = textPrimary;
            title.BackColor = Color.Transparent;
            title.AutoSize = true;
            title.Location = new Point(pad + S(56), S(16));
            Controls.Add(title);

            headerSubLabel = new Label();
            headerSubLabel.UseMnemonic = false;
            headerSubLabel.Text = subtitleText;
            headerSubLabel.Font = new Font("Segoe UI", 9F, FontStyle.Regular);
            headerSubLabel.ForeColor = textSecondary;
            headerSubLabel.BackColor = Color.Transparent;
            headerSubLabel.AutoSize = false;
            headerSubLabel.Location = new Point(pad + S(57), S(41));
            headerSubLabel.Size = new Size(contentW - S(130), S(18));
            Controls.Add(headerSubLabel);

            langToggle = new LanguageToggle();
            langToggle.Location = new Point(pad + contentW - S(66), S(19));
            langToggle.Size = new Size(S(66), S(26));
            langToggle.CurrentLanguage = currentLang;
            langToggle.LanguageChanged += delegate
            {
                SetLanguage(langToggle.CurrentLanguage);
            };
            Controls.Add(langToggle);
        }

        private void BuildInstallUi()
        {
            Color bgDark = Color.FromArgb(11, 16, 26);
            Color cardDark = Color.FromArgb(19, 26, 44);
            Color borderDark = Color.FromArgb(35, 47, 77);
            Color textPrimary = Color.FromArgb(241, 245, 249);
            Color textSecondary = Color.FromArgb(148, 163, 184);

            Text = "Setup: Antigravity for Office";
            Icon = appIcon;
            BackColor = bgDark;
            ForeColor = textPrimary;
            Font = new Font("Segoe UI", 9.5F, FontStyle.Regular);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            MinimizeBox = true;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(S(460), S(464));

            int pad = S(22);
            int contentW = S(416);

            BuildHeader(pad, contentW, "Setup v" + AppVersion + " for Word, Excel, and PowerPoint");

            RoundedCard checkCard = new RoundedCard();
            checkCard.Location = new Point(pad, S(76));
            checkCard.Size = new Size(contentW, S(116));
            checkCard.FillColor = cardDark;
            checkCard.BorderColor = borderDark;
            checkCard.CornerRadius = S(14);
            Controls.Add(checkCard);

            hasAgyCached = ResolveAgyExecutable() != null;

            agyRow = new InlineStatusRow();
            agyRow.Location = new Point(S(16), S(14));
            agyRow.Size = new Size(contentW - S(32), S(22));
            agyRow.DotSize = S(8);
            agyRow.DotGap = S(8);
            agyRow.Font = new Font("Segoe UI", 9F, FontStyle.Regular);
            checkCard.Controls.Add(agyRow);

            Panel divider = new Panel();
            divider.Location = new Point(S(16), S(44));
            divider.Size = new Size(contentW - S(32), 1);
            divider.BackColor = Color.FromArgb(30, 41, 66);
            checkCard.Controls.Add(divider);

            locLabel = new Label();
            locLabel.UseMnemonic = false;
            locLabel.Font = new Font("Segoe UI", 8.5F, FontStyle.Regular);
            locLabel.ForeColor = textSecondary;
            locLabel.BackColor = Color.Transparent;
            locLabel.TextAlign = ContentAlignment.MiddleLeft;
            locLabel.Location = new Point(S(16), S(52));
            locLabel.Size = new Size(contentW - S(32), S(18));
            checkCard.Controls.Add(locLabel);

            RoundedCard pathBoxCard = new RoundedCard();
            pathBoxCard.Location = new Point(S(16), S(74));
            pathBoxCard.Size = new Size(contentW - S(116), S(30));
            pathBoxCard.FillColor = bgDark;
            pathBoxCard.BorderColor = borderDark;
            pathBoxCard.CornerRadius = S(8);
            checkCard.Controls.Add(pathBoxCard);

            installDirBox = new TextBox();
            installDirBox.BorderStyle = BorderStyle.None;
            installDirBox.BackColor = bgDark;
            installDirBox.ForeColor = textPrimary;
            installDirBox.Font = new Font("Segoe UI", 8.75F, FontStyle.Regular);
            installDirBox.Location = new Point(S(10), S(6));
            installDirBox.Size = new Size(contentW - S(136), S(18));
            installDirBox.Text = installDir;
            pathBoxCard.Controls.Add(installDirBox);

            browseBtn = new RoundedButton();
            browseBtn.Location = new Point(contentW - S(92), S(74));
            browseBtn.Size = new Size(S(76), S(30));
            browseBtn.CornerRadius = S(8);
            browseBtn.Font = new Font("Segoe UI", 8.75F, FontStyle.Regular);
            browseBtn.FillColor = Color.FromArgb(26, 35, 56);
            browseBtn.HoverColor = Color.FromArgb(36, 48, 76);
            browseBtn.PressColor = Color.FromArgb(20, 27, 44);
            browseBtn.BorderColor = borderDark;
            browseBtn.TextColor = textPrimary;
            browseBtn.Click += OnBrowseFolderClick;
            checkCard.Controls.Add(browseBtn);

            RoundedCard optCard = new RoundedCard();
            optCard.Location = new Point(pad, S(204));
            optCard.Size = new Size(contentW, S(114));
            optCard.FillColor = cardDark;
            optCard.BorderColor = borderDark;
            optCard.CornerRadius = S(14);
            Controls.Add(optCard);

            autoStartCheck = CreateOptionCheck("", S(16), S(14), contentW - S(32), true);
            optCard.Controls.Add(autoStartCheck);

            shortcutCheck = CreateOptionCheck("", S(16), S(46), contentW - S(32), true);
            optCard.Controls.Add(shortcutCheck);

            launchCheck = CreateOptionCheck("", S(16), S(78), contentW - S(32), true);
            optCard.Controls.Add(launchCheck);

            statusLabel = new Label();
            statusLabel.UseMnemonic = false;
            statusLabel.Font = new Font("Segoe UI", 8.75F, FontStyle.Regular);
            statusLabel.ForeColor = hasAgyCached ? textSecondary : Color.FromArgb(253, 230, 138);
            statusLabel.BackColor = Color.Transparent;
            statusLabel.TextAlign = ContentAlignment.MiddleLeft;
            statusLabel.Location = new Point(pad, S(330));
            statusLabel.Size = new Size(contentW, S(22));
            Controls.Add(statusLabel);

            progressBar = new DarkProgressBar();
            progressBar.Location = new Point(pad, S(358));
            progressBar.Size = new Size(contentW, S(12));
            Controls.Add(progressBar);

            primaryBtn = new RoundedButton();
            primaryBtn.Location = new Point(pad, S(390));
            primaryBtn.Size = new Size(S(292), S(42));
            primaryBtn.CornerRadius = S(10);
            primaryBtn.Font = new Font("Segoe UI Semibold", 9.75F, FontStyle.Bold);
            primaryBtn.UseGradient = true;
            primaryBtn.Click += OnInstallPrimaryClick;
            Controls.Add(primaryBtn);

            cancelBtn = new RoundedButton();
            cancelBtn.Location = new Point(pad + S(304), S(390));
            cancelBtn.Size = new Size(S(112), S(42));
            cancelBtn.CornerRadius = S(10);
            cancelBtn.Font = new Font("Segoe UI", 9.25F, FontStyle.Regular);
            cancelBtn.FillColor = Color.FromArgb(26, 35, 56);
            cancelBtn.HoverColor = Color.FromArgb(36, 48, 76);
            cancelBtn.PressColor = Color.FromArgb(20, 27, 44);
            cancelBtn.BorderColor = borderDark;
            cancelBtn.TextColor = textPrimary;
            cancelBtn.Click += OnCancelClick;
            Controls.Add(cancelBtn);
        }

        private CheckBox CreateOptionCheck(string text, int x, int y, int width, bool checkedDefault)
        {
            CheckBox cb = new CheckBox();
            cb.UseMnemonic = false;
            cb.Text = text;
            cb.Checked = checkedDefault;
            cb.Location = new Point(x, y);
            cb.Size = new Size(width, S(24));
            cb.ForeColor = Color.FromArgb(226, 232, 240);
            cb.BackColor = Color.Transparent;
            cb.Font = new Font("Segoe UI", 9F, FontStyle.Regular);
            cb.Cursor = Cursors.Hand;
            return cb;
        }

        private void BuildUninstallUi()
        {
            Color bgDark = Color.FromArgb(11, 16, 26);
            Color cardDark = Color.FromArgb(19, 26, 44);
            Color borderDark = Color.FromArgb(35, 47, 77);
            Color textPrimary = Color.FromArgb(241, 245, 249);
            Color textSecondary = Color.FromArgb(148, 163, 184);

            Text = "Uninstall: Antigravity for Office";
            Icon = appIcon;
            BackColor = bgDark;
            ForeColor = textPrimary;
            Font = new Font("Segoe UI", 9.5F, FontStyle.Regular);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(S(440), S(278));

            int pad = S(22);
            int contentW = S(396);

            BuildHeader(pad, contentW, "Uninstall Application");

            RoundedCard infoCard = new RoundedCard();
            infoCard.Location = new Point(pad, S(78));
            infoCard.Size = new Size(contentW, S(96));
            infoCard.FillColor = cardDark;
            infoCard.BorderColor = borderDark;
            infoCard.CornerRadius = S(14);
            Controls.Add(infoCard);

            uninstallQuestionLabel = new Label();
            uninstallQuestionLabel.UseMnemonic = false;
            uninstallQuestionLabel.Font = new Font("Segoe UI Semibold", 10.5F, FontStyle.Bold);
            uninstallQuestionLabel.ForeColor = textPrimary;
            uninstallQuestionLabel.BackColor = Color.Transparent;
            uninstallQuestionLabel.Location = new Point(S(16), S(14));
            uninstallQuestionLabel.Size = new Size(contentW - S(32), S(24));
            infoCard.Controls.Add(uninstallQuestionLabel);

            uninstallDetailLabel = new Label();
            uninstallDetailLabel.UseMnemonic = false;
            uninstallDetailLabel.Font = new Font("Segoe UI", 8.75F, FontStyle.Regular);
            uninstallDetailLabel.ForeColor = textSecondary;
            uninstallDetailLabel.BackColor = Color.Transparent;
            uninstallDetailLabel.Location = new Point(S(16), S(42));
            uninstallDetailLabel.Size = new Size(contentW - S(32), S(40));
            infoCard.Controls.Add(uninstallDetailLabel);

            statusLabel = new Label();
            statusLabel.UseMnemonic = false;
            statusLabel.Font = new Font("Segoe UI", 8.5F, FontStyle.Regular);
            statusLabel.ForeColor = textSecondary;
            statusLabel.BackColor = Color.Transparent;
            statusLabel.Location = new Point(pad, S(184));
            statusLabel.Size = new Size(contentW, S(20));
            Controls.Add(statusLabel);

            progressBar = new DarkProgressBar();
            progressBar.Location = new Point(pad, S(206));
            progressBar.Size = new Size(contentW, S(8));
            Controls.Add(progressBar);

            primaryBtn = new RoundedButton();
            primaryBtn.Location = new Point(pad, S(224));
            primaryBtn.Size = new Size(S(268), S(38));
            primaryBtn.CornerRadius = S(9);
            primaryBtn.Font = new Font("Segoe UI Semibold", 9.5F, FontStyle.Bold);
            primaryBtn.FillColor = Color.FromArgb(153, 27, 27);
            primaryBtn.HoverColor = Color.FromArgb(185, 28, 28);
            primaryBtn.PressColor = Color.FromArgb(127, 29, 29);
            primaryBtn.BorderColor = Color.FromArgb(220, 38, 38);
            primaryBtn.TextColor = Color.White;
            primaryBtn.Click += OnUninstallPrimaryClick;
            Controls.Add(primaryBtn);

            cancelBtn = new RoundedButton();
            cancelBtn.Location = new Point(pad + S(280), S(224));
            cancelBtn.Size = new Size(S(116), S(38));
            cancelBtn.CornerRadius = S(9);
            cancelBtn.Font = new Font("Segoe UI", 9F, FontStyle.Regular);
            cancelBtn.FillColor = Color.FromArgb(26, 35, 56);
            cancelBtn.HoverColor = Color.FromArgb(36, 48, 76);
            cancelBtn.PressColor = Color.FromArgb(20, 27, 44);
            cancelBtn.BorderColor = borderDark;
            cancelBtn.TextColor = textPrimary;
            cancelBtn.Click += OnCancelClick;
            Controls.Add(cancelBtn);
        }

        private void ApplyLanguage()
        {
            if (langToggle != null)
            {
                langToggle.CurrentLanguage = currentLang;
            }
            Color textPrimary = Color.FromArgb(241, 245, 249);
            if (!uninstallMode)
            {
                Text = T("Setup: Antigravity for Office", "Installer: Antigravity for Office");
                if (headerSubLabel != null)
                {
                    headerSubLabel.Text = T(
                        "Setup v" + AppVersion + " for Word, Excel, and PowerPoint",
                        "Installer v" + AppVersion + " untuk Word, Excel, dan PowerPoint");
                }
                if (agyRow != null)
                {
                    agyRow.SetStatus(
                        hasAgyCached
                            ? T("Google Antigravity app is ready", "Aplikasi Google Antigravity sudah siap")
                            : T("Google Antigravity not found (required for Google sign-in)", "Aplikasi Google Antigravity belum ditemukan (diperlukan untuk login)"),
                        hasAgyCached ? Color.FromArgb(34, 197, 94) : Color.FromArgb(245, 158, 11),
                        textPrimary);
                }
                if (locLabel != null)
                {
                    locLabel.Text = T("Install folder", "Folder pemasangan");
                }
                if (browseBtn != null)
                {
                    browseBtn.Text = T("Browse...", "Pilih...");
                }
                if (autoStartCheck != null)
                {
                    autoStartCheck.Text = T(
                        "Start automatically when Windows starts",
                        "Aktif otomatis saat Windows menyala");
                }
                if (shortcutCheck != null)
                {
                    shortcutCheck.Text = T(
                        "Create Start Menu and Desktop shortcuts",
                        "Buat shortcut di Start Menu dan Desktop");
                }
                if (launchCheck != null)
                {
                    launchCheck.Text = T(
                        "Launch Antigravity for Office when done",
                        "Jalankan Antigravity for Office setelah selesai");
                }
                if (statusLabel != null && !busy && !completed)
                {
                    statusLabel.Text = hasAgyCached
                        ? T("Ready to install without Administrator rights.", "Siap memasang tanpa memerlukan hak Administrator.")
                        : T("Note: install Google Antigravity (antigravity.google) to sign in later.", "Catatan: pasang Google Antigravity (antigravity.google) untuk login akun.");
                }
                if (primaryBtn != null)
                {
                    primaryBtn.Text = completed
                        ? T("Done", "Selesai")
                        : T("Install Now", "Pasang Sekarang");
                }
                if (cancelBtn != null)
                {
                    cancelBtn.Text = T("Cancel", "Batal");
                }
            }
            else
            {
                Text = T("Uninstall: Antigravity for Office", "Hapus: Antigravity for Office");
                if (headerSubLabel != null)
                {
                    headerSubLabel.Text = T("Remove Application", "Penghapusan Aplikasi");
                }
                if (uninstallQuestionLabel != null)
                {
                    uninstallQuestionLabel.Text = T(
                        "Remove Antigravity for Office from this PC?",
                        "Hapus Antigravity for Office dari komputer ini?");
                }
                if (uninstallDetailLabel != null)
                {
                    uninstallDetailLabel.Text = T(
                        "App files, settings, logs, local certificate, Office integration, auto-start, and shortcuts will be removed cleanly.",
                        "File aplikasi, pengaturan, log, sertifikat lokal, integrasi Office, auto-start, dan shortcut akan dihapus bersih.");
                }
                if (statusLabel != null && !busy && !completed)
                {
                    statusLabel.Text = T("Ready to uninstall.", "Siap menghapus aplikasi.");
                }
                if (primaryBtn != null)
                {
                    primaryBtn.Text = completed
                        ? T("Done", "Selesai")
                        : T("Uninstall", "Hapus Aplikasi");
                }
                if (cancelBtn != null)
                {
                    cancelBtn.Text = T("Cancel", "Batal");
                }
            }
        }

        private static string GetDefaultInstallDir()
        {
            return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "Programs",
                "AntigravityOffice");
        }

        private static bool IsSafeNonRootPath(string path)
        {
            try
            {
                if (string.IsNullOrEmpty(path))
                {
                    return false;
                }
                string full = Path.GetFullPath(path).TrimEnd('\\');
                string root = (Path.GetPathRoot(full) ?? "").TrimEnd('\\');
                if (string.Equals(full, root, StringComparison.OrdinalIgnoreCase))
                {
                    return false;
                }
                string winDir = (Environment.GetFolderPath(Environment.SpecialFolder.Windows) ?? "").TrimEnd('\\');
                string progFiles = (Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles) ?? "").TrimEnd('\\');
                string progFilesX86 = (Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86) ?? "").TrimEnd('\\');
                if (string.Equals(full, winDir, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(full, progFiles, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(full, progFilesX86, StringComparison.OrdinalIgnoreCase))
                {
                    return false;
                }
                return Path.IsPathRooted(full);
            }
            catch
            {
                return false;
            }
        }

        private string ResolveInitialInstallDir(bool isUninstall)
        {
            if (isUninstall)
            {
                try
                {
                    string exeDir = Path.GetDirectoryName(Application.ExecutablePath);
                    string exeName = Path.GetFileName(Application.ExecutablePath);
                    if (!string.IsNullOrEmpty(exeDir) &&
                        (string.Equals(exeName, "Uninstall.exe", StringComparison.OrdinalIgnoreCase) ||
                         File.Exists(Path.Combine(exeDir, "apps", "tray-win", "AntigravityOffice.exe"))) &&
                        IsSafeNonRootPath(exeDir))
                    {
                        return Path.GetFullPath(exeDir);
                    }
                }
                catch
                {
                }
            }

            try
            {
                using (RegistryKey uk = Registry.CurrentUser.OpenSubKey(UninstallRegPath, false))
                {
                    if (uk != null)
                    {
                        object locObj = uk.GetValue("InstallLocation");
                        string loc = locObj != null ? locObj.ToString().Trim() : "";
                        if (IsSafeNonRootPath(loc))
                        {
                            return Path.GetFullPath(loc);
                        }
                    }
                }
            }
            catch
            {
            }

            return GetDefaultInstallDir();
        }

        private bool ValidateCustomInstallDir(string rawPath, out string normalized, out string errMsg)
        {
            normalized = null;
            errMsg = null;
            string trimmed = rawPath != null ? rawPath.Trim() : "";
            if (string.IsNullOrEmpty(trimmed))
            {
                errMsg = T("Please enter a valid install folder.", "Masukkan lokasi folder pemasangan yang valid.");
                return false;
            }
            try
            {
                string expanded = Environment.ExpandEnvironmentVariables(trimmed);
                string full = Path.GetFullPath(expanded);
                if (!IsSafeNonRootPath(full))
                {
                    errMsg = T(
                        "Choose a specific subfolder (not a drive root or Windows folder).",
                        "Pilih subfolder khusus (bukan root drive atau folder Windows).");
                    return false;
                }
                normalized = full;
                return true;
            }
            catch
            {
                errMsg = T("The install folder path is invalid.", "Format path folder pemasangan tidak valid.");
                return false;
            }
        }

        private void OnBrowseFolderClick(object sender, EventArgs e)
        {
            if (busy || completed)
            {
                return;
            }
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = T("Select installation folder", "Pilih folder pemasangan");
                dlg.ShowNewFolderButton = true;
                try
                {
                    string candidate = installDirBox != null ? installDirBox.Text.Trim() : installDir;
                    if (!string.IsNullOrEmpty(candidate))
                    {
                        string expanded = Environment.ExpandEnvironmentVariables(candidate);
                        if (Directory.Exists(expanded))
                        {
                            dlg.SelectedPath = expanded;
                        }
                        else
                        {
                            string parent = Path.GetDirectoryName(expanded);
                            if (!string.IsNullOrEmpty(parent) && Directory.Exists(parent))
                            {
                                dlg.SelectedPath = parent;
                            }
                        }
                    }
                }
                catch
                {
                }

                if (dlg.ShowDialog(this) == DialogResult.OK && !string.IsNullOrEmpty(dlg.SelectedPath))
                {
                    string chosen = dlg.SelectedPath.TrimEnd('\\');
                    string leaf = Path.GetFileName(chosen) ?? "";
                    string targetDir = string.Equals(leaf, "AntigravityOffice", StringComparison.OrdinalIgnoreCase)
                        ? chosen
                        : Path.Combine(chosen + "\\", "AntigravityOffice");
                    installDir = targetDir;
                    if (installDirBox != null)
                    {
                        installDirBox.Text = installDir;
                    }
                    if (statusLabel != null)
                    {
                        statusLabel.ForeColor = hasAgyCached ? Color.FromArgb(148, 163, 184) : Color.FromArgb(253, 230, 138);
                        statusLabel.Text = hasAgyCached
                            ? T("Ready to install without Administrator rights.", "Siap memasang tanpa memerlukan hak Administrator.")
                            : T("Note: install Google Antigravity (antigravity.google) to sign in later.", "Catatan: pasang Google Antigravity (antigravity.google) untuk login akun.");
                    }
                }
            }
        }

        private string ResolveAgyExecutable()
        {
            string std = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "agy",
                "bin",
                "agy.exe");
            if (File.Exists(std))
            {
                return std;
            }
            return FindInPath("agy.exe");
        }

        private string FindInPath(string exeName)
        {
            string envPath = Environment.GetEnvironmentVariable("PATH");
            if (string.IsNullOrEmpty(envPath))
            {
                return null;
            }
            string[] dirs = envPath.Split(Path.PathSeparator);
            for (int i = 0; i < dirs.Length; i++)
            {
                string d = dirs[i] != null ? dirs[i].Trim() : "";
                if (string.IsNullOrEmpty(d))
                {
                    continue;
                }
                try
                {
                    string candidate = Path.Combine(d, exeName);
                    if (File.Exists(candidate))
                    {
                        return candidate;
                    }
                }
                catch
                {
                }
            }
            return null;
        }

        private void SetProgress(int pct, string message)
        {
            if (IsDisposed || !IsHandleCreated)
            {
                return;
            }
            BeginInvoke(new MethodInvoker(delegate
            {
                progressBar.Value = pct;
                statusLabel.Text = message;
                statusLabel.ForeColor = Color.FromArgb(148, 163, 184);
            }));
        }

        private void StopExistingServices()
        {
            string[] procNames = new string[] { "AntigravityOffice", "AntigravityOfficeTray", "AntigravityBridge" };
            for (int i = 0; i < procNames.Length; i++)
            {
                try
                {
                    Process[] procs = Process.GetProcessesByName(procNames[i]);
                    for (int j = 0; j < procs.Length; j++)
                    {
                        try
                        {
                            if (!procs[j].HasExited)
                            {
                                procs[j].Kill();
                                procs[j].WaitForExit(3000);
                            }
                        }
                        catch
                        {
                        }
                    }
                }
                catch
                {
                }
            }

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
                            int pid = Convert.ToInt32(obj["ProcessId"]);
                            try
                            {
                                Process p = Process.GetProcessById(pid);
                                if (!p.HasExited)
                                {
                                    p.Kill();
                                    p.WaitForExit(2000);
                                }
                            }
                            catch
                            {
                            }
                        }
                    }
                }
            }
            catch
            {
            }
        }

        private void OnInstallPrimaryClick(object sender, EventArgs e)
        {
            if (completed)
            {
                Close();
                return;
            }
            if (busy)
            {
                return;
            }

            string chosenPath;
            string pathError;
            string rawInput = installDirBox != null ? installDirBox.Text : installDir;
            if (!ValidateCustomInstallDir(rawInput, out chosenPath, out pathError))
            {
                statusLabel.ForeColor = Color.FromArgb(252, 165, 165);
                statusLabel.Text = pathError;
                return;
            }
            installDir = chosenPath;
            if (installDirBox != null)
            {
                installDirBox.Text = installDir;
            }

            busy = true;
            bool enableAutoStart = autoStartCheck.Checked;
            bool createShortcuts = shortcutCheck.Checked;
            bool launchAfter = launchCheck.Checked;

            if (installDirBox != null) installDirBox.Enabled = false;
            if (browseBtn != null) browseBtn.Enabled = false;
            autoStartCheck.Enabled = false;
            shortcutCheck.Enabled = false;
            launchCheck.Enabled = false;
            primaryBtn.Enabled = false;
            cancelBtn.Enabled = false;
            if (langToggle != null) langToggle.Enabled = false;

            ThreadPool.QueueUserWorkItem(delegate
            {
                try
                {
                    SetProgress(8, T("Stopping active background services...", "Menghentikan layanan yang sedang berjalan..."));
                    StopExistingServices();

                    SetProgress(18, T("Extracting app files...", "Mengekstrak file aplikasi..."));
                    Directory.CreateDirectory(installDir);

                    long totalExtractedKB = 0;
                    using (Stream resStream = Assembly.GetExecutingAssembly().GetManifestResourceStream(PayloadResourceName))
                    {
                        if (resStream == null)
                        {
                            throw new InvalidOperationException(T(
                                "Internal setup package was not found.",
                                "Paket instalasi internal tidak ditemukan."));
                        }
                        using (ZipArchive archive = new ZipArchive(resStream, ZipArchiveMode.Read))
                        {
                            int count = archive.Entries.Count;
                            int idx = 0;
                            string rootFull = Path.GetFullPath(installDir);
                            if (!rootFull.EndsWith(Path.DirectorySeparatorChar.ToString()))
                            {
                                rootFull += Path.DirectorySeparatorChar;
                            }

                            foreach (ZipArchiveEntry entry in archive.Entries)
                            {
                                idx++;
                                string rel = entry.FullName.Replace('/', Path.DirectorySeparatorChar);
                                string destPath = Path.GetFullPath(Path.Combine(rootFull, rel));
                                if (!destPath.StartsWith(rootFull, StringComparison.OrdinalIgnoreCase))
                                {
                                    continue;
                                }
                                if (string.IsNullOrEmpty(entry.Name))
                                {
                                    Directory.CreateDirectory(destPath);
                                    continue;
                                }
                                string parent = Path.GetDirectoryName(destPath);
                                if (!string.IsNullOrEmpty(parent))
                                {
                                    Directory.CreateDirectory(parent);
                                }
                                try
                                {
                                    using (Stream entryStream = entry.Open())
                                    using (FileStream outStream = new FileStream(destPath, FileMode.Create, FileAccess.Write, FileShare.None))
                                    {
                                        entryStream.CopyTo(outStream);
                                    }
                                }
                                catch (IOException ioEx)
                                {
                                    if (rel.IndexOf("office-com", StringComparison.OrdinalIgnoreCase) >= 0)
                                    {
                                        throw new InvalidOperationException(T(
                                            "Please close Microsoft Word, Excel, and PowerPoint before installing.",
                                            "Tutup Microsoft Word, Excel, dan PowerPoint terlebih dahulu sebelum memasang."), ioEx);
                                    }
                                    throw;
                                }
                                catch (UnauthorizedAccessException uaEx)
                                {
                                    if (rel.IndexOf("office-com", StringComparison.OrdinalIgnoreCase) >= 0)
                                    {
                                        throw new InvalidOperationException(T(
                                            "Please close Microsoft Word, Excel, and PowerPoint before installing.",
                                            "Tutup Microsoft Word, Excel, dan PowerPoint terlebih dahulu sebelum memasang."), uaEx);
                                    }
                                    throw;
                                }
                                totalExtractedKB += (entry.Length + 1023) / 1024;
                                if (count > 0 && idx % 10 == 0)
                                {
                                    int pct = 18 + (int)Math.Round((idx * 42.0) / count);
                                    SetProgress(pct, T("Extracting app files...", "Mengekstrak file aplikasi..."));
                                }
                            }
                        }
                    }

                    SetProgress(64, T(
                        "Configuring local security and Office Add-in...",
                        "Menyiapkan keamanan lokal dan integrasi Office..."));
                    string setupScript = Path.Combine(installDir, "apps", "tray-win", "setup-windows.ps1");
                    string setupArgs = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File \"" +
                                       setupScript + "\" -RootDir \"" + installDir + "\" -Port 3791 -SkipLoginCheck";
                    if (enableAutoStart)
                    {
                        setupArgs += " -EnableAutoStart";
                    }

                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = "powershell.exe";
                    psi.Arguments = setupArgs;
                    psi.WorkingDirectory = installDir;
                    psi.UseShellExecute = false;
                    psi.CreateNoWindow = true;
                    psi.WindowStyle = ProcessWindowStyle.Hidden;
                    psi.RedirectStandardOutput = true;
                    psi.RedirectStandardError = true;

                    using (Process ps = Process.Start(psi))
                    {
                        string outText = ps.StandardOutput.ReadToEnd();
                        string errText = ps.StandardError.ReadToEnd();
                        ps.WaitForExit();
                        if (ps.ExitCode != 0)
                        {
                            string msg = !string.IsNullOrEmpty(errText) ? errText.Trim() : outText.Trim();
                            throw new InvalidOperationException(!string.IsNullOrEmpty(msg)
                                ? msg
                                : T("Office Add-in setup failed.", "Setup Office gagal."));
                        }
                    }

                    if (!enableAutoStart)
                    {
                        try
                        {
                            using (RegistryKey rk = Registry.CurrentUser.OpenSubKey(RunRegPath, true))
                            {
                                if (rk != null)
                                {
                                    rk.DeleteValue("AntigravityOffice", false);
                                    rk.DeleteValue("AntigravityOfficeTray", false);
                                }
                            }
                        }
                        catch
                        {
                        }
                    }

                    SetProgress(84, T(
                        "Creating shortcuts and Windows app entry...",
                        "Membuat shortcut dan entri aplikasi Windows..."));
                    string appExe = Path.Combine(installDir, "apps", "tray-win", "AntigravityOffice.exe");
                    string icoPath = Path.Combine(installDir, "apps", "tray-win", "antigravity-office.ico");
                    string uninstallerPath = Path.Combine(installDir, "Uninstall.exe");
                    File.Copy(Application.ExecutablePath, uninstallerPath, true);

                    using (RegistryKey uk = Registry.CurrentUser.CreateSubKey(UninstallRegPath))
                    {
                        if (uk != null)
                        {
                            uk.SetValue("DisplayName", AppDisplayName, RegistryValueKind.String);
                            uk.SetValue("DisplayVersion", AppVersion, RegistryValueKind.String);
                            uk.SetValue("Publisher", "Antigravity Office", RegistryValueKind.String);
                            uk.SetValue("InstallLocation", installDir, RegistryValueKind.String);
                            uk.SetValue("DisplayIcon", File.Exists(icoPath) ? icoPath : appExe, RegistryValueKind.String);
                            uk.SetValue("UninstallString", "\"" + uninstallerPath + "\" --uninstall", RegistryValueKind.String);
                            uk.SetValue("NoModify", 1, RegistryValueKind.DWord);
                            uk.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                            uk.SetValue("EstimatedSize", (int)Math.Max(1024, totalExtractedKB), RegistryValueKind.DWord);
                        }
                    }

                    string desktopLnk = Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),
                        "Antigravity for Office.lnk");
                    string startMenuLnk = Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.Programs),
                        "Antigravity for Office",
                        "Antigravity for Office.lnk");

                    if (createShortcuts)
                    {
                        CreateShortcutHidden(desktopLnk, appExe, "--root \"" + installDir + "\" --port 3791", installDir, appExe);
                    }
                    else
                    {
                        try { if (File.Exists(desktopLnk)) File.Delete(desktopLnk); } catch { }
                        try { if (File.Exists(startMenuLnk)) File.Delete(startMenuLnk); } catch { }
                    }

                    UserPreferences.SaveLanguage(currentLang);

                    if (launchAfter && File.Exists(appExe))
                    {
                        SetProgress(95, T("Starting Antigravity for Office...", "Menjalankan Antigravity for Office..."));
                        ProcessStartInfo appPsi = new ProcessStartInfo();
                        appPsi.FileName = appExe;
                        appPsi.Arguments = autoUpdateMode
                            ? "--root \"" + installDir + "\" --port 3791 --minimized"
                            : "--root \"" + installDir + "\" --port 3791";
                        appPsi.WorkingDirectory = installDir;
                        Process.Start(appPsi);
                    }

                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke(new MethodInvoker(delegate
                        {
                            busy = false;
                            completed = true;
                            if (langToggle != null) langToggle.Enabled = true;
                            progressBar.Value = 100;
                            statusLabel.Text = T(
                                "Setup complete! Ready to use in Word, Excel, and PowerPoint.",
                                "Instalasi selesai! Siap dipakai di Word, Excel, dan PowerPoint.");
                            statusLabel.ForeColor = Color.FromArgb(134, 239, 172);
                            primaryBtn.Text = T("Done", "Selesai");
                            primaryBtn.UseGradient = true;
                            primaryBtn.Enabled = true;
                            cancelBtn.Visible = false;
                            primaryBtn.Width = cancelBtn.Right - primaryBtn.Left;
                            if (autoUpdateMode)
                            {
                                Close();
                            }
                        }));
                    }
                }
                catch (Exception ex)
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke(new MethodInvoker(delegate
                        {
                            busy = false;
                            if (langToggle != null) langToggle.Enabled = true;
                            if (installDirBox != null) installDirBox.Enabled = true;
                            if (browseBtn != null) browseBtn.Enabled = true;
                            autoStartCheck.Enabled = true;
                            shortcutCheck.Enabled = true;
                            launchCheck.Enabled = true;
                            primaryBtn.Enabled = true;
                            cancelBtn.Enabled = true;
                            statusLabel.Text = T("Setup failed: ", "Gagal memasang: ") + ex.Message;
                            statusLabel.ForeColor = Color.FromArgb(252, 165, 165);
                        }));
                    }
                }
            });
        }

        private void OnUninstallPrimaryClick(object sender, EventArgs e)
        {
            if (completed)
            {
                Close();
                return;
            }
            if (busy)
            {
                return;
            }

            busy = true;
            primaryBtn.Enabled = false;
            cancelBtn.Enabled = false;
            if (langToggle != null) langToggle.Enabled = false;

            ThreadPool.QueueUserWorkItem(delegate
            {
                try
                {
                    SetProgress(15, T("Stopping Antigravity for Office...", "Menghentikan Antigravity for Office..."));
                    StopExistingServices();
                    Thread.Sleep(250);

                    SetProgress(35, T(
                        "Removing auto-start and Office Add-in settings...",
                        "Menghapus pengaturan auto-start dan integrasi Office..."));
                    try
                    {
                        using (RegistryKey rk = Registry.CurrentUser.OpenSubKey(RunRegPath, true))
                        {
                            if (rk != null)
                            {
                                rk.DeleteValue("AntigravityOffice", false);
                                rk.DeleteValue("AntigravityOfficeTray", false);
                            }
                        }
                    }
                    catch { }

                    try
                    {
                        using (RegistryKey wk = Registry.CurrentUser.OpenSubKey(WefDevRegPath, true))
                        {
                            if (wk != null)
                            {
                                string[] names = wk.GetValueNames();
                                for (int i = 0; i < names.Length; i++)
                                {
                                    string valName = names[i] ?? "";
                                    object valObj = wk.GetValue(valName);
                                    string valStr = valObj != null ? valObj.ToString() : "";
                                    if (valName.IndexOf("antigravity-office-manifest.xml", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                        valName.IndexOf(ManifestAddinId, StringComparison.OrdinalIgnoreCase) >= 0 ||
                                        valStr.IndexOf("antigravity-office-manifest.xml", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                        valStr.IndexOf(ManifestAddinId, StringComparison.OrdinalIgnoreCase) >= 0)
                                    {
                                        wk.DeleteValue(valName, false);
                                    }
                                }
                            }
                        }
                    }
                    catch { }

                    try
                    {
                        Registry.CurrentUser.DeleteSubKeyTree(UninstallRegPath, false);
                    }
                    catch { }

                    SetProgress(55, T(
                        "Removing local certificates and Office cache...",
                        "Menghapus sertifikat lokal dan cache Office..."));
                    RemoveLocalCertificates();
                    RemoveOfficeWefCacheEntries();
                    RemoveOfficeComAddinRegistration();

                    SetProgress(75, T(
                        "Removing shortcuts, settings, logs, and app files...",
                        "Menghapus shortcut, pengaturan, log, dan file aplikasi..."));
                    string desktopLnk = Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),
                        "Antigravity for Office.lnk");
                    try { if (File.Exists(desktopLnk)) File.Delete(desktopLnk); } catch { }

                    string startMenuDir = Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.Programs),
                        "Antigravity for Office");
                    try { if (Directory.Exists(startMenuDir)) Directory.Delete(startMenuDir, true); } catch { }

                    string appDataDir = Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "AntigravityOffice");
                    try { if (Directory.Exists(appDataDir)) Directory.Delete(appDataDir, true); } catch { }

                    DeleteInstallFilesExceptSelf();
                    scheduleInstallDirCleanup = true;

                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke(new MethodInvoker(delegate
                        {
                            busy = false;
                            completed = true;
                            if (langToggle != null) langToggle.Enabled = true;
                            progressBar.Value = 100;
                            statusLabel.Text = T(
                                "Antigravity for Office has been removed.",
                                "Antigravity for Office berhasil dihapus.");
                            statusLabel.ForeColor = Color.FromArgb(134, 239, 172);
                            primaryBtn.Text = T("Done", "Selesai");
                            primaryBtn.UseGradient = true;
                            primaryBtn.Enabled = true;
                            cancelBtn.Visible = false;
                            primaryBtn.Width = cancelBtn.Right - primaryBtn.Left;
                        }));
                    }
                }
                catch (Exception ex)
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke(new MethodInvoker(delegate
                        {
                            busy = false;
                            if (langToggle != null) langToggle.Enabled = true;
                            primaryBtn.Enabled = true;
                            cancelBtn.Enabled = true;
                            statusLabel.Text = T("Uninstall failed: ", "Gagal menghapus: ") + ex.Message;
                            statusLabel.ForeColor = Color.FromArgb(252, 165, 165);
                        }));
                    }
                }
            });
        }

        private void CreateShortcutHidden(string lnkPath, string target, string args, string workDir, string iconPath)
        {
            try
            {
                string escaped =
                    "$w = New-Object -ComObject WScript.Shell; " +
                    "$l = $w.CreateShortcut('" + lnkPath.Replace("'", "''") + "'); " +
                    "$l.TargetPath = '" + target.Replace("'", "''") + "'; " +
                    "$l.Arguments = '" + args.Replace("'", "''") + "'; " +
                    "$l.WorkingDirectory = '" + workDir.Replace("'", "''") + "'; " +
                    "$l.IconLocation = '" + iconPath.Replace("'", "''") + ",0'; " +
                    "$l.Save()";
                string encoded = Convert.ToBase64String(Encoding.Unicode.GetBytes(escaped));
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = "powershell.exe";
                psi.Arguments = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -EncodedCommand " + encoded;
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
        }

        private void RemoveLocalCertificates()
        {
            try
            {
                X509Store myStore = new X509Store(StoreName.My, StoreLocation.CurrentUser);
                myStore.Open(OpenFlags.ReadWrite);
                try
                {
                    X509Certificate2Collection toRemove = new X509Certificate2Collection();
                    foreach (X509Certificate2 cert in myStore.Certificates)
                    {
                        bool isCa = string.Equals(cert.Subject, "CN=Antigravity Office Local CA", StringComparison.OrdinalIgnoreCase);
                        bool isLeaf = string.Equals(cert.Subject, "CN=localhost", StringComparison.OrdinalIgnoreCase) &&
                                      string.Equals(cert.Issuer, "CN=Antigravity Office Local CA", StringComparison.OrdinalIgnoreCase);
                        if (isCa || isLeaf)
                        {
                            toRemove.Add(cert);
                        }
                    }
                    if (toRemove.Count > 0)
                    {
                        myStore.RemoveRange(toRemove);
                    }
                }
                finally
                {
                    myStore.Close();
                }
            }
            catch
            {
            }

            try
            {
                X509Store rootStore = new X509Store(StoreName.Root, StoreLocation.CurrentUser);
                rootStore.Open(OpenFlags.ReadWrite);
                try
                {
                    X509Certificate2Collection toRemove = new X509Certificate2Collection();
                    foreach (X509Certificate2 cert in rootStore.Certificates)
                    {
                        if (string.Equals(cert.Subject, "CN=Antigravity Office Local CA", StringComparison.OrdinalIgnoreCase))
                        {
                            toRemove.Add(cert);
                        }
                    }
                    if (toRemove.Count > 0)
                    {
                        rootStore.RemoveRange(toRemove);
                    }
                }
                finally
                {
                    rootStore.Close();
                }
            }
            catch
            {
            }
        }

        private void RemoveOfficeWefCacheEntries()
        {
            try
            {
                string wefDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "Microsoft",
                    "Office",
                    "16.0",
                    "Wef");
                if (!Directory.Exists(wefDir))
                {
                    return;
                }
                string[] dirs = Directory.GetDirectories(wefDir, "*", SearchOption.AllDirectories);
                for (int i = dirs.Length - 1; i >= 0; i--)
                {
                    string name = Path.GetFileName(dirs[i]) ?? "";
                    if (name.IndexOf(ManifestAddinId, StringComparison.OrdinalIgnoreCase) >= 0 ||
                        name.IndexOf("antigravity", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        try { Directory.Delete(dirs[i], true); } catch { }
                    }
                }
                string[] files = Directory.GetFiles(wefDir, "*", SearchOption.AllDirectories);
                for (int i = 0; i < files.Length; i++)
                {
                    string name = Path.GetFileName(files[i]) ?? "";
                    if (name.IndexOf(ManifestAddinId, StringComparison.OrdinalIgnoreCase) >= 0 ||
                        name.IndexOf("antigravity", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        try { File.Delete(files[i]); } catch { }
                    }
                }
            }
            catch
            {
            }
        }

        private void RemoveOfficeComAddinRegistration()
        {
            string[] viewsProgIds = new string[] { ConnectProgId, TaskPaneHostProgId };
            string[] viewsClsids = new string[] { ConnectClsid, TaskPaneHostClsid };
            RegistryView[] views = new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 };

            for (int v = 0; v < views.Length; v++)
            {
                try
                {
                    using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, views[v]))
                    {
                        for (int p = 0; p < viewsProgIds.Length; p++)
                        {
                            try { hkcu.DeleteSubKeyTree("Software\\Classes\\" + viewsProgIds[p], false); } catch { }
                        }
                        for (int c = 0; c < viewsClsids.Length; c++)
                        {
                            try { hkcu.DeleteSubKeyTree("Software\\Classes\\CLSID\\" + viewsClsids[c], false); } catch { }
                        }
                    }
                }
                catch
                {
                }
            }

            string[] officeApps = new string[] { "Word", "Excel", "PowerPoint" };
            for (int i = 0; i < officeApps.Length; i++)
            {
                string appName = officeApps[i];
                try
                {
                    Registry.CurrentUser.DeleteSubKeyTree(
                        "Software\\Microsoft\\Office\\" + appName + "\\Addins\\" + ConnectProgId,
                        false);
                }
                catch
                {
                }
                try
                {
                    using (RegistryKey rk = Registry.CurrentUser.OpenSubKey(
                        "Software\\Microsoft\\Office\\16.0\\" + appName + "\\Resiliency\\DoNotDisableAddinList",
                        true))
                    {
                        if (rk != null)
                        {
                            rk.DeleteValue(ConnectProgId, false);
                        }
                    }
                }
                catch
                {
                }
            }
        }

        private void DeleteInstallFilesExceptSelf()
        {
            if (!IsSafeNonRootPath(installDir) || !Directory.Exists(installDir))
            {
                return;
            }
            string selfPath = "";
            try { selfPath = Path.GetFullPath(Application.ExecutablePath); } catch { }

            try
            {
                string[] subDirs = Directory.GetDirectories(installDir);
                for (int i = 0; i < subDirs.Length; i++)
                {
                    try { Directory.Delete(subDirs[i], true); } catch { }
                }
            }
            catch { }

            try
            {
                string[] files = Directory.GetFiles(installDir);
                for (int i = 0; i < files.Length; i++)
                {
                    try
                    {
                        string full = Path.GetFullPath(files[i]);
                        if (!string.IsNullOrEmpty(selfPath) &&
                            string.Equals(full, selfPath, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }
                        File.Delete(files[i]);
                    }
                    catch { }
                }
            }
            catch { }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            base.OnFormClosed(e);
            if (scheduleInstallDirCleanup && IsSafeNonRootPath(installDir) && Directory.Exists(installDir))
            {
                try
                {
                    ProcessStartInfo delPsi = new ProcessStartInfo();
                    delPsi.FileName = "cmd.exe";
                    delPsi.Arguments = "/c for /l %i in (1,1,10) do (rmdir /s /q \"" + installDir + "\" 2>nul & if not exist \"" + installDir + "\" exit & ping -n 2 127.0.0.1 >nul)";
                    delPsi.UseShellExecute = false;
                    delPsi.CreateNoWindow = true;
                    delPsi.WindowStyle = ProcessWindowStyle.Hidden;
                    Process.Start(delPsi);
                }
                catch { }
            }
        }

        private void OnCancelClick(object sender, EventArgs e)
        {
            if (!busy)
            {
                Close();
            }
        }
    }
}
