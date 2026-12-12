using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.IO;
using System.Management;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("AntigravityOffice")]
[assembly: AssemblyProduct("Antigravity for Office")]
[assembly: AssemblyCompany("Antigravity Office")]
[assembly: AssemblyVersion("1.1.0.0")]
[assembly: AssemblyFileVersion("1.1.0.0")]

namespace AntigravityOfficeApp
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

        private static void WriteSettings(string lang, bool autoUpdate)
        {
            string normalized = string.Equals(lang, "id", StringComparison.OrdinalIgnoreCase) ? "id" : "en";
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

        public static void SaveLanguage(string lang)
        {
            WriteSettings(lang, LoadAutoUpdate());
        }

        public static void SaveAutoUpdate(bool enabled)
        {
            WriteSettings(LoadLanguage(), enabled);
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
            int nextHover = e.X < (Width / 2) ? 0 : 1;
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
            if (e.Button == MouseButtons.Left)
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
        private readonly string currentLang;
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
            string currentLang,
            bool initialSignedIn,
            string initialEmail,
            Action onAccountChanged)
        {
            this.agyExePath = agyExePath;
            this.port = port;
            this.dpiScale = dpiScale;
            this.currentLang = string.Equals(currentLang, "id", StringComparison.OrdinalIgnoreCase) ? "id" : "en";
            this.signedIn = initialSignedIn;
            this.currentEmail = initialEmail;
            this.onAccountChanged = onAccountChanged;

            DoubleBuffered = true;
            AutoScaleMode = AutoScaleMode.None;
            Text = T("Google Account", "Akun Google");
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

        private string T(string en, string id)
        {
            return currentLang == "id" ? id : en;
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
            title.UseMnemonic = false;
            title.Text = T("Google Account", "Akun Google");
            title.Font = new Font("Segoe UI Semibold", 12.5F, FontStyle.Bold);
            title.ForeColor = textPrimary;
            title.BackColor = Color.Transparent;
            title.AutoSize = true;
            title.Location = new Point(pad, S(14));
            Controls.Add(title);

            Label subtitle = new Label();
            subtitle.UseMnemonic = false;
            subtitle.Text = T(
                "Manage the Google account used for AI in Microsoft Office",
                "Kelola akun Google untuk layanan AI di Microsoft Office");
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
            headlineLabel.UseMnemonic = false;
            headlineLabel.Font = new Font("Segoe UI Semibold", 10.75F, FontStyle.Bold);
            headlineLabel.ForeColor = textPrimary;
            headlineLabel.BackColor = Color.Transparent;
            headlineLabel.TextAlign = ContentAlignment.MiddleLeft;
            headlineLabel.Location = new Point(S(16), S(14));
            headlineLabel.Size = new Size(S(332), S(24));
            infoCard.Controls.Add(headlineLabel);

            subLabel = new Label();
            subLabel.UseMnemonic = false;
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
            sendCodeBtn.Text = T("Submit Code", "Kirim Kode");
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
            closeBtn.Text = T("Close", "Tutup");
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
            headlineLabel.Text = T("Google Account Connected", "Akun Google Terhubung");
            subLabel.Text = !string.IsNullOrEmpty(currentEmail)
                ? currentEmail
                : T("Active Google subscription session", "Akun Google aktif");
            statusRow.SetStatus(
                T("Ready in Word, Excel, and PowerPoint", "Siap digunakan di Word, Excel, dan PowerPoint"),
                Color.FromArgb(34, 197, 94),
                Color.FromArgb(148, 163, 184));
            primaryBtn.Text = T("Switch Account", "Ganti Akun");
            primaryBtn.UseGradient = true;
            primaryBtn.Enabled = true;
            secondaryBtn.Text = T("Sign Out", "Keluar Akun");
            secondaryBtn.Enabled = true;
            closeBtn.Text = T("Close", "Tutup");
            closeBtn.Enabled = true;
            LayoutButtonsForMode(true, false);
        }

        private void ApplySignedOutState()
        {
            inLoginFlow = false;
            loginSuccess = false;
            busy = false;
            headlineLabel.Text = T("Not Signed In", "Belum Masuk Akun Google");
            subLabel.Text = T(
                "Sign in with Google to use the AI assistant",
                "Masuk menggunakan akun Google untuk memakai asisten AI");
            statusRow.SetStatus(
                T("Currently signed out", "Akun Google saat ini sedang keluar"),
                Color.FromArgb(245, 158, 11),
                Color.FromArgb(148, 163, 184));
            primaryBtn.Text = T("Sign In Now", "Masuk Sekarang");
            primaryBtn.UseGradient = true;
            primaryBtn.Enabled = true;
            closeBtn.Text = T("Close", "Tutup");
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

            headlineLabel.Text = T("Waiting for browser sign-in...", "Menunggu login di browser...");
            subLabel.Text = T(
                "Finish signing in with Google in the browser tab that opened.",
                "Selesaikan masuk akun Google di jendela browser yang terbuka.");
            statusRow.SetStatus(
                T("Connecting to Google sign-in...", "Menyiapkan proses masuk akun Google..."),
                Color.FromArgb(245, 158, 11),
                Color.FromArgb(148, 163, 184));
            primaryBtn.Text = T("Reopen Browser", "Buka Ulang Browser");
            primaryBtn.UseGradient = true;
            primaryBtn.Enabled = true;
            closeBtn.Text = T("Cancel", "Batal");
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
                                headlineLabel.Text = T("Unable to Start Sign-In", "Gagal Memulai Login");
                                subLabel.Text = ex.Message;
                                statusRow.SetStatus(
                                    T("Make sure Google Antigravity is installed", "Pastikan aplikasi Google Antigravity sudah terpasang"),
                                    Color.FromArgb(239, 68, 68),
                                    Color.FromArgb(148, 163, 184));
                                primaryBtn.Text = T("Try Again", "Coba Lagi");
                                closeBtn.Text = T("Close", "Tutup");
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
                                subLabel.Text = T(
                                    "Paste the sign-in code from your browser if prompted:",
                                    "Tempel kode masuk dari browser jika diminta:");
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
                            headlineLabel.Text = T("Signed In!", "Berhasil Terhubung!");
                            subLabel.Text = !string.IsNullOrEmpty(email)
                                ? email
                                : T("Your Google account is ready in Office.", "Akun Google siap digunakan di Office.");
                            statusRow.SetStatus(
                                T("Active for Word, Excel, and PowerPoint", "Aktif untuk Word, Excel, dan PowerPoint"),
                                Color.FromArgb(34, 197, 94),
                                Color.FromArgb(148, 163, 184));
                            primaryBtn.Text = T("Done", "Selesai");
                            primaryBtn.UseGradient = true;
                            LayoutButtonsForMode(false, false);
                            if (onAccountChanged != null)
                            {
                                onAccountChanged();
                            }
                            try
                            {
                                string successUrl = "https://localhost:" + port + "/auth-success?lang=" + currentLang;
                                if (!string.IsNullOrEmpty(email))
                                {
                                    successUrl += "&email=" + Uri.EscapeDataString(email);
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
                            headlineLabel.Text = T("Sign-In Not Completed", "Login Belum Selesai");
                            subLabel.Text = T(
                                "Sign-in was canceled or interrupted.",
                                "Proses masuk dibatalkan atau terputus.");
                            statusRow.SetStatus(
                                T("Click Try Again to open the browser", "Klik Coba Lagi untuk membuka browser"),
                                Color.FromArgb(245, 158, 11),
                                Color.FromArgb(148, 163, 184));
                            primaryBtn.Text = T("Try Again", "Coba Lagi");
                            primaryBtn.UseGradient = true;
                            closeBtn.Text = T("Close", "Tutup");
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
            headlineLabel.Text = T("Signing out...", "Mengeluarkan akun...");
            subLabel.Text = T("Please wait...", "Mohon tunggu sebentar...");
            statusRow.SetStatus(
                T("Clearing active Google account session...", "Membersihkan sesi akun Google saat ini..."),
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
                    T("Verifying code...", "Memeriksa kode..."),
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

        private enum HealthErrorKind
        {
            None,
            MissingFiles,
            StartFailed,
            CrashLoop,
            Unhealthy,
            NotRunning
        }

        private const string AppVersion = "1.1.0";
        private const string ReleasesLatestApiUrl = "https://api.github.com/repos/m28aditya2899/antigravity-plugin-msOffice/releases/latest";

        private readonly string rootDir;
        private readonly int port;
        private readonly string bridgeEntry;
        private readonly string logDir;
        private readonly string stdoutLog;
        private readonly string stderrLog;
        private readonly object logLock = new object();
        private readonly EventWaitHandle showGuiEvent;
        private float dpiScale = 1.0F;
        private string currentLang = "en";

        private NotifyIcon notifyIcon;
        private ContextMenuStrip trayMenu;
        private ToolStripMenuItem trayStatusItem;
        private ToolStripMenuItem trayOpenItem;
        private ToolStripMenuItem trayToggleEngineItem;
        private ToolStripMenuItem trayRestartItem;
        private ToolStripMenuItem trayLoginItem;
        private ToolStripMenuItem trayAutoStartItem;
        private ToolStripMenuItem trayCheckUpdateItem;
        private ToolStripMenuItem trayAutoUpdateItem;
        private ToolStripMenuItem trayLangMenuItem;
        private ToolStripMenuItem trayLangEnItem;
        private ToolStripMenuItem trayLangIdItem;
        private ToolStripMenuItem trayExitItem;

        private LanguageToggle langToggle;
        private Label headerSubLabel;
        private Label autoStartTitleLabel;
        private Label autoStartSubLabel;
        private Label updateTitleLabel;
        private Label updateSubLabel;
        private Label updateStatusLabel;
        private ModernToggleSwitch autoUpdateSwitch;
        private RoundedButton checkUpdateBtn;
        private Label footerHintLabel;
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
        private System.Windows.Forms.Timer autoUpdateTimer;
        private Process bridgeProc;
        private int externalBridgePid;
        private bool userStopped;
        private bool isExiting;
        private bool hasShownHideTip;
        private bool syncingAutoStart;
        private bool syncingAutoUpdate;
        private bool autoUpdateEnabled;
        private bool updateBusy;
        private bool updateIsAvailable;
        private string pendingUpdateVersion;
        private string pendingUpdateExeUrl;
        private string pendingUpdateShaUrl;
        private string updateProgressText;
        private string updateErrorText;
        private bool updateCheckedOnce;
        private bool healthCheckInFlight;
        private bool lastKnownActive;
        private bool lastAgyReady = true;
        private bool googleSignedIn;
        private string googleAccountEmail;
        private HealthErrorKind lastHealthErrorKind = HealthErrorKind.None;
        private string lastHealthErrorDetail;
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

            this.currentLang = UserPreferences.LoadLanguage();
            this.autoUpdateEnabled = UserPreferences.LoadAutoUpdate();

            DoubleBuffered = true;
            AutoScaleMode = AutoScaleMode.None;

            LoadIcons();
            InitializeUi();
            InitializeTray();
            ApplyLanguage();
            if (!IsHandleCreated)
            {
                CreateHandle();
            }

            SyncAutoStartControls();
            SyncAutoUpdateControls();
            StartShowEventListener();
            RefreshGoogleAccountStatusAsync();

            pollTimer = new System.Windows.Forms.Timer();
            pollTimer.Interval = 3000;
            pollTimer.Tick += OnPollTimerTick;
            pollTimer.Start();

            autoUpdateTimer = new System.Windows.Forms.Timer();
            autoUpdateTimer.Interval = 15000;
            autoUpdateTimer.Tick += OnAutoUpdateTimerTick;
            if (autoUpdateEnabled)
            {
                autoUpdateTimer.Start();
            }

            if (ResolveBridgeExePath() == null && !File.Exists(this.bridgeEntry))
            {
                lastKnownActive = false;
                lastHealthErrorKind = HealthErrorKind.MissingFiles;
                UpdateUiState();
            }
            else
            {
                StartEngine();
                TriggerHealthCheck();
            }
        }

        private string T(string en, string id)
        {
            return currentLang == "id" ? id : en;
        }

        private string FormatHealthError()
        {
            if (lastHealthErrorKind == HealthErrorKind.MissingFiles)
            {
                return T(
                    "Service files are missing. Please run the installer again.",
                    "Komponen layanan belum tersedia. Jalankan installer ulang.");
            }
            if (lastHealthErrorKind == HealthErrorKind.StartFailed)
            {
                return T("Could not start service: ", "Gagal menyalakan layanan: ") + (lastHealthErrorDetail ?? "");
            }
            if (lastHealthErrorKind == HealthErrorKind.CrashLoop)
            {
                return T(
                    "Service stopped unexpectedly. Click Restart to try again.",
                    "Layanan terhenti berulang kali. Coba klik Muat Ulang.");
            }
            if (lastHealthErrorKind == HealthErrorKind.Unhealthy)
            {
                return T(
                    "Service is not responding normally.",
                    "Layanan belum merespons dengan normal.");
            }
            if (lastHealthErrorKind == HealthErrorKind.NotRunning)
            {
                return T("Service is not running.", "Layanan sedang tidak berjalan.");
            }
            return null;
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
            Color bgDark = Color.FromArgb(11, 16, 26);           // #0b101a
            Color cardDark = Color.FromArgb(19, 26, 44);         // #131a2c
            Color borderDark = Color.FromArgb(35, 47, 77);       // #232f4d
            Color textPrimary = Color.FromArgb(241, 245, 249);   // #f1f5f9
            Color textSecondary = Color.FromArgb(148, 163, 184); // #94a3b8
            Color textMuted = Color.FromArgb(148, 163, 184);     // #94a3b8 (WCAG AA >= 6.7:1)

            Text = "Antigravity for Office";
            Icon = appIcon;
            BackColor = bgDark;
            ForeColor = textPrimary;
            Font = new Font("Segoe UI", 9.5F, FontStyle.Regular);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            MinimizeBox = true;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(S(436), S(556));

            int pad = S(22);
            int contentW = S(392);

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
            headerTitle.UseMnemonic = false;
            headerTitle.Text = "Antigravity for Office";
            headerTitle.Font = new Font("Segoe UI Semibold", 13.5F, FontStyle.Bold);
            headerTitle.ForeColor = textPrimary;
            headerTitle.BackColor = Color.Transparent;
            headerTitle.AutoSize = true;
            headerTitle.Location = new Point(pad + S(56), S(16));
            Controls.Add(headerTitle);

            headerSubLabel = new Label();
            headerSubLabel.UseMnemonic = false;
            headerSubLabel.Text = T(
                "AI for Word, Excel, and PowerPoint",
                "AI untuk Word, Excel, dan PowerPoint");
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

            RoundedCard statusCard = new RoundedCard();
            statusCard.Location = new Point(pad, S(78));
            statusCard.Size = new Size(contentW, S(114));
            statusCard.FillColor = cardDark;
            statusCard.BorderColor = borderDark;
            statusCard.CornerRadius = S(14);
            Controls.Add(statusCard);

            statusHeadlineLabel = new Label();
            statusHeadlineLabel.UseMnemonic = false;
            statusHeadlineLabel.Text = T("Starting service...", "Sedang menyalakan layanan...");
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
            statusDescLabel.UseMnemonic = false;
            statusDescLabel.Text = T("Please wait...", "Mohon tunggu sebentar...");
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
            googleStatusRow.SetStatus(
                T("Checking Google account...", "Memeriksa status akun Google..."),
                Color.FromArgb(245, 158, 11),
                textSecondary);
            statusCard.Controls.Add(googleStatusRow);

            toggleServiceBtn = new RoundedButton();
            toggleServiceBtn.Location = new Point(pad, S(206));
            toggleServiceBtn.Size = new Size(S(254), S(42));
            toggleServiceBtn.CornerRadius = S(10);
            toggleServiceBtn.Font = new Font("Segoe UI Semibold", 9.75F, FontStyle.Bold);
            toggleServiceBtn.Text = T("Start Service", "Aktifkan Layanan");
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
            reloadBtn.Text = T("Restart", "Muat Ulang");
            reloadBtn.Click += OnRestartEngineClick;
            Controls.Add(reloadBtn);

            RoundedCard settingsCard = new RoundedCard();
            settingsCard.Location = new Point(pad, S(262));
            settingsCard.Size = new Size(contentW, S(62));
            settingsCard.FillColor = cardDark;
            settingsCard.BorderColor = borderDark;
            settingsCard.CornerRadius = S(12);
            settingsCard.Cursor = Cursors.Hand;
            Controls.Add(settingsCard);

            autoStartTitleLabel = new Label();
            autoStartTitleLabel.UseMnemonic = false;
            autoStartTitleLabel.Text = T(
                "Start automatically with Windows",
                "Aktif otomatis saat Windows menyala");
            autoStartTitleLabel.Font = new Font("Segoe UI Semibold", 9.25F, FontStyle.Bold);
            autoStartTitleLabel.ForeColor = textPrimary;
            autoStartTitleLabel.BackColor = Color.Transparent;
            autoStartTitleLabel.Location = new Point(S(16), S(11));
            autoStartTitleLabel.Size = new Size(S(304), S(20));
            autoStartTitleLabel.Cursor = Cursors.Hand;
            settingsCard.Controls.Add(autoStartTitleLabel);

            autoStartSubLabel = new Label();
            autoStartSubLabel.UseMnemonic = false;
            autoStartSubLabel.Text = T(
                "Runs quietly in the background without popup windows",
                "Berjalan tenang di latar belakang tanpa jendela tambahan");
            autoStartSubLabel.Font = new Font("Segoe UI", 8.25F, FontStyle.Regular);
            autoStartSubLabel.ForeColor = textMuted;
            autoStartSubLabel.BackColor = Color.Transparent;
            autoStartSubLabel.Location = new Point(S(16), S(33));
            autoStartSubLabel.Size = new Size(S(304), S(18));
            autoStartSubLabel.Cursor = Cursors.Hand;
            settingsCard.Controls.Add(autoStartSubLabel);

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
            autoStartTitleLabel.Click += toggleSettingRow;
            autoStartSubLabel.Click += toggleSettingRow;

            RoundedCard updateCard = new RoundedCard();
            updateCard.Location = new Point(pad, S(336));
            updateCard.Size = new Size(contentW, S(110));
            updateCard.FillColor = cardDark;
            updateCard.BorderColor = borderDark;
            updateCard.CornerRadius = S(12);
            Controls.Add(updateCard);

            updateTitleLabel = new Label();
            updateTitleLabel.UseMnemonic = false;
            updateTitleLabel.Text = T("Automatic updates", "Pembaruan otomatis");
            updateTitleLabel.Font = new Font("Segoe UI Semibold", 9.25F, FontStyle.Bold);
            updateTitleLabel.ForeColor = textPrimary;
            updateTitleLabel.BackColor = Color.Transparent;
            updateTitleLabel.Location = new Point(S(16), S(10));
            updateTitleLabel.Size = new Size(S(304), S(20));
            updateTitleLabel.Cursor = Cursors.Hand;
            updateCard.Controls.Add(updateTitleLabel);

            updateSubLabel = new Label();
            updateSubLabel.UseMnemonic = false;
            updateSubLabel.Text = T(
                "Check and install new versions automatically",
                "Periksa dan pasang versi terbaru secara otomatis");
            updateSubLabel.Font = new Font("Segoe UI", 8.25F, FontStyle.Regular);
            updateSubLabel.ForeColor = textMuted;
            updateSubLabel.BackColor = Color.Transparent;
            updateSubLabel.Location = new Point(S(16), S(32));
            updateSubLabel.Size = new Size(S(304), S(18));
            updateSubLabel.Cursor = Cursors.Hand;
            updateCard.Controls.Add(updateSubLabel);

            autoUpdateSwitch = new ModernToggleSwitch();
            autoUpdateSwitch.Location = new Point(S(330), S(18));
            autoUpdateSwitch.Size = new Size(S(46), S(24));
            autoUpdateSwitch.Toggled += OnAutoUpdateSwitchToggled;
            updateCard.Controls.Add(autoUpdateSwitch);

            EventHandler toggleUpdateRow = delegate
            {
                if (!syncingAutoUpdate)
                {
                    SetAutoUpdateEnabled(!autoUpdateSwitch.Checked);
                }
            };
            updateTitleLabel.Click += toggleUpdateRow;
            updateSubLabel.Click += toggleUpdateRow;

            Panel updateDivider = new Panel();
            updateDivider.Location = new Point(S(16), S(58));
            updateDivider.Size = new Size(S(360), 1);
            updateDivider.BackColor = Color.FromArgb(30, 41, 66);
            updateCard.Controls.Add(updateDivider);

            updateStatusLabel = new Label();
            updateStatusLabel.UseMnemonic = false;
            updateStatusLabel.Text = T("Version ", "Versi ") + AppVersion;
            updateStatusLabel.Font = new Font("Segoe UI", 8.5F, FontStyle.Regular);
            updateStatusLabel.ForeColor = textSecondary;
            updateStatusLabel.BackColor = Color.Transparent;
            updateStatusLabel.TextAlign = ContentAlignment.MiddleLeft;
            updateStatusLabel.Location = new Point(S(16), S(68));
            updateStatusLabel.Size = new Size(S(214), S(28));
            updateCard.Controls.Add(updateStatusLabel);

            checkUpdateBtn = new RoundedButton();
            checkUpdateBtn.Location = new Point(S(236), S(67));
            checkUpdateBtn.Size = new Size(S(140), S(30));
            checkUpdateBtn.CornerRadius = S(8);
            checkUpdateBtn.Font = new Font("Segoe UI Semibold", 8.5F, FontStyle.Bold);
            checkUpdateBtn.FillColor = Color.FromArgb(26, 35, 56);
            checkUpdateBtn.HoverColor = Color.FromArgb(36, 48, 76);
            checkUpdateBtn.PressColor = Color.FromArgb(20, 27, 44);
            checkUpdateBtn.BorderColor = Color.FromArgb(45, 59, 92);
            checkUpdateBtn.TextColor = textPrimary;
            checkUpdateBtn.Text = T("Check for Updates", "Cek Pembaruan");
            checkUpdateBtn.Click += OnCheckUpdateClick;
            updateCard.Controls.Add(checkUpdateBtn);

            loginBtn = new RoundedButton();
            loginBtn.Location = new Point(pad, S(460));
            loginBtn.Size = new Size(contentW, S(38));
            loginBtn.CornerRadius = S(9);
            loginBtn.Font = new Font("Segoe UI", 9.25F, FontStyle.Regular);
            loginBtn.FillColor = Color.FromArgb(22, 30, 50);
            loginBtn.HoverColor = Color.FromArgb(32, 43, 70);
            loginBtn.PressColor = Color.FromArgb(18, 25, 42);
            loginBtn.BorderColor = borderDark;
            loginBtn.TextColor = textPrimary;
            loginBtn.Text = T("Sign in to Google", "Login Akun Google");
            loginBtn.Click += OnLoginClick;
            Controls.Add(loginBtn);

            Panel footerLine = new Panel();
            footerLine.Location = new Point(pad, S(510));
            footerLine.Size = new Size(contentW, 1);
            footerLine.BackColor = Color.FromArgb(26, 35, 56);
            Controls.Add(footerLine);

            footerHintLabel = new Label();
            footerHintLabel.UseMnemonic = false;
            footerHintLabel.Text = "v" + AppVersion + " | " + T(
                "Stays active in the background when closed",
                "Tetap aktif di latar belakang saat ditutup");
            footerHintLabel.Font = new Font("Segoe UI", 8.25F, FontStyle.Regular);
            footerHintLabel.ForeColor = textMuted;
            footerHintLabel.BackColor = Color.Transparent;
            footerHintLabel.AutoSize = false;
            footerHintLabel.TextAlign = ContentAlignment.MiddleLeft;
            footerHintLabel.Location = new Point(pad, S(518));
            footerHintLabel.Size = new Size(S(296), S(28));
            Controls.Add(footerHintLabel);

            exitBtn = new RoundedButton();
            exitBtn.Location = new Point(pad + contentW - S(86), S(518));
            exitBtn.Size = new Size(S(86), S(28));
            exitBtn.CornerRadius = S(8);
            exitBtn.Font = new Font("Segoe UI Semibold", 8.5F, FontStyle.Bold);
            exitBtn.FillColor = Color.FromArgb(34, 19, 28);
            exitBtn.HoverColor = Color.FromArgb(52, 24, 36);
            exitBtn.PressColor = Color.FromArgb(28, 15, 22);
            exitBtn.BorderColor = Color.FromArgb(92, 35, 48);
            exitBtn.TextColor = Color.FromArgb(253, 164, 175);
            exitBtn.Text = T("Quit", "Keluar");
            exitBtn.Click += OnExitClick;
            Controls.Add(exitBtn);
        }

        private void InitializeTray()
        {
            trayMenu = new ContextMenuStrip();
            trayMenu.Renderer = new DarkTrayMenuRenderer();
            trayMenu.Font = new Font("Segoe UI", 9.25F, FontStyle.Regular);
            trayMenu.Padding = new Padding(4, 6, 4, 6);

            trayStatusItem = new ToolStripMenuItem(T("Starting Antigravity...", "Menyiapkan Antigravity..."));
            trayStatusItem.Enabled = false;
            trayMenu.Items.Add(trayStatusItem);

            trayOpenItem = new ToolStripMenuItem(T("Open Antigravity for Office", "Buka Antigravity for Office"));
            trayOpenItem.Font = new Font(trayOpenItem.Font, FontStyle.Bold);
            trayOpenItem.Click += delegate { ShowControlPanel(); };
            trayMenu.Items.Add(trayOpenItem);

            trayMenu.Items.Add(new ToolStripSeparator());

            trayToggleEngineItem = new ToolStripMenuItem(T("Stop Service", "Matikan Layanan"));
            trayToggleEngineItem.Click += OnToggleEngineClick;
            trayMenu.Items.Add(trayToggleEngineItem);

            trayRestartItem = new ToolStripMenuItem(T("Restart Service", "Muat Ulang Layanan"));
            trayRestartItem.Click += OnRestartEngineClick;
            trayMenu.Items.Add(trayRestartItem);

            trayMenu.Items.Add(new ToolStripSeparator());

            trayLoginItem = new ToolStripMenuItem(T("Sign in to Google", "Login Akun Google"));
            trayLoginItem.Click += OnLoginClick;
            trayMenu.Items.Add(trayLoginItem);

            trayAutoStartItem = new ToolStripMenuItem(T("Start automatically with Windows", "Aktif otomatis saat Windows menyala"));
            trayAutoStartItem.CheckOnClick = false;
            trayAutoStartItem.Click += OnTrayAutoStartClick;
            trayMenu.Items.Add(trayAutoStartItem);

            trayAutoUpdateItem = new ToolStripMenuItem(T("Automatic updates", "Pembaruan otomatis"));
            trayAutoUpdateItem.CheckOnClick = false;
            trayAutoUpdateItem.Click += OnTrayAutoUpdateClick;
            trayMenu.Items.Add(trayAutoUpdateItem);

            trayCheckUpdateItem = new ToolStripMenuItem(T("Check for Updates", "Cek Pembaruan"));
            trayCheckUpdateItem.Click += OnTrayCheckUpdateClick;
            trayMenu.Items.Add(trayCheckUpdateItem);

            trayLangMenuItem = new ToolStripMenuItem(T("Language", "Bahasa"));
            trayLangEnItem = new ToolStripMenuItem("English");
            trayLangEnItem.Click += delegate { SetLanguage("en"); };
            trayLangIdItem = new ToolStripMenuItem("Bahasa Indonesia");
            trayLangIdItem.Click += delegate { SetLanguage("id"); };
            trayLangMenuItem.DropDownItems.Add(trayLangEnItem);
            trayLangMenuItem.DropDownItems.Add(trayLangIdItem);
            trayMenu.Items.Add(trayLangMenuItem);

            trayMenu.Items.Add(new ToolStripSeparator());

            trayExitItem = new ToolStripMenuItem(T("Quit Completely", "Keluar Sepenuhnya"));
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

        private void SetLanguage(string nextLang)
        {
            string normalized = string.Equals(nextLang, "id", StringComparison.OrdinalIgnoreCase) ? "id" : "en";
            UserPreferences.SaveLanguage(normalized);
            if (currentLang != normalized)
            {
                currentLang = normalized;
                ApplyLanguage();
            }
        }

        private void ApplyLanguage()
        {
            if (langToggle != null)
            {
                langToggle.CurrentLanguage = currentLang;
            }
            if (headerSubLabel != null)
            {
                headerSubLabel.Text = T(
                    "AI for Word, Excel, and PowerPoint",
                    "AI untuk Word, Excel, dan PowerPoint");
            }
            if (autoStartTitleLabel != null)
            {
                autoStartTitleLabel.Text = T(
                    "Start automatically with Windows",
                    "Aktif otomatis saat Windows menyala");
            }
            if (autoStartSubLabel != null)
            {
                autoStartSubLabel.Text = T(
                    "Runs quietly in the background without popup windows",
                    "Berjalan tenang di latar belakang tanpa jendela tambahan");
            }
            if (updateTitleLabel != null)
            {
                updateTitleLabel.Text = T("Automatic updates", "Pembaruan otomatis");
            }
            if (updateSubLabel != null)
            {
                updateSubLabel.Text = T(
                    "Check and install new versions automatically",
                    "Periksa dan pasang versi terbaru secara otomatis");
            }
            if (footerHintLabel != null)
            {
                footerHintLabel.Text = "v" + AppVersion + " | " + T(
                    "Stays active in the background when closed",
                    "Tetap aktif di latar belakang saat ditutup");
            }
            if (reloadBtn != null)
            {
                reloadBtn.Text = T("Restart", "Muat Ulang");
            }
            if (exitBtn != null)
            {
                exitBtn.Text = T("Quit", "Keluar");
            }
            if (trayOpenItem != null)
            {
                trayOpenItem.Text = T("Open Antigravity for Office", "Buka Antigravity for Office");
            }
            if (trayRestartItem != null)
            {
                trayRestartItem.Text = T("Restart Service", "Muat Ulang Layanan");
            }
            if (trayAutoStartItem != null)
            {
                trayAutoStartItem.Text = T("Start automatically with Windows", "Aktif otomatis saat Windows menyala");
            }
            if (trayAutoUpdateItem != null)
            {
                trayAutoUpdateItem.Text = T("Automatic updates", "Pembaruan otomatis");
            }
            if (trayCheckUpdateItem != null)
            {
                trayCheckUpdateItem.Text = T("Check for Updates", "Cek Pembaruan");
            }
            RefreshUpdateCardUi();
            if (trayLangMenuItem != null)
            {
                trayLangMenuItem.Text = T("Language", "Bahasa");
            }
            if (trayLangEnItem != null)
            {
                trayLangEnItem.Checked = currentLang == "en";
            }
            if (trayLangIdItem != null)
            {
                trayLangIdItem.Checked = currentLang == "id";
            }
            if (trayExitItem != null)
            {
                trayExitItem.Text = T("Quit Completely", "Keluar Sepenuhnya");
            }
            UpdateUiState();
        }

        public void ShowControlPanel()
        {
            if (IsDisposed)
            {
                return;
            }
            string diskLang = UserPreferences.LoadLanguage();
            if (diskLang != currentLang)
            {
                currentLang = diskLang;
                ApplyLanguage();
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
                        T(
                            "Antigravity keeps running in the taskbar corner so it stays ready for Office.",
                            "Antigravity tetap aktif di pojok kanan bawah agar siap dipakai di Office."),
                        ToolTipIcon.Info);
                }
                return;
            }
            base.OnFormClosing(e);
        }

        private string ResolveBridgeExePath()
        {
            string[] candidates = new string[]
            {
                Path.Combine(rootDir, "apps", "bridge", "AntigravityBridge.exe"),
                Path.Combine(rootDir, "apps", "bridge", "dist-sea", "AntigravityBridge.exe")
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
                Process[] seaProcs = Process.GetProcessesByName("AntigravityBridge");
                for (int i = 0; i < seaProcs.Length; i++)
                {
                    try
                    {
                        if (!seaProcs[i].HasExited)
                        {
                            return seaProcs[i].Id;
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
            lastHealthErrorKind = HealthErrorKind.None;
            lastHealthErrorDetail = null;
            string bridgeExe = ResolveBridgeExePath();
            if (bridgeExe == null && !File.Exists(bridgeEntry))
            {
                lastKnownActive = false;
                lastHealthErrorKind = HealthErrorKind.MissingFiles;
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
                if (bridgeExe != null)
                {
                    psi.FileName = bridgeExe;
                    psi.Arguments = "";
                }
                else
                {
                    psi.FileName = ResolveNodeExecutable();
                    psi.Arguments = "\"" + bridgeEntry + "\"";
                }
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
                lastHealthErrorKind = HealthErrorKind.StartFailed;
                lastHealthErrorDetail = ex.Message;
                UpdateUiState();
            }
        }

        private void StopEngine(bool byUser)
        {
            userStopped = byUser;
            lastHealthErrorKind = HealthErrorKind.None;
            lastHealthErrorDetail = null;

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

            try
            {
                Process[] seaProcs = Process.GetProcessesByName("AntigravityBridge");
                for (int i = 0; i < seaProcs.Length; i++)
                {
                    try
                    {
                        if (!seaProcs[i].HasExited)
                        {
                            seaProcs[i].Kill();
                            seaProcs[i].WaitForExit(2000);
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
                    lastHealthErrorKind = HealthErrorKind.CrashLoop;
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
                HealthErrorKind errKind = HealthErrorKind.None;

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
                                errKind = HealthErrorKind.Unhealthy;
                            }
                        }
                    }
                    catch
                    {
                        if (!userStopped && !IsEngineProcessRunning())
                        {
                            errKind = HealthErrorKind.NotRunning;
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
                            lastHealthErrorKind = errKind;
                            lastHealthErrorDetail = null;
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
            bool starting = !userStopped && !lastKnownActive && procAlive && lastHealthErrorKind == HealthErrorKind.None;

            if (userStopped && !procAlive)
            {
                statusHeadlineLabel.Text = T("Service is stopped", "Layanan sedang dimatikan");
                statusDescLabel.Text = T(
                    "Start the service to use Antigravity in Office",
                    "Aktifkan kembali untuk memakai asisten AI di Office");
                statusPill.SetAppearance(
                    T("Stopped", "Nonaktif"),
                    Color.FromArgb(30, 38, 56),
                    Color.FromArgb(56, 70, 102),
                    Color.FromArgb(148, 163, 184),
                    Color.FromArgb(203, 213, 225));
                googleStatusRow.SetStatus(
                    T("Office AI assistant paused", "Asisten AI Office dalam keadaan jeda"),
                    Color.FromArgb(100, 116, 139),
                    Color.FromArgb(148, 163, 184));

                toggleServiceBtn.Text = T("Start Service", "Aktifkan Layanan");
                toggleServiceBtn.UseGradient = true;

                trayToggleEngineItem.Text = T("Start Service", "Aktifkan Layanan");
                trayStatusItem.Text = T("○ Service Stopped", "○ Layanan Nonaktif");
                notifyIcon.Text = T("Antigravity for Office: Stopped", "Antigravity for Office: Nonaktif");
            }
            else if (lastKnownActive)
            {
                statusHeadlineLabel.Text = T("Ready to use in Office", "Siap digunakan di Office");
                statusDescLabel.Text = T(
                    "Open Word, Excel, or PowerPoint and click Antigravity",
                    "Buka Word, Excel, atau PowerPoint lalu klik Antigravity");
                statusPill.SetAppearance(
                    T("Active", "Aktif"),
                    Color.FromArgb(16, 46, 36),
                    Color.FromArgb(30, 96, 72),
                    Color.FromArgb(34, 197, 94),
                    Color.FromArgb(134, 239, 172));
                bool googleOk = lastAgyReady && googleSignedIn;
                string googleMsg;
                if (googleOk)
                {
                    googleMsg = !string.IsNullOrEmpty(googleAccountEmail)
                        ? (T("Connected: ", "Terhubung: ") + googleAccountEmail)
                        : T("Google account ready", "Akun Google siap digunakan");
                }
                else
                {
                    googleMsg = T("Not signed in with Google", "Belum login akun Google");
                }
                googleStatusRow.SetStatus(
                    googleMsg,
                    googleOk ? Color.FromArgb(34, 197, 94) : Color.FromArgb(245, 158, 11),
                    Color.FromArgb(148, 163, 184));
                loginBtn.Text = googleOk
                    ? T("Manage Google Account", "Kelola Akun Google")
                    : T("Sign in to Google", "Login Akun Google");
                trayLoginItem.Text = loginBtn.Text;

                toggleServiceBtn.Text = T("Stop Service", "Matikan Layanan");
                toggleServiceBtn.UseGradient = false;
                toggleServiceBtn.FillColor = Color.FromArgb(56, 23, 34);
                toggleServiceBtn.HoverColor = Color.FromArgb(74, 29, 44);
                toggleServiceBtn.PressColor = Color.FromArgb(44, 18, 27);
                toggleServiceBtn.BorderColor = Color.FromArgb(127, 39, 56);
                toggleServiceBtn.TextColor = Color.FromArgb(253, 164, 175);

                trayToggleEngineItem.Text = T("Stop Service", "Matikan Layanan");
                trayStatusItem.Text = T("● Active: Ready in Office", "● Aktif: Siap di Office");
                notifyIcon.Text = T("Antigravity for Office: Ready", "Antigravity for Office: Siap digunakan");
            }
            else if (starting)
            {
                statusHeadlineLabel.Text = T("Starting service...", "Sedang menyalakan layanan...");
                statusDescLabel.Text = T("Please wait...", "Mohon tunggu sebentar...");
                statusPill.SetAppearance(
                    T("Starting", "Menyiapkan"),
                    Color.FromArgb(46, 36, 18),
                    Color.FromArgb(107, 79, 32),
                    Color.FromArgb(245, 158, 11),
                    Color.FromArgb(253, 230, 138));
                googleStatusRow.SetStatus(
                    T("Preparing connection for Office...", "Menyiapkan koneksi untuk Office..."),
                    Color.FromArgb(245, 158, 11),
                    Color.FromArgb(148, 163, 184));

                toggleServiceBtn.Text = T("Stop Service", "Matikan Layanan");
                toggleServiceBtn.UseGradient = false;
                toggleServiceBtn.FillColor = Color.FromArgb(56, 23, 34);
                toggleServiceBtn.HoverColor = Color.FromArgb(74, 29, 44);
                toggleServiceBtn.PressColor = Color.FromArgb(44, 18, 27);
                toggleServiceBtn.BorderColor = Color.FromArgb(127, 39, 56);
                toggleServiceBtn.TextColor = Color.FromArgb(253, 164, 175);

                trayToggleEngineItem.Text = T("Stop Service", "Matikan Layanan");
                trayStatusItem.Text = T("◌ Starting...", "◌ Sedang Menyalakan...");
                notifyIcon.Text = T("Antigravity for Office: Starting...", "Antigravity for Office: Menyiapkan...");
            }
            else
            {
                string errText = FormatHealthError();
                statusHeadlineLabel.Text = T("Service is inactive", "Layanan belum aktif");
                statusDescLabel.Text = !string.IsNullOrEmpty(errText)
                    ? errText
                    : T(
                        "Click Start Service to begin using Antigravity in Office",
                        "Klik Aktifkan Layanan untuk mulai menggunakan di Office");
                statusPill.SetAppearance(
                    T("Inactive", "Nonaktif"),
                    Color.FromArgb(48, 24, 30),
                    Color.FromArgb(115, 42, 56),
                    Color.FromArgb(239, 68, 68),
                    Color.FromArgb(252, 165, 165));
                googleStatusRow.SetStatus(
                    T("Service stopped", "Layanan berhenti"),
                    Color.FromArgb(239, 68, 68),
                    Color.FromArgb(148, 163, 184));

                toggleServiceBtn.Text = T("Start Service", "Aktifkan Layanan");
                toggleServiceBtn.UseGradient = true;

                trayToggleEngineItem.Text = T("Start Service", "Aktifkan Layanan");
                trayStatusItem.Text = T("○ Service Inactive", "○ Layanan Belum Aktif");
                notifyIcon.Text = T("Antigravity for Office: Inactive", "Antigravity for Office: Nonaktif");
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
                    T("Unable to update auto-start setting: ", "Gagal mengubah pengaturan nyala otomatis: ") + ex.Message,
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
                    T("Antigravity service is restarting.", "Layanan Antigravity sedang dimuat ulang."),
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

        private void SyncAutoUpdateControls()
        {
            syncingAutoUpdate = true;
            try
            {
                autoUpdateSwitch.Checked = autoUpdateEnabled;
                if (trayAutoUpdateItem != null)
                {
                    trayAutoUpdateItem.Checked = autoUpdateEnabled;
                }
            }
            finally
            {
                syncingAutoUpdate = false;
            }
        }

        private void SetAutoUpdateEnabled(bool enable)
        {
            autoUpdateEnabled = enable;
            UserPreferences.SaveAutoUpdate(enable);
            SyncAutoUpdateControls();
            if (autoUpdateTimer != null)
            {
                autoUpdateTimer.Stop();
                if (enable)
                {
                    autoUpdateTimer.Interval = 3000;
                    autoUpdateTimer.Start();
                }
            }
        }

        private void OnAutoUpdateSwitchToggled(object sender, EventArgs e)
        {
            if (syncingAutoUpdate)
            {
                return;
            }
            SetAutoUpdateEnabled(autoUpdateSwitch.Checked);
        }

        private void OnTrayAutoUpdateClick(object sender, EventArgs e)
        {
            SetAutoUpdateEnabled(!autoUpdateEnabled);
        }

        private void OnTrayCheckUpdateClick(object sender, EventArgs e)
        {
            ShowControlPanel();
            OnCheckUpdateClick(sender, e);
        }

        private void OnAutoUpdateTimerTick(object sender, EventArgs e)
        {
            if (autoUpdateTimer != null)
            {
                // Run subsequent background checks every 6 hours
                autoUpdateTimer.Interval = 6 * 60 * 60 * 1000;
            }
            if (autoUpdateEnabled && !updateBusy && !isExiting)
            {
                CheckForUpdatesAsync(true);
            }
        }

        private void OnCheckUpdateClick(object sender, EventArgs e)
        {
            if (updateBusy)
            {
                return;
            }
            if (updateIsAvailable && !string.IsNullOrEmpty(pendingUpdateExeUrl))
            {
                DownloadAndInstallUpdateAsync(false);
                return;
            }
            CheckForUpdatesAsync(false);
        }

        private void RefreshUpdateCardUi()
        {
            if (IsDisposed || updateStatusLabel == null || checkUpdateBtn == null)
            {
                return;
            }

            checkUpdateBtn.Enabled = !updateBusy;
            if (trayCheckUpdateItem != null)
            {
                trayCheckUpdateItem.Enabled = !updateBusy;
            }

            if (updateBusy)
            {
                updateStatusLabel.ForeColor = Color.FromArgb(253, 230, 138);
                updateStatusLabel.Text = !string.IsNullOrEmpty(updateProgressText)
                    ? updateProgressText
                    : T("Checking...", "Memeriksa...");
                checkUpdateBtn.UseGradient = false;
                checkUpdateBtn.FillColor = Color.FromArgb(26, 35, 56);
                checkUpdateBtn.BorderColor = Color.FromArgb(45, 59, 92);
                checkUpdateBtn.TextColor = Color.FromArgb(148, 163, 184);
                checkUpdateBtn.Text = T("Checking...", "Memeriksa...");
                return;
            }

            if (!string.IsNullOrEmpty(updateErrorText))
            {
                updateStatusLabel.ForeColor = Color.FromArgb(252, 165, 165);
                updateStatusLabel.Text = updateErrorText;
                checkUpdateBtn.UseGradient = false;
                checkUpdateBtn.FillColor = Color.FromArgb(26, 35, 56);
                checkUpdateBtn.HoverColor = Color.FromArgb(36, 48, 76);
                checkUpdateBtn.PressColor = Color.FromArgb(20, 27, 44);
                checkUpdateBtn.BorderColor = Color.FromArgb(45, 59, 92);
                checkUpdateBtn.TextColor = Color.FromArgb(241, 245, 249);
                checkUpdateBtn.Text = T("Retry", "Coba Lagi");
                return;
            }

            if (updateIsAvailable && !string.IsNullOrEmpty(pendingUpdateVersion))
            {
                updateStatusLabel.ForeColor = Color.FromArgb(134, 239, 172);
                updateStatusLabel.Text = T("Update available: v", "Tersedia versi v") + pendingUpdateVersion;
                checkUpdateBtn.UseGradient = true;
                checkUpdateBtn.TextColor = Color.White;
                checkUpdateBtn.Text = T("Install v", "Pasang v") + pendingUpdateVersion;
                if (trayCheckUpdateItem != null)
                {
                    trayCheckUpdateItem.Text = T("Install Update v", "Pasang Pembaruan v") + pendingUpdateVersion;
                }
                return;
            }

            updateStatusLabel.ForeColor = Color.FromArgb(148, 163, 184);
            updateStatusLabel.Text = updateCheckedOnce
                ? T("Up to date (v", "Sudah terbaru (v") + AppVersion + ")"
                : T("Version ", "Versi ") + AppVersion;
            checkUpdateBtn.UseGradient = false;
            checkUpdateBtn.FillColor = Color.FromArgb(26, 35, 56);
            checkUpdateBtn.HoverColor = Color.FromArgb(36, 48, 76);
            checkUpdateBtn.PressColor = Color.FromArgb(20, 27, 44);
            checkUpdateBtn.BorderColor = Color.FromArgb(45, 59, 92);
            checkUpdateBtn.TextColor = Color.FromArgb(241, 245, 249);
            checkUpdateBtn.Text = T("Check for Updates", "Cek Pembaruan");
            if (trayCheckUpdateItem != null)
            {
                trayCheckUpdateItem.Text = T("Check for Updates", "Cek Pembaruan");
            }
        }

        private static int CompareSemVer(string candidateRaw, string currentRaw)
        {
            int[] a = ParseSemVerParts(candidateRaw);
            int[] b = ParseSemVerParts(currentRaw);
            for (int i = 0; i < 3; i++)
            {
                if (a[i] != b[i])
                {
                    return a[i].CompareTo(b[i]);
                }
            }
            return 0;
        }

        private static int[] ParseSemVerParts(string raw)
        {
            int[] parts = new int[] { 0, 0, 0 };
            if (string.IsNullOrEmpty(raw))
            {
                return parts;
            }
            string clean = raw.Trim();
            if (clean.StartsWith("v", StringComparison.OrdinalIgnoreCase))
            {
                clean = clean.Substring(1);
            }
            int dashIdx = clean.IndexOf('-');
            if (dashIdx >= 0)
            {
                clean = clean.Substring(0, dashIdx);
            }
            string[] split = clean.Split('.');
            for (int i = 0; i < 3 && i < split.Length; i++)
            {
                int val;
                if (int.TryParse(split[i], out val))
                {
                    parts[i] = val;
                }
            }
            return parts;
        }

        private static bool IsOfficeProcessRunning()
        {
            string[] names = new string[] { "WINWORD", "EXCEL", "POWERPNT" };
            for (int i = 0; i < names.Length; i++)
            {
                try
                {
                    if (Process.GetProcessesByName(names[i]).Length > 0)
                    {
                        return true;
                    }
                }
                catch
                {
                }
            }
            return false;
        }

        private void CheckForUpdatesAsync(bool isBackgroundAuto)
        {
            if (updateBusy)
            {
                return;
            }
            updateBusy = true;
            updateErrorText = null;
            updateProgressText = isBackgroundAuto
                ? T("Checking...", "Memeriksa...")
                : T("Checking for updates...", "Memeriksa pembaruan...");
            if (!isBackgroundAuto)
            {
                RefreshUpdateCardUi();
            }

            ThreadPool.QueueUserWorkItem(delegate
            {
                string nextVer = null;
                string exeUrl = null;
                string shaUrl = null;
                bool checkOk = false;
                string errText = null;

                try
                {
                    ServicePointManager.SecurityProtocol = (SecurityProtocolType)3072;
                    HttpWebRequest req = (HttpWebRequest)WebRequest.Create(ReleasesLatestApiUrl);
                    req.Method = "GET";
                    req.UserAgent = "AntigravityForOffice/" + AppVersion;
                    req.Accept = "application/vnd.github+json";
                    req.Timeout = 10000;

                    using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                    using (Stream stream = resp.GetResponseStream())
                    using (StreamReader reader = new StreamReader(stream, Encoding.UTF8))
                    {
                        string rawJson = reader.ReadToEnd();
                        JavaScriptSerializer ser = new JavaScriptSerializer();
                        Dictionary<string, object> releaseObj = ser.Deserialize<Dictionary<string, object>>(rawJson);
                        if (releaseObj != null)
                        {
                            object tagObj;
                            string tagName = releaseObj.TryGetValue("tag_name", out tagObj) && tagObj != null
                                ? tagObj.ToString().Trim()
                                : "";
                            nextVer = tagName.StartsWith("v", StringComparison.OrdinalIgnoreCase)
                                ? tagName.Substring(1)
                                : tagName;

                            object assetsObj;
                            if (releaseObj.TryGetValue("assets", out assetsObj) && assetsObj is ArrayList)
                            {
                                ArrayList assets = (ArrayList)assetsObj;
                                for (int i = 0; i < assets.Count; i++)
                                {
                                    Dictionary<string, object> asset = assets[i] as Dictionary<string, object>;
                                    if (asset == null) continue;
                                    object nameObj;
                                    object dlObj;
                                    string name = asset.TryGetValue("name", out nameObj) && nameObj != null ? nameObj.ToString() : "";
                                    string dl = asset.TryGetValue("browser_download_url", out dlObj) && dlObj != null ? dlObj.ToString() : "";
                                    if (name.StartsWith("AntigravityOfficeSetup-", StringComparison.OrdinalIgnoreCase) &&
                                        name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                                    {
                                        exeUrl = dl;
                                    }
                                    else if (string.Equals(name, "SHA256SUMS.txt", StringComparison.OrdinalIgnoreCase))
                                    {
                                        shaUrl = dl;
                                    }
                                }
                            }
                            checkOk = !string.IsNullOrEmpty(nextVer);
                        }
                    }
                }
                catch
                {
                    errText = T("Could not check updates", "Gagal cek pembaruan");
                }

                if (isExiting || IsDisposed || !IsHandleCreated)
                {
                    updateBusy = false;
                    return;
                }

                try
                {
                    BeginInvoke(new MethodInvoker(delegate
                    {
                        updateBusy = false;
                        updateProgressText = null;

                        if (!checkOk)
                        {
                            if (!isBackgroundAuto)
                            {
                                updateErrorText = errText ?? T("Could not check updates", "Gagal cek pembaruan");
                            }
                            RefreshUpdateCardUi();
                            return;
                        }

                        updateCheckedOnce = true;
                        updateErrorText = null;
                        if (CompareSemVer(nextVer, AppVersion) > 0 && !string.IsNullOrEmpty(exeUrl))
                        {
                            updateIsAvailable = true;
                            pendingUpdateVersion = nextVer;
                            pendingUpdateExeUrl = exeUrl;
                            pendingUpdateShaUrl = shaUrl;
                            RefreshUpdateCardUi();

                            if (isBackgroundAuto && autoUpdateEnabled)
                            {
                                if (!IsOfficeProcessRunning())
                                {
                                    DownloadAndInstallUpdateAsync(true);
                                }
                                else if (notifyIcon != null)
                                {
                                    notifyIcon.ShowBalloonTip(
                                        4000,
                                        "Antigravity for Office",
                                        T(
                                            "Version v" + nextVer + " is ready. Close Office to install updates.",
                                            "Versi v" + nextVer + " tersedia. Tutup Office untuk memasang."),
                                        ToolTipIcon.Info);
                                }
                            }
                        }
                        else
                        {
                            updateIsAvailable = false;
                            pendingUpdateVersion = null;
                            pendingUpdateExeUrl = null;
                            pendingUpdateShaUrl = null;
                            RefreshUpdateCardUi();
                        }
                    }));
                }
                catch
                {
                    updateBusy = false;
                }
            });
        }

        private void DownloadAndInstallUpdateAsync(bool silentAuto)
        {
            if (updateBusy || string.IsNullOrEmpty(pendingUpdateExeUrl))
            {
                return;
            }
            string targetExeUrl = pendingUpdateExeUrl;
            string targetShaUrl = pendingUpdateShaUrl;
            string targetVer = pendingUpdateVersion ?? "latest";

            updateBusy = true;
            updateErrorText = null;
            updateProgressText = T("Downloading v", "Mengunduh v") + targetVer + "...";
            RefreshUpdateCardUi();

            ThreadPool.QueueUserWorkItem(delegate
            {
                string tempDir = Path.Combine(Path.GetTempPath(), "AntigravityOfficeUpdate");
                string localExe = Path.Combine(tempDir, "AntigravityOfficeSetup-" + targetVer + ".exe");
                string errMsg = null;

                try
                {
                    Directory.CreateDirectory(tempDir);
                    ServicePointManager.SecurityProtocol = (SecurityProtocolType)3072;
                    using (WebClient wc = new WebClient())
                    {
                        wc.Headers.Add("User-Agent", "AntigravityForOffice/" + AppVersion);
                        wc.DownloadFile(targetExeUrl, localExe);

                        if (!string.IsNullOrEmpty(targetShaUrl))
                        {
                            string sums = wc.DownloadString(targetShaUrl);
                            string expectedHash = null;
                            string[] lines = sums.Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                            string expectedName = Path.GetFileName(localExe);
                            for (int i = 0; i < lines.Length; i++)
                            {
                                string line = lines[i].Trim();
                                if (line.IndexOf(expectedName, StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    string[] tokens = line.Split(new char[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
                                    if (tokens.Length > 0 && tokens[0].Length == 64)
                                    {
                                        expectedHash = tokens[0].ToLowerInvariant();
                                        break;
                                    }
                                }
                            }
                            if (!string.IsNullOrEmpty(expectedHash))
                            {
                                string actualHash;
                                using (FileStream fs = File.OpenRead(localExe))
                                using (SHA256 sha = SHA256.Create())
                                {
                                    byte[] bytes = sha.ComputeHash(fs);
                                    actualHash = BitConverter.ToString(bytes).Replace("-", "").ToLowerInvariant();
                                }
                                if (!string.Equals(actualHash, expectedHash, StringComparison.OrdinalIgnoreCase))
                                {
                                    throw new InvalidOperationException("SHA-256 verification failed.");
                                }
                            }
                        }
                    }
                }
                catch
                {
                    errMsg = T("Update download failed", "Gagal mengunduh pembaruan");
                    try { if (File.Exists(localExe)) File.Delete(localExe); } catch { }
                }

                if (isExiting || IsDisposed || !IsHandleCreated)
                {
                    updateBusy = false;
                    return;
                }

                try
                {
                    BeginInvoke(new MethodInvoker(delegate
                    {
                        updateBusy = false;
                        updateProgressText = null;
                        if (!string.IsNullOrEmpty(errMsg))
                        {
                            if (!silentAuto)
                            {
                                updateErrorText = errMsg;
                            }
                            RefreshUpdateCardUi();
                            return;
                        }

                        try
                        {
                            ProcessStartInfo psi = new ProcessStartInfo();
                            psi.FileName = localExe;
                            psi.Arguments = silentAuto ? "--auto-update" : "";
                            psi.UseShellExecute = true;
                            Process.Start(psi);
                            OnExitClick(this, EventArgs.Empty);
                        }
                        catch
                        {
                            updateErrorText = T("Could not start installer", "Gagal membuka installer");
                            RefreshUpdateCardUi();
                        }
                    }));
                }
                catch
                {
                    updateBusy = false;
                }
            });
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
                currentLang,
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
            if (autoUpdateTimer != null)
            {
                autoUpdateTimer.Stop();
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
