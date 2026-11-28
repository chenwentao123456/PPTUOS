using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Text;
using System.Windows.Forms;
using Microsoft.Win32;

namespace PPTUOS
{
    /// <summary>
    /// 界面统一主题（Fluent Design / Windows 11 风格）：配色、字体与常用控件工厂。
    /// 浅灰中性底 + 纯白圆角卡片 + 系统强调色，正文 Microsoft YaHei UI 9.5pt。
    /// </summary>
    internal static class UiTheme
    {
        // ---------------- 中性色（Fluent 浅色主题） ----------------
        public static readonly Color WindowBg = Color.FromArgb(0xF3, 0xF3, 0xF3);
        public static readonly Color Card = Color.FromArgb(0xFF, 0xFF, 0xFF);
        public static readonly Color PanelWhite = Color.FromArgb(0xFF, 0xFF, 0xFF);
        public static readonly Color Border = Color.FromArgb(0xE5, 0xE5, 0xE5);
        public static readonly Color BorderStrong = Color.FromArgb(0xD4, 0xD4, 0xD4);
        public static readonly Color TextMain = Color.FromArgb(0x1A, 0x1A, 0x1A);
        public static readonly Color TextMuted = Color.FromArgb(0x5F, 0x5F, 0x5F);
        public static readonly Color MutedLight = Color.FromArgb(0x8A, 0x8A, 0x8A);
        public static readonly Color DisabledText = Color.FromArgb(0xA0, 0xA0, 0xA0);
        public static readonly Color Hover = Color.FromArgb(0xF5, 0xF5, 0xF5);
        public static readonly Color Pressed = Color.FromArgb(0xEB, 0xEB, 0xEB);
        public static readonly Color SecondaryBg = Color.FromArgb(0xFD, 0xFD, 0xFD);
        public static readonly Color LogBg = Color.FromArgb(0xFA, 0xFA, 0xFA);
        public static readonly Color ListAlt = Color.FromArgb(0xFA, 0xFA, 0xFA);
        public static readonly Color HairLine = Color.FromArgb(0xF0, 0xF0, 0xF0);
        public static readonly Color WarnBg = Color.FromArgb(0xFF, 0xF4, 0xCE);
        public static readonly Color WarnBorder = Color.FromArgb(0xF0, 0xD5, 0x8C);
        public static readonly Color WarnFg = Color.FromArgb(0x8A, 0x61, 0x00);

        // ---------------- 强调色（系统强调色，兜底 #0067C0） ----------------
        public static readonly Color Accent;
        public static readonly Color AccentHover;
        public static readonly Color AccentPressed;
        public static readonly Color AccentSoft;

        // 兼容旧字段名（主按钮改为系统强调色）
        public static readonly Color Green;
        public static readonly Color GreenHover;
        public static readonly Color Red = Color.FromArgb(0xC4, 0x2B, 0x1C);
        public static readonly Color Amber = Color.FromArgb(0x9D, 0x5D, 0x00);
        public static readonly Color Success = Color.FromArgb(0x0F, 0x7B, 0x0F);

        // ---------------- 字体（Microsoft YaHei UI） ----------------
        public static readonly string FamilyName;
        public static readonly Font Body;
        public static readonly Font BodyBold;
        public static readonly Font Small;
        public static readonly Font SmallBold;
        public static readonly Font Section;
        public static readonly Font Title;
        public static readonly Font Subtitle;
        public static readonly Font Mono;
        public static readonly Font ButtonFont;
        public static readonly Font IconFont;
        public static readonly string IconFamily;

        static UiTheme()
        {
            List<string> installed = GetInstalledFamilies();
            FamilyName = PickFamily(installed, "Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI", "SimSun");
            if (string.IsNullOrEmpty(FamilyName)) FamilyName = SystemFonts.MessageBoxFont.FontFamily.Name;

            Body = new Font(FamilyName, 9.5F, FontStyle.Regular, GraphicsUnit.Point);
            BodyBold = new Font(FamilyName, 9.5F, FontStyle.Bold, GraphicsUnit.Point);
            Small = new Font(FamilyName, 8.5F, FontStyle.Regular, GraphicsUnit.Point);
            SmallBold = new Font(FamilyName, 8.5F, FontStyle.Bold, GraphicsUnit.Point);
            Section = new Font(FamilyName, 10F, FontStyle.Bold, GraphicsUnit.Point);
            Title = new Font(FamilyName, 15F, FontStyle.Bold, GraphicsUnit.Point);
            Subtitle = new Font(FamilyName, 9.5F, FontStyle.Regular, GraphicsUnit.Point);
            ButtonFont = new Font(FamilyName, 9F, FontStyle.Regular, GraphicsUnit.Point);

            string mono = PickFamily(installed, "Consolas", "Courier New", "Segoe UI");
            if (string.IsNullOrEmpty(mono)) mono = FamilyName;
            Mono = new Font(mono, 9F, FontStyle.Regular, GraphicsUnit.Point);

            IconFamily = PickFamily(installed, "Segoe MDL2 Assets", "Segoe Fluent Icons");
            IconFont = new Font(string.IsNullOrEmpty(IconFamily) ? FamilyName : IconFamily, 10F, FontStyle.Regular, GraphicsUnit.Point);

            Color accent = ReadSystemAccent();
            Accent = accent;
            AccentHover = Blend(accent, Color.White, 0.16);
            AccentPressed = Blend(accent, Color.Black, 0.16);
            AccentSoft = Blend(accent, Color.White, 0.88);
            Green = Accent;
            GreenHover = AccentHover;
        }

        // ---------------- 颜色工具 ----------------
        public static Color Blend(Color from, Color to, double amount)
        {
            if (amount < 0) amount = 0;
            if (amount > 1) amount = 1;
            int r = (int)Math.Round(from.R + (to.R - from.R) * amount);
            int g = (int)Math.Round(from.G + (to.G - from.G) * amount);
            int b = (int)Math.Round(from.B + (to.B - from.B) * amount);
            return Color.FromArgb(r, g, b);
        }

        /// <summary>读取当前用户的系统强调色；读取失败时用 Fluent 默认蓝 #0067C0。</summary>
        private static Color ReadSystemAccent()
        {
            Color fallback = Color.FromArgb(0x00, 0x67, 0xC0);
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\DWM"))
                {
                    if (key != null)
                    {
                        object value = key.GetValue("ColorizationColor");
                        if (value is int)
                        {
                            int argb = (int)value;
                            int r = (argb >> 16) & 0xFF;
                            int g = (argb >> 8) & 0xFF;
                            int b = argb & 0xFF;
                            int spread = Math.Abs(r - g) + Math.Abs(g - b) + Math.Abs(r - b);
                            if (spread >= 24 && (r + g + b) > 60) return Color.FromArgb(255, r, g, b);
                        }
                    }
                }
            }
            catch (Exception) { }
            return fallback;
        }

        private static List<string> GetInstalledFamilies()
        {
            List<string> names = new List<string>();
            try
            {
                using (InstalledFontCollection col = new InstalledFontCollection())
                {
                    foreach (FontFamily f in col.Families)
                    {
                        try { names.Add(f.Name); }
                        catch (Exception) { }
                    }
                }
            }
            catch (Exception) { }
            return names;
        }

        private static string PickFamily(List<string> installed, params string[] candidates)
        {
            foreach (string c in candidates)
            {
                foreach (string n in installed)
                {
                    if (string.Equals(n, c, StringComparison.OrdinalIgnoreCase)) return c;
                }
            }
            return null;
        }

        // ---------------- 常用控件字库图标（Segoe MDL2 Assets） ----------------
        public static class Glyph
        {
            public const string Add = "\uE710";
            public const string Folder = "\uE8B7";
            public const string Remove = "\uE74D";
            public const string Clear = "\uE894";
            public const string Play = "\uE768";
            public const string Cancel = "\uE711";
            public const string Edit = "\uE70F";
            public const string Help = "\uE897";
            public const string Info = "\uE946";
            public const string Import = "\uE8B5";
            public const string Warning = "\uE7BA";
            public const string Copy = "\uE8C8";
            public const string Save = "\uE74E";
            public const string Open = "\uE8E5";
            public const string Check = "\uE73E";
            public const string Switch = "\uE8AB";
        }

        public static bool HasIconFont
        {
            get { return !string.IsNullOrEmpty(IconFamily); }
        }

        // ---------------- 控件工厂 ----------------
        public static GroupBox MakeGroup(string text)
        {
            FluentCard g = new FluentCard();
            g.Text = text;
            return g;
        }

        public static Button PrimaryButton(string text, int width, int height)
        {
            FluentButton b = new FluentButton();
            b.Text = text;
            b.ButtonStyle = FluentButtonStyle.Primary;
            b.Size = new Size(width, height);
            return b;
        }

        public static Button PrimaryButton(string text, string glyph, int width, int height)
        {
            Button b = PrimaryButton(text, width, height);
            FluentButton fb = b as FluentButton;
            if (fb != null) fb.Glyph = glyph;
            return b;
        }

        public static Button SecondaryButton(string text, int width, int height)
        {
            FluentButton b = new FluentButton();
            b.Text = text;
            b.ButtonStyle = FluentButtonStyle.Secondary;
            b.Size = new Size(width, height);
            return b;
        }

        public static Button SecondaryButton(string text, string glyph, int width, int height)
        {
            Button b = SecondaryButton(text, width, height);
            FluentButton fb = b as FluentButton;
            if (fb != null) fb.Glyph = glyph;
            return b;
        }

        public static Button OutlineAccentButton(string text, int width, int height)
        {
            FluentButton b = new FluentButton();
            b.Text = text;
            b.ButtonStyle = FluentButtonStyle.Secondary;
            b.ForeColor = Accent;
            b.Size = new Size(width, height);
            return b;
        }

        public static Label MakeLabel(string text, Font font, Color fore)
        {
            Label l = new Label();
            l.Text = text;
            l.Font = font;
            l.ForeColor = fore;
            l.AutoSize = true;
            l.BackColor = Color.Transparent;
            return l;
        }

        public static Label MakeWrapLabel(string text, Font font, Color fore, int height)
        {
            Label l = new Label();
            l.Text = text;
            l.Font = font;
            l.ForeColor = fore;
            l.AutoSize = false;
            l.Height = height;
            l.Dock = DockStyle.Top;
            l.BackColor = Color.Transparent;
            return l;
        }

        public static void StyleDialog(Form f)
        {
            f.Font = Body;
            f.BackColor = WindowBg;
            f.ForeColor = TextMain;
            f.StartPosition = FormStartPosition.CenterParent;
            f.ShowInTaskbar = false;
            f.MinimizeBox = false;
            f.MaximizeBox = false;
            f.FormBorderStyle = FormBorderStyle.FixedDialog;
        }
    }

    /// <summary>简单的 Office 自动化能力探测（只查注册表，不做任何启动尝试）。</summary>
    internal static class OfficeDetector
    {
        /// <summary>返回可用的自动化宿主名称；都不可用时返回 null。</summary>
        public static string Detect()
        {
            if (KeyExists("PowerPoint.Application")) return "PowerPoint";
            foreach (string id in new string[] { "KWPP.Application", "WPP.Application", "Kingsoft.Presentation" })
            {
                if (KeyExists(id)) return "WPS 演示";
            }
            return null;
        }

        private static bool KeyExists(string progId)
        {
            try
            {
                using (RegistryKey key = Registry.ClassesRoot.OpenSubKey(progId))
                {
                    return key != null;
                }
            }
            catch (Exception)
            {
                return false;
            }
        }
    }
}
