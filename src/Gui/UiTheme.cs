using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Text;
using System.Windows.Forms;

namespace PPTUOS
{
    /// <summary>
    /// 界面统一主题：瑞士国际主义（Swiss / International Typographic Style）。
    /// 纸白底、墨黑字、唯一信号红；零圆角、零阴影、零渐变，用栏线与字号建立层级。
    /// </summary>
    internal static class UiTheme
    {
        // ---------------- 基础色 ----------------
        public static readonly Color Paper = Color.FromArgb(0xFF, 0xFF, 0xFF);
        public static readonly Color Ink = Color.FromArgb(0x0A, 0x0A, 0x0A);
        public static readonly Color Signal = Color.FromArgb(0xE0, 0x00, 0x00);
        public static readonly Color Gray = Color.FromArgb(0x75, 0x75, 0x75);
        public static readonly Color Wash = Color.FromArgb(0xFA, 0xFA, 0xFA);
        public static readonly Color Line = Color.FromArgb(0xE6, 0xE6, 0xE6);
        public static readonly Color LineStrong = Color.FromArgb(0xCF, 0xCF, 0xCF);

        // 兼容旧字段名
        public static readonly Color NightDeep = Color.FromArgb(0x00, 0x00, 0x00);
        public static readonly Color Night = Color.FromArgb(0x0A, 0x0A, 0x0A);
        public static readonly Color NightSteel = Color.FromArgb(0x17, 0x17, 0x17);
        public static readonly Color MoonSteel = Color.FromArgb(0x2A, 0x2A, 0x2A);
        public static readonly Color Moonlight = Color.FromArgb(0x8A, 0x8A, 0x8A);
        public static readonly Color Champagne = Signal;

        public static readonly Color WindowBg = Paper;
        public static readonly Color Card = Paper;
        public static readonly Color CardTop = Paper;
        public static readonly Color CardBottom = Paper;
        public static readonly Color FrameBed = Paper;
        public static readonly Color PanelWhite = Color.FromArgb(0xFA, 0xFA, 0xFA);
        public static readonly Color GlassRaised = Color.FromArgb(0xF4, 0xF4, 0xF4);
        public static readonly Color Border = LineStrong;
        public static readonly Color BorderStrong = Color.FromArgb(0xA8, 0xA8, 0xA8);
        public static readonly Color TextMain = Ink;
        public static readonly Color TextMuted = Gray;
        public static readonly Color MutedLight = Color.FromArgb(0x9A, 0x9A, 0x9A);
        public static readonly Color DisabledText = Color.FromArgb(0xBB, 0xBB, 0xBB);
        public static readonly Color Hover = Color.FromArgb(0xF3, 0xF3, 0xF3);
        public static readonly Color Pressed = Color.FromArgb(0xEA, 0xEA, 0xEA);
        public static readonly Color SecondaryBg = Paper;
        public static readonly Color LogBg = Color.FromArgb(0xFC, 0xFC, 0xFC);
        public static readonly Color ListAlt = Color.FromArgb(0xFA, 0xFA, 0xFA);
        public static readonly Color HairLine = Line;
        public static readonly Color WarnBg = Color.FromArgb(0xFF, 0xF8, 0xF7);
        public static readonly Color WarnBorder = Signal;
        public static readonly Color WarnFg = Color.FromArgb(0x3A, 0x0A, 0x0A);

        // ---------------- 强调色：信号红 ----------------
        public static readonly Color Accent = Signal;
        public static readonly Color AccentHover = Color.FromArgb(0xC4, 0x00, 0x00);
        public static readonly Color AccentPressed = Color.FromArgb(0xA5, 0x00, 0x00);
        public static readonly Color AccentSoft = Color.FromArgb(0xFC, 0xED, 0xED);

        public static readonly Color Green = Ink;
        public static readonly Color GreenHover = Color.FromArgb(0x2A, 0x2A, 0x2A);
        public static readonly Color Red = Signal;
        public static readonly Color Amber = Color.FromArgb(0x8A, 0x8A, 0x8A);
        public static readonly Color Success = Ink;

        // ---------------- 字体 ----------------
        public static readonly string FamilyName;
        public static readonly Font Body;
        public static readonly Font BodyBold;
        public static readonly Font Small;
        public static readonly Font SmallBold;
        public static readonly Font Micro;
        public static readonly Font Section;
        public static readonly Font Title;
        public static readonly Font Subtitle;
        public static readonly Font Display;
        public static readonly Font Huge;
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
            Small = new Font(FamilyName, 8.25F, FontStyle.Regular, GraphicsUnit.Point);
            SmallBold = new Font(FamilyName, 8.25F, FontStyle.Bold, GraphicsUnit.Point);
            Micro = new Font(FamilyName, 7.5F, FontStyle.Bold, GraphicsUnit.Point);
            Section = new Font(FamilyName, 10F, FontStyle.Bold, GraphicsUnit.Point);
            Title = new Font(FamilyName, 19F, FontStyle.Bold, GraphicsUnit.Point);
            Subtitle = new Font(FamilyName, 9.5F, FontStyle.Regular, GraphicsUnit.Point);
            Display = new Font(FamilyName, 25F, FontStyle.Bold, GraphicsUnit.Point);
            Huge = new Font(FamilyName, 30F, FontStyle.Bold, GraphicsUnit.Point);
            ButtonFont = new Font(FamilyName, 9F, FontStyle.Regular, GraphicsUnit.Point);

            string mono = PickFamily(installed, "Consolas", "Courier New", "Segoe UI");
            if (string.IsNullOrEmpty(mono)) mono = FamilyName;
            Mono = new Font(mono, 8.75F, FontStyle.Regular, GraphicsUnit.Point);

            IconFamily = PickFamily(installed, "Segoe MDL2 Assets", "Segoe Fluent Icons");
            IconFont = new Font(string.IsNullOrEmpty(IconFamily) ? FamilyName : IconFamily, 10F, FontStyle.Regular, GraphicsUnit.Point);
        }

        public static Color Blend(Color from, Color to, double amount)
        {
            if (amount < 0) amount = 0;
            if (amount > 1) amount = 1;
            int r = (int)Math.Round(from.R + (to.R - from.R) * amount);
            int g = (int)Math.Round(from.G + (to.G - from.G) * amount);
            int b = (int)Math.Round(from.B + (to.B - from.B) * amount);
            return Color.FromArgb(r, g, b);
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
            public const string Arrow = "\uE72A";
        }

        public static bool HasIconFont
        {
            get { return !string.IsNullOrEmpty(IconFamily); }
        }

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
                using (Microsoft.Win32.RegistryKey key = Microsoft.Win32.Registry.ClassesRoot.OpenSubKey(progId))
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
