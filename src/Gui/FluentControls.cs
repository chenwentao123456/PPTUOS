using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PPTUOS
{
    // =====================================================================
    //  绘制工具：全部直角、纯色、细线
    // =====================================================================
    internal static class FluentDraw
    {
        public static GraphicsPath RoundedPath(Rectangle rect, int radius)
        {
            GraphicsPath path = new GraphicsPath();
            if (rect.Width <= 0 || rect.Height <= 0)
            {
                path.AddRectangle(new Rectangle(rect.X, rect.Y, Math.Max(1, rect.Width), Math.Max(1, rect.Height)));
                return path;
            }
            path.AddRectangle(rect);
            return path;
        }

        public static void FillRound(Graphics g, Color color, Rectangle rect, int radius)
        {
            using (SolidBrush brush = new SolidBrush(color))
            {
                g.FillRectangle(brush, rect);
            }
        }

        public static void DrawRound(Graphics g, Color color, Rectangle rect, int radius, float width)
        {
            using (Pen pen = new Pen(color, width))
            {
                g.DrawRectangle(pen, rect);
            }
        }

        public static void DrawHLine(Graphics g, Color color, int x1, int x2, int y)
        {
            if (x2 <= x1) return;
            using (Pen pen = new Pen(color, 1f))
            {
                g.DrawLine(pen, x1, y, x2, y);
            }
        }

        /// <summary>按字距逐字绘制，用于英文小标签。</summary>
        public static void DrawSpacedText(Graphics g, string text, Font font, Rectangle bounds, Color color, float spacing)
        {
            if (string.IsNullOrEmpty(text)) return;
            float x = bounds.Left;
            TextFormatFlags flags = TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix;
            foreach (char ch in text)
            {
                string s = ch.ToString();
                Size size = TextRenderer.MeasureText(g, s, font, new Size(int.MaxValue, bounds.Height), flags);
                if (x + size.Width > bounds.Right) break;
                TextRenderer.DrawText(g, s, font, new Point((int)Math.Round(x), bounds.Top), color, flags);
                x += size.Width + spacing;
            }
        }

        public static Color Surface(Control control)
        {
            if (control == null) return UiTheme.WindowBg;
            Control p = control;
            while (p != null)
            {
                if (p is SwissSidebar) return UiTheme.Night;
                if (p is FluentBanner) return UiTheme.WarnBg;
                if (p is FluentFrame) return UiTheme.Paper;
                if (p is FluentCard) return UiTheme.Paper;
                if (p is GlassRoot || p is GlassScenePanel || p is GlassNavBar) return UiTheme.WindowBg;
                if (p.BackColor.A == 255 && p is Panel && p != control) return p.BackColor;
                p = p.Parent;
            }
            if (control.BackColor.A == 255) return control.BackColor;
            return UiTheme.WindowBg;
        }

        public static void DrawGlyph(Graphics g, string glyph, Rectangle bounds, Color color)
        {
            if (string.IsNullOrEmpty(glyph)) return;
            if (UiTheme.HasIconFont)
            {
                TextRenderer.DrawText(g, glyph, UiTheme.IconFont, bounds, color,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            }
        }
    }

    // =====================================================================
    //  滚动条使用系统浅色主题
    // =====================================================================
    internal static class NativeTheme
    {
        [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)]
        private static extern int SetWindowTheme(IntPtr hWnd, string subAppName, string subIdList);

        public static void ApplyDarkScrollbar(Control control)
        {
            if (control == null || !control.IsHandleCreated) return;
            try { SetWindowTheme(control.Handle, "Explorer", null); }
            catch (Exception) { }
        }
    }

    // =====================================================================
    //  窗口：浅色边框，不启用圆角 / 深色模式
    // =====================================================================
    internal static class FluentDwm
    {
        private const int DwmUseImmersiveDarkMode = 20;
        private const int DwmWindowCornerPreference = 33;
        private const int DwmBorderColor = 34;
        private const int DwmCaptionColor = 35;
        private const int DwmTextColor = 36;

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attribute, ref int value, int size);

        public static void Apply(Form form)
        {
            if (form == null) return;
            try
            {
                if (Environment.OSVersion.Platform != PlatformID.Win32NT) return;
                if (Environment.OSVersion.Version.Build < 22000) return;

                IntPtr handle = form.Handle;
                if (handle == IntPtr.Zero) return;

                int dark = 0;
                TrySet(handle, DwmUseImmersiveDarkMode, ref dark);

                int square = 1; // DWMWCP_DONOTROUND
                TrySet(handle, DwmWindowCornerPreference, ref square);

                int border = (UiTheme.Paper.B << 16) | (UiTheme.Paper.G << 8) | UiTheme.Paper.R;
                TrySet(handle, DwmBorderColor, ref border);

                int caption = (UiTheme.Paper.B << 16) | (UiTheme.Paper.G << 8) | UiTheme.Paper.R;
                TrySet(handle, DwmCaptionColor, ref caption);

                int text = (UiTheme.Ink.B << 16) | (UiTheme.Ink.G << 8) | UiTheme.Ink.R;
                TrySet(handle, DwmTextColor, ref text);
            }
            catch (Exception) { }
        }

        private static void TrySet(IntPtr handle, int attribute, ref int value)
        {
            try { DwmSetWindowAttribute(handle, attribute, ref value, 4); }
            catch (Exception) { }
        }
    }

    // =====================================================================
    //  卡片：白底，底部一条细线，标题左对齐
    // =====================================================================
    internal class FluentCard : GroupBox
    {
        public FluentCard()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            BackColor = UiTheme.Paper;
            ForeColor = UiTheme.TextMain;
            Font = UiTheme.Section;
            Padding = new Padding(0, 30, 0, 8);
        }

        public int Radius
        {
            get { return 0; }
            set { }
        }

        public override Rectangle DisplayRectangle
        {
            get
            {
                return new Rectangle(Padding.Left, Padding.Top,
                    Math.Max(0, ClientSize.Width - Padding.Horizontal),
                    Math.Max(0, ClientSize.Height - Padding.Vertical));
            }
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(UiTheme.Paper);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(UiTheme.Paper);
            TextRenderer.DrawText(g, Text, Font, new Rectangle(0, 2, Width, 24), UiTheme.TextMain,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            FluentDraw.DrawHLine(g, UiTheme.Line, 0, Width, Height - 1);
        }
    }

    // =====================================================================
    //  描边容器：文件列表 / 日志框
    // =====================================================================
    internal class FluentFrame : Panel
    {
        public int Radius = 0;

        public FluentFrame()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = UiTheme.Paper;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(FluentDraw.Surface(this));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(FluentDraw.Surface(this));
            Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);
            using (SolidBrush brush = new SolidBrush(BackColor))
            {
                g.FillRectangle(brush, rect);
            }
            using (Pen pen = new Pen(UiTheme.Line, 1f))
            {
                g.DrawRectangle(pen, rect);
            }
        }
    }

    // =====================================================================
    //  风险提示条：白底 + 红色左条 + 底部细线
    // =====================================================================
    internal class FluentBanner : Panel
    {
        public FluentBanner()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = UiTheme.WarnBg;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(FluentDraw.Surface(this));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(FluentDraw.Surface(this));
            using (SolidBrush brush = new SolidBrush(BackColor))
            {
                g.FillRectangle(brush, ClientRectangle);
            }
            using (SolidBrush bar = new SolidBrush(UiTheme.Signal))
            {
                g.FillRectangle(bar, new Rectangle(0, 0, 3, Height));
            }
            FluentDraw.DrawHLine(g, Color.FromArgb(0xF2, 0xD6, 0xD4), 3, Width, Height - 1);
        }
    }

    // =====================================================================
    //  按钮：Primary 黑底白字；Secondary 直角描边 / 文字按钮；Subtle 纯文字
    // =====================================================================
    internal enum FluentButtonStyle
    {
        Primary,
        Secondary,
        Subtle
    }

    internal class FluentButton : Button
    {
        private bool _hover;
        private bool _down;
        private FluentButtonStyle _style = FluentButtonStyle.Secondary;

        public FluentButtonStyle ButtonStyle
        {
            get { return _style; }
            set { _style = value; Invalidate(); }
        }

        public string Glyph { get; set; }
        public bool ArrowRight { get; set; }
        public bool TextLeft { get; set; }
        public int CornerRadius { get; set; }

        public FluentButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            UseVisualStyleBackColor = false;
            Font = UiTheme.ButtonFont;
            ForeColor = UiTheme.TextMain;
            Cursor = Cursors.Hand;
            BackColor = Color.Transparent;
            Size = new Size(96, 32);
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            _hover = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hover = false;
            _down = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnMouseDown(MouseEventArgs mevent)
        {
            _down = true;
            Invalidate();
            base.OnMouseDown(mevent);
        }

        protected override void OnMouseUp(MouseEventArgs mevent)
        {
            _down = false;
            Invalidate();
            base.OnMouseUp(mevent);
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            _hover = false;
            _down = false;
            Invalidate();
            base.OnEnabledChanged(e);
        }

        protected override void OnGotFocus(EventArgs e)
        {
            Invalidate();
            base.OnGotFocus(e);
        }

        protected override void OnLostFocus(EventArgs e)
        {
            Invalidate();
            base.OnLostFocus(e);
        }

        private Color TextColor()
        {
            if (!Enabled) return UiTheme.DisabledText;
            if (_style == FluentButtonStyle.Primary) return UiTheme.Paper;
            if (_style == FluentButtonStyle.Subtle) return ForeColor;
            return ForeColor;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(FluentDraw.Surface(this));
            Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);
            bool compact = Height <= 30;

            if (_style == FluentButtonStyle.Primary)
            {
                Color fill = !Enabled ? Color.FromArgb(0xEF, 0xEF, 0xEF)
                    : (_down ? UiTheme.AccentPressed : (_hover ? UiTheme.NightSteel : UiTheme.Ink));
                using (SolidBrush brush = new SolidBrush(fill))
                {
                    g.FillRectangle(brush, rect);
                }
            }
            else if (_style == FluentButtonStyle.Secondary)
            {
                if (!compact)
                {
                    using (SolidBrush brush = new SolidBrush(Enabled && _hover ? UiTheme.Wash : UiTheme.Paper))
                    {
                        g.FillRectangle(brush, rect);
                    }
                    using (Pen pen = new Pen(Enabled ? UiTheme.Ink : UiTheme.Line, 1f))
                    {
                        g.DrawRectangle(pen, rect);
                    }
                }
                else if (Enabled && _hover)
                {
                    using (SolidBrush brush = new SolidBrush(UiTheme.Wash))
                    {
                        g.FillRectangle(brush, rect);
                    }
                }
            }
            else
            {
                if (Enabled && _hover)
                {
                    using (SolidBrush brush = new SolidBrush(Color.FromArgb(0x1A, 0xFF, 0xFF, 0xFF)))
                    {
                        g.FillRectangle(brush, rect);
                    }
                }
            }

            Color textColor = TextColor();
            int iconWidth = !string.IsNullOrEmpty(Glyph) && UiTheme.HasIconFont ? 20 : 0;
            int arrowWidth = ArrowRight ? 24 : 0;
            Size textSize = TextRenderer.MeasureText(Text, Font);
            int total = iconWidth + textSize.Width + arrowWidth;
            int x = TextLeft
                ? 12
                : (_style == FluentButtonStyle.Primary && ArrowRight
                ? 18
                : Math.Max(4, (Width - total) / 2));
            int y = (Height - textSize.Height) / 2;

            if (iconWidth > 0)
            {
                FluentDraw.DrawGlyph(g, Glyph, new Rectangle(x, 0, 20, Height), textColor);
                x += 20;
            }
            TextRenderer.DrawText(g, Text, Font, new Rectangle(x, y, Math.Max(0, Width - x - 6), textSize.Height),
                textColor, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);

            if (ArrowRight)
            {
                int ax = Width - 26;
                int cy = Height / 2;
                using (Pen pen = new Pen(textColor, 1.6f))
                {
                    pen.StartCap = LineCap.Round;
                    pen.EndCap = LineCap.Round;
                    g.DrawLine(pen, ax, cy, ax + 12, cy);
                    g.DrawLine(pen, ax + 7, cy - 5, ax + 12, cy);
                    g.DrawLine(pen, ax + 7, cy + 5, ax + 12, cy);
                }
            }

            if (Focused && ShowFocusCues)
            {
                using (Pen pen = new Pen(UiTheme.Accent, 1f))
                {
                    g.DrawRectangle(pen, 3, 3, Math.Max(1, Width - 7), Math.Max(1, Height - 7));
                }
            }
        }
    }

    // =====================================================================
    //  单选：14px 直角框，选中为黑底白勾
    // =====================================================================
    internal class FluentRadio : RadioButton
    {
        private bool _hover;

        public FluentRadio()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            AutoSize = true;
            Font = UiTheme.Body;
            ForeColor = UiTheme.TextMain;
            BackColor = Color.Transparent;
            Cursor = Cursors.Hand;
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            _hover = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hover = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnCheckedChanged(EventArgs e)
        {
            Invalidate();
            base.OnCheckedChanged(e);
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            Invalidate();
            base.OnEnabledChanged(e);
        }

        public override Size GetPreferredSize(Size proposedSize)
        {
            Size text = TextRenderer.MeasureText(string.IsNullOrEmpty(Text) ? " " : Text, Font);
            return new Size(text.Width + 28, Math.Max(24, text.Height + 8));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(FluentDraw.Surface(this));

            const int size = 14;
            int y = (Height - size) / 2;
            Rectangle box = new Rectangle(1, y, size, size);
            Color line = !Enabled ? UiTheme.Line : (Checked ? UiTheme.Ink : (_hover ? UiTheme.Ink : UiTheme.BorderStrong));
            using (Pen pen = new Pen(line, 1f))
            {
                g.DrawRectangle(pen, box);
            }
            if (Checked)
            {
                using (SolidBrush brush = new SolidBrush(Enabled ? UiTheme.Ink : UiTheme.BorderStrong))
                {
                    g.FillRectangle(brush, new Rectangle(box.X + 3, box.Y + 3, 8, 8));
                }
            }

            Color fg = !Enabled ? UiTheme.DisabledText : ForeColor;
            TextRenderer.DrawText(g, Text, Font, new Rectangle(23, 0, Math.Max(0, Width - 24), Height), fg,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
        }
    }

    // =====================================================================
    //  复选：14px 直角框，选中为黑底白勾
    // =====================================================================
    internal class FluentCheck : CheckBox
    {
        private bool _hover;

        public FluentCheck()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            AutoSize = true;
            Font = UiTheme.Body;
            ForeColor = UiTheme.TextMain;
            BackColor = Color.Transparent;
            Cursor = Cursors.Hand;
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            _hover = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hover = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnCheckedChanged(EventArgs e)
        {
            Invalidate();
            base.OnCheckedChanged(e);
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            Invalidate();
            base.OnEnabledChanged(e);
        }

        public override Size GetPreferredSize(Size proposedSize)
        {
            Size text = TextRenderer.MeasureText(string.IsNullOrEmpty(Text) ? " " : Text, Font);
            return new Size(text.Width + 28, Math.Max(24, text.Height + 8));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(FluentDraw.Surface(this));

            const int size = 14;
            int y = (Height - size) / 2;
            Rectangle box = new Rectangle(1, y, size, size);

            using (SolidBrush brush = new SolidBrush(Checked && Enabled ? UiTheme.Ink : UiTheme.Paper))
            {
                g.FillRectangle(brush, box);
            }
            using (Pen pen = new Pen(!Enabled ? UiTheme.Line : (Checked || _hover ? UiTheme.Ink : UiTheme.BorderStrong), 1f))
            {
                g.DrawRectangle(pen, box);
            }
            if (Checked)
            {
                using (Pen pen = new Pen(UiTheme.Paper, 1.7f))
                {
                    pen.StartCap = LineCap.Round;
                    pen.EndCap = LineCap.Round;
                    g.DrawLines(pen, new Point[]
                    {
                        new Point(box.X + 3, box.Y + 7),
                        new Point(box.X + 6, box.Y + 10),
                        new Point(box.X + 11, box.Y + 4)
                    });
                }
            }

            Color fg = !Enabled ? UiTheme.DisabledText : ForeColor;
            TextRenderer.DrawText(g, Text, Font, new Rectangle(23, 0, Math.Max(0, Width - 24), Height), fg,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
        }
    }

    // =====================================================================
    //  进度条：6px 黑条 + 红色游标
    // =====================================================================
    internal class FluentProgress : Control
    {
        private int _minimum;
        private int _maximum = 100;
        private int _value;

        public FluentProgress()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            Height = 8;
            BackColor = Color.Transparent;
            TabStop = false;
        }

        public int Minimum
        {
            get { return _minimum; }
            set { _minimum = value; if (_value < _minimum) _value = _minimum; Invalidate(); }
        }

        public int Maximum
        {
            get { return _maximum; }
            set { _maximum = value < _minimum + 1 ? _minimum + 1 : value; if (_value > _maximum) _value = _maximum; Invalidate(); }
        }

        public int Value
        {
            get { return _value; }
            set
            {
                int v = value;
                if (v < _minimum) v = _minimum;
                if (v > _maximum) v = _maximum;
                if (v != _value)
                {
                    _value = v;
                    Invalidate();
                }
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(FluentDraw.Surface(this));
            int barHeight = 6;
            int top = (Height - barHeight) / 2;
            using (SolidBrush track = new SolidBrush(UiTheme.Line))
            {
                g.FillRectangle(track, new Rectangle(0, top, Width, barHeight));
            }

            int range = _maximum - _minimum;
            if (range <= 0) return;
            int width = (int)Math.Round((double)Width * (_value - _minimum) / range);
            if (width <= 0) return;
            using (SolidBrush fill = new SolidBrush(UiTheme.Ink))
            {
                g.FillRectangle(fill, new Rectangle(0, top, width, barHeight));
            }
            int cursor = Math.Min(Width - 2, Math.Max(0, width - 2));
            using (SolidBrush red = new SolidBrush(UiTheme.Signal))
            {
                g.FillRectangle(red, new Rectangle(cursor, top, 2, barHeight));
            }
        }
    }

    // =====================================================================
    //  文件列表：黑表头线、发丝行线、选中左侧红条
    // =====================================================================
    internal class FluentListView : ListView
    {
        public FluentListView()
        {
            OwnerDraw = true;
            BorderStyle = BorderStyle.None;
            BackColor = UiTheme.Paper;
            ForeColor = UiTheme.TextMain;
            GridLines = false;
            DoubleBuffered = true;
        }

        private static Color RowBack(bool selected)
        {
            return selected ? Color.FromArgb(0xF6, 0xF6, 0xF6) : UiTheme.Paper;
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            NativeTheme.ApplyDarkScrollbar(this);
        }

        protected override void OnDrawColumnHeader(DrawListViewColumnHeaderEventArgs e)
        {
            Rectangle header = e.Bounds;
            using (SolidBrush brush = new SolidBrush(UiTheme.Paper))
            {
                e.Graphics.FillRectangle(brush, header);
            }
            using (Pen pen = new Pen(UiTheme.Ink, 1f))
            {
                e.Graphics.DrawLine(pen, header.Left, header.Bottom - 1, header.Right, header.Bottom - 1);
            }
            TextFormatFlags flags = TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                                    TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix;
            if (e.Header.TextAlign == HorizontalAlignment.Right) flags |= TextFormatFlags.Right;
            else if (e.Header.TextAlign == HorizontalAlignment.Center) flags |= TextFormatFlags.HorizontalCenter;
            Rectangle text = new Rectangle(e.Bounds.Left + 6, e.Bounds.Top, Math.Max(4, e.Bounds.Width - 12), e.Bounds.Height);
            TextRenderer.DrawText(e.Graphics, e.Header.Text, UiTheme.SmallBold, text, UiTheme.TextMuted, flags);
        }

        protected override void OnDrawItem(DrawListViewItemEventArgs e)
        {
            Rectangle row = new Rectangle(0, e.Bounds.Top, ClientSize.Width, e.Bounds.Height);
            using (SolidBrush brush = new SolidBrush(RowBack(e.Item.Selected)))
            {
                e.Graphics.FillRectangle(brush, row);
            }
            if (e.Item.Selected)
            {
                using (SolidBrush brush = new SolidBrush(UiTheme.Signal))
                {
                    e.Graphics.FillRectangle(brush, new Rectangle(0, e.Bounds.Top, 3, e.Bounds.Height));
                }
            }
            FluentDraw.DrawHLine(e.Graphics, UiTheme.Line, 0, ClientSize.Width, row.Bottom - 1);
        }

        protected override void OnDrawSubItem(DrawListViewSubItemEventArgs e)
        {
            Graphics g = e.Graphics;
            Rectangle bounds = e.Bounds;
            using (SolidBrush brush = new SolidBrush(RowBack(e.Item.Selected)))
            {
                g.FillRectangle(brush, bounds);
            }
            FluentDraw.DrawHLine(g, UiTheme.Line, bounds.Left, bounds.Right, bounds.Bottom - 1);

            Color fore = e.SubItem.ForeColor;

            TextFormatFlags flags = TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                                    TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix;
            HorizontalAlignment align = HorizontalAlignment.Left;
            if (e.ColumnIndex >= 0 && e.ColumnIndex < Columns.Count) align = Columns[e.ColumnIndex].TextAlign;
            if (align == HorizontalAlignment.Right) flags |= TextFormatFlags.Right;
            else if (align == HorizontalAlignment.Center) flags |= TextFormatFlags.HorizontalCenter;

            Rectangle textRect = new Rectangle(bounds.Left + 6, bounds.Top, Math.Max(4, bounds.Width - 10), bounds.Height);
            Font font = e.SubItem.Font ?? Font;
            TextRenderer.DrawText(g, e.SubItem.Text, font, textRect, fore, flags);
        }
    }

    // =====================================================================
    //  输入框：1px 灰框，聚焦为黑框
    // =====================================================================
    internal class FluentInput : Panel
    {
        private readonly TextBox _box;
        private bool _focused;

        public FluentInput()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = UiTheme.Paper;
            Height = 30;
            Padding = new Padding(8, 5, 6, 4);

            _box = new TextBox();
            _box.AutoSize = false;
            _box.BorderStyle = BorderStyle.None;
            _box.Font = UiTheme.Body;
            _box.BackColor = UiTheme.Paper;
            _box.ForeColor = UiTheme.TextMain;
            _box.Dock = DockStyle.Fill;
            _box.GotFocus += delegate { _focused = true; Invalidate(); };
            _box.LostFocus += delegate { _focused = false; Invalidate(); };
            Controls.Add(_box);
        }

        public new string Text
        {
            get { return _box.Text; }
            set { _box.Text = value; }
        }

        public TextBox InnerTextBox
        {
            get { return _box; }
        }

        public bool ReadOnly
        {
            get { return _box.ReadOnly; }
            set { _box.ReadOnly = value; }
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            base.OnEnabledChanged(e);
            _box.BackColor = Enabled ? UiTheme.Paper : UiTheme.Wash;
            _box.ForeColor = Enabled ? UiTheme.TextMain : UiTheme.DisabledText;
            Invalidate();
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(FluentDraw.Surface(this));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(FluentDraw.Surface(this));
            Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);
            using (SolidBrush brush = new SolidBrush(Enabled ? UiTheme.Paper : UiTheme.Wash))
            {
                g.FillRectangle(brush, rect);
            }
            using (Pen pen = new Pen(!Enabled ? UiTheme.Line : (_focused ? UiTheme.Ink : UiTheme.LineStrong), 1f))
            {
                g.DrawRectangle(pen, rect);
            }
        }
    }

    // =====================================================================
    //  下拉框
    // =====================================================================
    internal class FluentComboBox : ComboBox
    {
        public FluentComboBox()
        {
            DrawMode = DrawMode.OwnerDrawFixed;
            FlatStyle = FlatStyle.Flat;
            Font = UiTheme.Body;
            BackColor = UiTheme.Paper;
            ForeColor = UiTheme.TextMain;
            ItemHeight = 22;
        }

        protected override void OnDrawItem(DrawItemEventArgs e)
        {
            if (e.Index < 0 || e.Index >= Items.Count)
            {
                base.OnDrawItem(e);
                return;
            }
            Graphics g = e.Graphics;
            bool selected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
            bool editing = (e.State & DrawItemState.ComboBoxEdit) == DrawItemState.ComboBoxEdit;
            Rectangle bounds = e.Bounds;
            using (SolidBrush brush = new SolidBrush(selected && !editing ? UiTheme.Ink : UiTheme.Paper))
            {
                g.FillRectangle(brush, bounds);
            }
            string text = Items[e.Index] == null ? string.Empty : Items[e.Index].ToString();
            Color fore = selected && !editing ? UiTheme.Paper : UiTheme.TextMain;
            int textWidth = Math.Max(4, bounds.Width - (DropDownStyle == ComboBoxStyle.DropDownList ? 26 : 8));
            TextRenderer.DrawText(g, text, Font, new Rectangle(bounds.Left + 6, bounds.Top, textWidth, bounds.Height),
                fore, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
        }
    }

    // =====================================================================
    //  品牌标识：白方块 + 黑 P + 信号红短线
    // =====================================================================
    internal class FluentLogo : Control
    {
        public FluentLogo()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            Size = new Size(34, 34);
            BackColor = Color.Transparent;
            TabStop = false;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(FluentDraw.Surface(this));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(FluentDraw.Surface(this));
            Rectangle rect = new Rectangle(0, 0, Width, Height);
            using (SolidBrush white = new SolidBrush(UiTheme.Paper))
            {
                g.FillRectangle(white, rect);
            }
            using (Font f = new Font(UiTheme.FamilyName, Math.Max(12f, Height * 0.52f), FontStyle.Bold, GraphicsUnit.Pixel))
            {
                TextRenderer.DrawText(g, "P", f, rect, UiTheme.Ink,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            }
            using (SolidBrush red = new SolidBrush(UiTheme.Signal))
            {
                g.FillRectangle(red, new Rectangle(Width - 11, Height - 6, 8, 3));
            }
        }
    }

    // =====================================================================
    //  浅色根容器（保留旧类名，帮助/映射对话框继续复用）
    // =====================================================================
    internal class GlassRoot : TableLayoutPanel
    {
        public GlassRoot()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            DoubleBuffered = true;
            BackColor = UiTheme.WindowBg;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(UiTheme.WindowBg);
        }
    }

    internal class GlassScenePanel : Panel
    {
        public GlassScenePanel()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            DoubleBuffered = true;
            BackColor = UiTheme.WindowBg;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(UiTheme.WindowBg);
        }
    }

    internal class GlassNavBar : Panel
    {
        public GlassNavBar()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = UiTheme.WindowBg;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(UiTheme.WindowBg);
            FluentDraw.DrawHLine(g, UiTheme.Line, 0, Width, Height - 1);
        }
    }

    // =====================================================================
    //  黑色竖向模式栏
    // =====================================================================
    internal class SwissSidebar : Panel
    {
        public SwissSidebar()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = UiTheme.Night;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(UiTheme.Night);
        }
    }

    // =====================================================================
    //  模式项：编号 + 标题 + 说明，选中时深底 + 红色左条
    // =====================================================================
    internal class SwissModeTab : RadioButton
    {
        private bool _hover;

        public string Number { get; set; }
        public string TitleText { get; set; }
        public string Subtitle { get; set; }

        public SwissModeTab()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            AutoSize = false;
            Height = 66;
            Font = UiTheme.Body;
            ForeColor = UiTheme.Paper;
            BackColor = UiTheme.Night;
            Cursor = Cursors.Hand;
            TabStop = false;
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            _hover = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hover = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnCheckedChanged(EventArgs e)
        {
            Invalidate();
            base.OnCheckedChanged(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            Color bed = Checked ? Color.FromArgb(0x1B, 0x1B, 0x1B)
                : (_hover ? Color.FromArgb(0x12, 0x12, 0x12) : UiTheme.Night);
            using (SolidBrush brush = new SolidBrush(bed))
            {
                g.FillRectangle(brush, ClientRectangle);
            }
            if (Checked)
            {
                using (SolidBrush red = new SolidBrush(UiTheme.Signal))
                {
                    g.FillRectangle(red, new Rectangle(0, 0, 3, Height));
                }
            }
            FluentDraw.DrawHLine(g, Color.FromArgb(0x22, 0x22, 0x22), 20, Width - 16, Height - 1);

            Color num = Checked ? UiTheme.Signal : Color.FromArgb(0x77, 0x77, 0x77);
            TextRenderer.DrawText(g, Number, UiTheme.SmallBold, new Rectangle(20, 10, 30, 18), num,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            TextRenderer.DrawText(g, TitleText, UiTheme.BodyBold, new Rectangle(58, 8, Width - 64, 20),
                Checked ? UiTheme.Paper : Color.FromArgb(0xD6, 0xD6, 0xD6),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
            TextRenderer.DrawText(g, Subtitle, UiTheme.Small, new Rectangle(58, 30, Width - 64, 18),
                Checked ? Color.FromArgb(0xA8, 0xA8, 0xA8) : Color.FromArgb(0x6E, 0x6E, 0x6E),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
        }
    }

    // =====================================================================
    //  英文小标签：红色短横 + 宽字距大写
    // =====================================================================
    internal class KickerLabel : Control
    {
        private bool _showDash = true;

        public bool ShowDash
        {
            get { return _showDash; }
            set { _showDash = value; Invalidate(); }
        }

        public KickerLabel()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            Height = 18;
            Font = UiTheme.Micro;
            ForeColor = UiTheme.Accent;
            BackColor = Color.Transparent;
            TabStop = false;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(FluentDraw.Surface(this));
            int x = 0;
            if (_showDash)
            {
                using (SolidBrush brush = new SolidBrush(UiTheme.Signal))
                {
                    g.FillRectangle(brush, new Rectangle(0, Height / 2 - 1, 22, 2));
                }
                x = 32;
            }
            FluentDraw.DrawSpacedText(g, Text, Font, new Rectangle(x, 0, Math.Max(0, Width - x), Height),
                ForeColor, 1.4f);
        }
    }

    // =====================================================================
    //  区块标题：红色编号 + 标题 + 右侧说明 + 底部细线
    // =====================================================================
    internal class SectionHeading : Control
    {
        private string _number = "";
        private string _caption = "";
        private string _note = "";

        public string Number
        {
            get { return _number; }
            set { _number = value; Invalidate(); }
        }

        public string Caption
        {
            get { return _caption; }
            set { _caption = value; Invalidate(); }
        }

        public string Note
        {
            get { return _note; }
            set { _note = value; Invalidate(); }
        }

        public SectionHeading()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            Height = 30;
            BackColor = Color.Transparent;
            TabStop = false;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(FluentDraw.Surface(this));
            TextRenderer.DrawText(g, _number, UiTheme.SmallBold, new Rectangle(0, 0, 26, Height - 3), UiTheme.Accent,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            TextRenderer.DrawText(g, _caption, UiTheme.BodyBold, new Rectangle(28, 0, Math.Max(20, Width - 28), Height - 3),
                UiTheme.TextMain, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                TextFormatFlags.NoPrefix);
            if (!string.IsNullOrEmpty(_note))
            {
                TextRenderer.DrawText(g, _note, UiTheme.Small, new Rectangle(0, 0, Width, Height - 3), UiTheme.TextMuted,
                    TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                    TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            }
            FluentDraw.DrawHLine(g, UiTheme.Ink, 0, Width, Height - 1);
        }
    }

    // =====================================================================
    //  元信息块：小写英文标题 + 粗体值，可带左侧分隔线
    // =====================================================================
    internal class MetaBlock : Control
    {
        private string _caption = "";
        private string _value = "";

        public string Caption
        {
            get { return _caption; }
            set { _caption = value; Invalidate(); }
        }

        public string Value
        {
            get { return _value; }
            set { _value = value; Invalidate(); }
        }

        public bool Divider { get; set; }

        public MetaBlock()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            Height = 48;
            BackColor = Color.Transparent;
            TabStop = false;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(FluentDraw.Surface(this));
            int left = 0;
            if (Divider)
            {
                using (Pen pen = new Pen(UiTheme.Line, 1f))
                {
                    g.DrawLine(pen, 0, 2, 0, Height - 4);
                }
                left = 16;
            }
            FluentDraw.DrawSpacedText(g, _caption, UiTheme.Micro, new Rectangle(left, 2, Width - left, 14),
                UiTheme.TextMuted, 1.2f);
            TextRenderer.DrawText(g, _value, UiTheme.BodyBold, new Rectangle(left, 18, Width - left, 22),
                UiTheme.TextMain, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
        }
    }

    // =====================================================================
    //  拖放区：虚线框 + 黑色加号 + 标题/说明
    // =====================================================================
    internal class DropZone : Panel
    {
        public string Title { get; set; }
        public string Hint { get; set; }
        public bool ShowPlus { get; set; }

        public DropZone()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = UiTheme.Paper;
            Cursor = Cursors.Hand;
            ShowPlus = true;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(UiTheme.Paper);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(UiTheme.Paper);
            Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);
            using (Pen pen = new Pen(Color.FromArgb(0xC4, 0xC4, 0xC4), 1f))
            {
                pen.DashStyle = DashStyle.Dash;
                pen.DashPattern = new float[] { 4f, 3f };
                g.DrawRectangle(pen, rect);
            }

            int centerY = Height / 2;
            int plus = ShowPlus ? 30 : 0;
            int titleHeight = 22;
            int hintHeight = 18;
            int block = plus + (ShowPlus ? 8 : 0) + titleHeight + hintHeight;
            int top = Math.Max(8, (Height - block) / 2);

            if (ShowPlus)
            {
                Rectangle box = new Rectangle((Width - 30) / 2, top, 30, 30);
                using (SolidBrush brush = new SolidBrush(UiTheme.Ink))
                {
                    g.FillRectangle(brush, box);
                }
                using (Pen pen = new Pen(UiTheme.Paper, 1.6f))
                {
                    g.DrawLine(pen, box.X + 15, box.Y + 8, box.X + 15, box.Y + 22);
                    g.DrawLine(pen, box.X + 8, box.Y + 15, box.X + 22, box.Y + 15);
                }
                top += 38;
            }

            TextRenderer.DrawText(g, Title ?? "", UiTheme.Section, new Rectangle(8, top, Width - 16, titleHeight),
                UiTheme.TextMain, TextFormatFlags.HorizontalCenter | TextFormatFlags.Top | TextFormatFlags.NoPadding |
                TextFormatFlags.NoPrefix);
            TextRenderer.DrawText(g, Hint ?? "", UiTheme.Small, new Rectangle(8, top + titleHeight, Width - 16, hintHeight),
                UiTheme.TextMuted, TextFormatFlags.HorizontalCenter | TextFormatFlags.Top | TextFormatFlags.NoPadding |
                TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
        }
    }

    // =====================================================================
    //  右侧分栏线
    // =====================================================================
    internal class SwissRightRail : Panel
    {
        public SwissRightRail()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = UiTheme.Paper;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(UiTheme.Paper);
            using (Pen pen = new Pen(UiTheme.Line, 1f))
            {
                e.Graphics.DrawLine(pen, 0, 0, 0, Height);
            }
        }
    }

    // =====================================================================
    //  标题栏按钮：极简线条，关闭悬停为信号红
    // =====================================================================
    internal enum TitleBarGlyph
    {
        Minimize,
        Maximize,
        Restore,
        Close
    }

    internal class TitleBarButton : Control
    {
        private bool _hover;
        private TitleBarGlyph _glyph = TitleBarGlyph.Maximize;

        public TitleBarGlyph Glyph
        {
            get { return _glyph; }
            set { _glyph = value; Invalidate(); }
        }

        public TitleBarButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            TabStop = false;
            BackColor = UiTheme.Paper;
            Cursor = Cursors.Default;
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            base.OnMouseEnter(e);
            _hover = true;
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hover = false;
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            bool close = _glyph == TitleBarGlyph.Close;
            Color back = _hover ? (close ? UiTheme.Signal : UiTheme.Hover) : UiTheme.Paper;
            Color ink = (_hover && close) ? UiTheme.Paper : UiTheme.Ink;
            using (SolidBrush brush = new SolidBrush(back))
            {
                g.FillRectangle(brush, ClientRectangle);
            }
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int cx = Width / 2;
            int cy = Height / 2;
            using (Pen pen = new Pen(ink, 1.1f))
            {
                switch (_glyph)
                {
                    case TitleBarGlyph.Minimize:
                        g.DrawLine(pen, cx - 5, cy, cx + 5, cy);
                        break;
                    case TitleBarGlyph.Maximize:
                        g.DrawRectangle(pen, cx - 5, cy - 5, 10, 10);
                        break;
                    case TitleBarGlyph.Restore:
                        g.DrawRectangle(pen, cx - 5, cy - 3, 8, 8);
                        g.DrawLines(pen, new Point[]
                        {
                            new Point(cx - 3, cy - 3), new Point(cx - 3, cy - 5),
                            new Point(cx + 5, cy - 5), new Point(cx + 5, cy + 3),
                            new Point(cx + 3, cy + 3)
                        });
                        break;
                    case TitleBarGlyph.Close:
                        g.DrawLine(pen, cx - 5, cy - 5, cx + 5, cy + 5);
                        g.DrawLine(pen, cx + 5, cy - 5, cx - 5, cy + 5);
                        break;
                }
            }
        }
    }

    // =====================================================================
    //  自绘标题栏：白底品牌区 + 拖动 / 双击最大化
    // =====================================================================
    internal class SwissTitleBar : Panel
    {
        private const int WmNcLButtonDown = 0x00A1;
        private const int HtCaption = 0x0002;

        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        private static readonly Font BrandFont = new Font(UiTheme.FamilyName, 13.5F, FontStyle.Bold);
        private static readonly Font SubFont = new Font(UiTheme.FamilyName, 9F, FontStyle.Regular);

        private readonly TitleBarButton _btnMin;
        private readonly TitleBarButton _btnMax;
        private readonly TitleBarButton _btnClose;

        public SwissTitleBar()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = UiTheme.Paper;
            Height = 52;

            _btnMin = new TitleBarButton();
            _btnMin.Glyph = TitleBarGlyph.Minimize;
            _btnMin.Click += delegate
            {
                Form form = FindForm();
                if (form != null) form.WindowState = FormWindowState.Minimized;
            };
            Controls.Add(_btnMin);

            _btnMax = new TitleBarButton();
            _btnMax.Glyph = TitleBarGlyph.Maximize;
            _btnMax.Click += delegate
            {
                Form form = FindForm();
                if (form == null) return;
                form.WindowState = form.WindowState == FormWindowState.Maximized
                    ? FormWindowState.Normal
                    : FormWindowState.Maximized;
                SyncWindowState();
            };
            Controls.Add(_btnMax);

            _btnClose = new TitleBarButton();
            _btnClose.Glyph = TitleBarGlyph.Close;
            _btnClose.Click += delegate
            {
                Form form = FindForm();
                if (form != null) form.Close();
            };
            Controls.Add(_btnClose);
        }

        public void SyncWindowState()
        {
            Form form = FindForm();
            bool maximized = form != null && form.WindowState == FormWindowState.Maximized;
            _btnMax.Glyph = maximized ? TitleBarGlyph.Restore : TitleBarGlyph.Maximize;
        }

        protected override void OnLayout(LayoutEventArgs e)
        {
            base.OnLayout(e);
            if (_btnMin == null || _btnMax == null || _btnClose == null) return;
            int y = Math.Max(0, (Height - 52) / 2);
            _btnClose.SetBounds(Width - 46, y, 46, 52);
            _btnMax.SetBounds(Width - 92, y, 46, 52);
            _btnMin.SetBounds(Width - 138, y, 46, 52);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            Form form = FindForm();
            if (form == null) return;
            if (e.Clicks >= 2)
            {
                form.WindowState = form.WindowState == FormWindowState.Maximized
                    ? FormWindowState.Normal
                    : FormWindowState.Maximized;
                SyncWindowState();
                return;
            }
            ReleaseCapture();
            SendMessage(form.Handle, WmNcLButtonDown, new IntPtr(HtCaption), IntPtr.Zero);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(UiTheme.Paper);
            int boxTop = (Height - 30) / 2;
            Rectangle box = new Rectangle(26, boxTop, 30, 30);
            using (SolidBrush brush = new SolidBrush(UiTheme.Ink))
            {
                g.FillRectangle(brush, box);
            }
            TextRenderer.DrawText(g, "P", UiTheme.Title, new Rectangle(box.X - 1, box.Y - 1, box.Width, box.Height),
                UiTheme.Paper, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
                TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
            using (SolidBrush red = new SolidBrush(UiTheme.Signal))
            {
                g.FillRectangle(red, box.Right - 5, box.Bottom - 5, 4, 4);
            }
            TextRenderer.DrawText(g, "PTUOS", BrandFont, new Rectangle(66, 0, 76, Height), UiTheme.Ink,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            TextRenderer.DrawText(g, "PPT → 统信 UOS 兼容工具", SubFont,
                new Rectangle(142, 0, Math.Max(40, Width - 300), Height), UiTheme.TextMuted,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            FluentDraw.DrawHLine(g, UiTheme.Line, 0, Width, Height - 1);
        }
    }
}
