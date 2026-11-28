using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PPTUOS
{
    // =====================================================================
    //  Fluent Design 基础绘制工具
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
            int d = radius * 2;
            if (d > rect.Width) d = rect.Width;
            if (d > rect.Height) d = rect.Height;
            if (d <= 2)
            {
                path.AddRectangle(rect);
                return path;
            }
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        public static void FillRound(Graphics g, Color color, Rectangle rect, int radius)
        {
            using (GraphicsPath path = RoundedPath(rect, radius))
            using (SolidBrush brush = new SolidBrush(color))
            {
                g.FillPath(brush, path);
            }
        }

        public static void DrawRound(Graphics g, Color color, Rectangle rect, int radius, float width)
        {
            using (GraphicsPath path = RoundedPath(rect, radius))
            using (Pen pen = new Pen(color, width))
            {
                g.DrawPath(pen, path);
            }
        }

        /// <summary>取得控件所在视觉表面（卡片白 / 页面浅灰）的颜色，用于自绘底。</summary>
        public static Color Surface(Control control)
        {
            if (control == null) return UiTheme.WindowBg;
            if (control.BackColor.A == 255 && control.Parent == null) return control.BackColor;
            Control p = control.Parent;
            while (p != null)
            {
                if (p is FluentCard) return UiTheme.Card;
                if (p is FluentFrame) return p.BackColor;
                if (p is FluentBanner) return UiTheme.Card;
                if (p.BackColor.A == 255 && p is Panel) return p.BackColor;
                p = p.Parent;
            }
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
    //  Windows 11 DWM：圆角窗口、边框色、Mica 背景（失败时静默降级）
    // =====================================================================
    internal static class FluentDwm
    {
        private const int DwmUseImmersiveDarkMode = 20;
        private const int DwmWindowCornerPreference = 33;
        private const int DwmBorderColor = 34;
        private const int DwmSystemBackdropType = 38;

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

                int light = 0;
                TrySet(handle, DwmUseImmersiveDarkMode, ref light);

                int round = 2; // DWMWCP_ROUND
                TrySet(handle, DwmWindowCornerPreference, ref round);

                int border = (UiTheme.Border.B << 16) | (UiTheme.Border.G << 8) | UiTheme.Border.R;
                TrySet(handle, DwmBorderColor, ref border);

                if (Environment.OSVersion.Version.Build >= 22621)
                {
                    int mica = 2; // DWMSBT_MAINWINDOW
                    TrySet(handle, DwmSystemBackdropType, ref mica);
                }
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
    //  圆角白色卡片（替代传统 GroupBox）
    // =====================================================================
    internal class FluentCard : GroupBox
    {
        public FluentCard()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = UiTheme.Card;
            ForeColor = UiTheme.TextMain;
            Font = UiTheme.Section;
            Padding = new Padding(14, 34, 14, 10);
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(UiTheme.Card);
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

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(UiTheme.Card);

            Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);
            FluentDraw.DrawRound(g, UiTheme.Border, rect, 8, 1f);

            TextRenderer.DrawText(g, Text, Font, new Rectangle(16, 8, Width - 32, 22), UiTheme.TextMain,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                TextFormatFlags.EndEllipsis);
        }
    }

    // =====================================================================
    //  圆角描边容器（文件列表 / 日志框）
    // =====================================================================
    internal class FluentFrame : Panel
    {
        public int Radius = 6;

        public FluentFrame()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = UiTheme.Card;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(FluentDraw.Surface(this));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(FluentDraw.Surface(this));
            Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);
            FluentDraw.FillRound(g, BackColor, rect, Radius);
            FluentDraw.DrawRound(g, UiTheme.Border, rect, Radius, 1f);
        }
    }

    // =====================================================================
    //  警告条（浅黄圆角，图标 + 文字）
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
            e.Graphics.Clear(UiTheme.Card);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(UiTheme.Card);
            Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);
            FluentDraw.FillRound(g, BackColor, rect, 6);
            FluentDraw.DrawRound(g, UiTheme.WarnBorder, rect, 6, 1f);

            if (UiTheme.HasIconFont)
            {
                FluentDraw.DrawGlyph(g, UiTheme.Glyph.Warning, new Rectangle(8, 4, 20, Height - 8), UiTheme.WarnFg);
            }
        }
    }

    // =====================================================================
    //  Fluent 按钮：Primary（强调色）/ Secondary（浅底描边）/ Subtle（透明）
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
            Cursor = Cursors.Hand;
            BackColor = Color.Transparent;
            Size = new Size(96, 32);
            CornerRadius = 6;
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

        private Color FillColor()
        {
            if (!Enabled)
            {
                return _style == FluentButtonStyle.Primary ? UiTheme.BorderStrong : UiTheme.WindowBg;
            }
            switch (_style)
            {
                case FluentButtonStyle.Primary:
                    if (_down) return UiTheme.AccentPressed;
                    return _hover ? UiTheme.AccentHover : UiTheme.Accent;
                case FluentButtonStyle.Subtle:
                    if (_down) return UiTheme.Pressed;
                    return _hover ? UiTheme.Hover : Color.Transparent;
                default:
                    if (_down) return UiTheme.Pressed;
                    return _hover ? UiTheme.Hover : UiTheme.SecondaryBg;
            }
        }

        private Color TextColor()
        {
            if (!Enabled) return UiTheme.DisabledText;
            if (_style == FluentButtonStyle.Primary) return Color.White;
            return ForeColor;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(FluentDraw.Surface(this));

            Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);
            Color fill = FillColor();
            bool hasFill = fill.A != 0;
            if (hasFill) FluentDraw.FillRound(g, fill, rect, CornerRadius);

            if (_style == FluentButtonStyle.Secondary && Enabled)
            {
                FluentDraw.DrawRound(g, UiTheme.Border, rect, CornerRadius, 1f);
            }
            if (_style == FluentButtonStyle.Secondary && !Enabled)
            {
                FluentDraw.DrawRound(g, UiTheme.Border, rect, CornerRadius, 1f);
            }
            if (Focused)
            {
                Rectangle focus = new Rectangle(rect.X + 1, rect.Y + 1, rect.Width - 2, rect.Height - 2);
                FluentDraw.DrawRound(g, UiTheme.Accent, focus, Math.Max(2, CornerRadius - 1), 1f);
            }

            Color textColor = TextColor();
            int iconWidth = 0;
            if (!string.IsNullOrEmpty(Glyph) && UiTheme.HasIconFont) iconWidth = 20;

            Size textSize = TextRenderer.MeasureText(Text, Font);
            int total = iconWidth + textSize.Width;
            int x = Math.Max(6, (Width - total) / 2);
            int y = (Height - textSize.Height) / 2;

            if (iconWidth > 0)
            {
                Rectangle glyphRect = new Rectangle(x, 0, 20, Height);
                FluentDraw.DrawGlyph(g, Glyph, glyphRect, textColor);
                x += 20;
            }
            TextRenderer.DrawText(g, Text, Font, new Rectangle(x, y, Math.Max(0, Width - x - 4), textSize.Height),
                textColor, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                TextFormatFlags.EndEllipsis);
        }
    }

    // =====================================================================
    //  Fluent 单选按钮（圆圈 + 内部实心点）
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
            return new Size(text.Width + 32, Math.Max(22, text.Height + 6));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(FluentDraw.Surface(this));

            const int size = 16;
            int y = (Height - size) / 2;
            Rectangle circle = new Rectangle(1, y, size, size);

            Color ring = !Enabled ? UiTheme.BorderStrong : (Checked ? UiTheme.Accent : (_hover ? UiTheme.TextMuted : Color.FromArgb(0x84, 0x84, 0x84)));
            using (Pen pen = new Pen(ring, Checked ? 1.6f : 1.4f))
            {
                g.DrawEllipse(pen, circle);
            }
            if (Checked)
            {
                using (SolidBrush brush = new SolidBrush(!Enabled ? UiTheme.BorderStrong : UiTheme.Accent))
                {
                    g.FillEllipse(brush, new Rectangle(circle.X + 4, circle.Y + 4, 8, 8));
                }
            }

            Color fg = !Enabled ? UiTheme.DisabledText : UiTheme.TextMain;
            TextRenderer.DrawText(g, Text, Font, new Rectangle(23, 0, Math.Max(0, Width - 24), Height), fg,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }
    }

    // =====================================================================
    //  Fluent 复选框（圆角方框 + 勾）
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
            return new Size(text.Width + 32, Math.Max(22, text.Height + 6));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(FluentDraw.Surface(this));

            const int size = 16;
            int y = (Height - size) / 2;
            Rectangle box = new Rectangle(1, y, size, size);

            if (Checked)
            {
                Color fill = !Enabled ? UiTheme.BorderStrong : UiTheme.Accent;
                FluentDraw.FillRound(g, fill, box, 4);
                using (Pen pen = new Pen(Color.White, 1.8f))
                {
                    pen.StartCap = LineCap.Round;
                    pen.EndCap = LineCap.Round;
                    g.DrawLines(pen, new Point[]
                    {
                        new Point(box.X + 4, box.Y + 8),
                        new Point(box.X + 7, box.Y + 11),
                        new Point(box.X + 12, box.Y + 5)
                    });
                }
            }
            else
            {
                FluentDraw.FillRound(g, UiTheme.Card, box, 4);
                Color line = !Enabled ? UiTheme.BorderStrong : (_hover ? UiTheme.Accent : Color.FromArgb(0x84, 0x84, 0x84));
                FluentDraw.DrawRound(g, line, new Rectangle(box.X, box.Y, box.Width - 1, box.Height - 1), 4, 1.4f);
            }

            Color fg = !Enabled ? UiTheme.DisabledText : UiTheme.TextMain;
            TextRenderer.DrawText(g, Text, Font, new Rectangle(23, 0, Math.Max(0, Width - 24), Height), fg,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }
    }

    // =====================================================================
    //  Fluent 细进度条（4px 圆角、强调色）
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
            Height = 6;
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
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(FluentDraw.Surface(this));

            int barHeight = Math.Min(6, Math.Max(3, Height - 2));
            int top = (Height - barHeight) / 2;
            Rectangle track = new Rectangle(0, top, Width, barHeight);
            FluentDraw.FillRound(g, UiTheme.Border, track, barHeight / 2);

            int range = _maximum - _minimum;
            if (range <= 0) return;
            int width = (int)Math.Round((double)Width * (_value - _minimum) / range);
            if (width <= 0) return;
            if (width < barHeight) width = barHeight;
            Rectangle fill = new Rectangle(0, top, width, barHeight);
            FluentDraw.FillRound(g, UiTheme.Accent, fill, barHeight / 2);
        }
    }

    // =====================================================================
    //  Fluent 文件列表（Owner Draw：浅色横线、无竖线、强调色淡底选中）
    // =====================================================================
    internal class FluentListView : ListView
    {
        public FluentListView()
        {
            OwnerDraw = true;
            BorderStyle = BorderStyle.None;
            BackColor = UiTheme.Card;
            ForeColor = UiTheme.TextMain;
            GridLines = false;
            DoubleBuffered = true;
        }

        private static Color RowBack(bool selected)
        {
            return selected ? UiTheme.AccentSoft : UiTheme.Card;
        }

        protected override void OnDrawColumnHeader(DrawListViewColumnHeaderEventArgs e)
        {
            e.DrawDefault = true;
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
                using (SolidBrush brush = new SolidBrush(UiTheme.Accent))
                {
                    e.Graphics.FillRectangle(brush, new Rectangle(0, e.Bounds.Top, 3, e.Bounds.Height));
                }
            }
            using (Pen pen = new Pen(UiTheme.HairLine))
            {
                e.Graphics.DrawLine(pen, row.Left, row.Bottom - 1, row.Right, row.Bottom - 1);
            }
        }

        protected override void OnDrawSubItem(DrawListViewSubItemEventArgs e)
        {
            Graphics g = e.Graphics;
            Rectangle bounds = e.Bounds;
            using (SolidBrush brush = new SolidBrush(RowBack(e.Item.Selected)))
            {
                g.FillRectangle(brush, bounds);
            }
            using (Pen pen = new Pen(UiTheme.HairLine))
            {
                g.DrawLine(pen, bounds.Left, bounds.Bottom - 1, bounds.Right, bounds.Bottom - 1);
            }

            Color fore = e.SubItem.ForeColor;
            if (e.Item.Selected) fore = UiTheme.TextMain;

            TextFormatFlags flags = TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                                    TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine;
            HorizontalAlignment align = HorizontalAlignment.Left;
            if (e.ColumnIndex >= 0 && e.ColumnIndex < Columns.Count) align = Columns[e.ColumnIndex].TextAlign;
            if (align == HorizontalAlignment.Right) flags |= TextFormatFlags.Right;
            else if (align == HorizontalAlignment.Center) flags |= TextFormatFlags.HorizontalCenter;

            Rectangle textRect = new Rectangle(bounds.Left + 8, bounds.Top, Math.Max(4, bounds.Width - 12), bounds.Height);
            TextRenderer.DrawText(g, e.SubItem.Text, Font, textRect, fore, flags);
        }
    }

    // =====================================================================
    //  Fluent 输入框（圆角描边、聚焦强调色、内嵌无边框 TextBox）
    // =====================================================================
    internal class FluentInput : Panel
    {
        private readonly TextBox _box;
        private bool _focused;

        public FluentInput()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = UiTheme.Card;
            Height = 30;
            Padding = new Padding(10, 4, 10, 4);

            _box = new TextBox();
            _box.AutoSize = false;
            _box.BorderStyle = BorderStyle.None;
            _box.Font = UiTheme.Body;
            _box.BackColor = UiTheme.Card;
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
            _box.BackColor = Enabled ? UiTheme.Card : UiTheme.WindowBg;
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
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(FluentDraw.Surface(this));
            Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);
            FluentDraw.FillRound(g, Enabled ? UiTheme.Card : UiTheme.WindowBg, rect, 5);
            Color border = !Enabled ? UiTheme.Border : (_focused ? UiTheme.Accent : UiTheme.BorderStrong);
            FluentDraw.DrawRound(g, border, rect, 5, _focused ? 1.6f : 1f);
        }
    }

    // =====================================================================
    //  Fluent 下拉框（自绘条目，保持系统下拉面板）
    // =====================================================================
    internal class FluentComboBox : ComboBox
    {
        public FluentComboBox()
        {
            DrawMode = DrawMode.OwnerDrawFixed;
            FlatStyle = FlatStyle.Flat;
            Font = UiTheme.Body;
            BackColor = UiTheme.Card;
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
            using (SolidBrush brush = new SolidBrush(selected && !editing ? UiTheme.AccentSoft : UiTheme.Card))
            {
                g.FillRectangle(brush, bounds);
            }
            string text = Items[e.Index] == null ? string.Empty : Items[e.Index].ToString();
            TextRenderer.DrawText(g, text, Font, new Rectangle(bounds.Left + 8, bounds.Top, Math.Max(4, bounds.Width - 10), bounds.Height),
                UiTheme.TextMain,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.EndEllipsis);
        }
    }

    // =====================================================================
    //  左上角程序标识（自绘 Fluent 圆角方块 + 白色切换图标）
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
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(FluentDraw.Surface(this));

            Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);
            using (LinearGradientBrush brush = new LinearGradientBrush(rect, UiTheme.Accent, UiTheme.AccentPressed, 60f))
            using (GraphicsPath path = FluentDraw.RoundedPath(rect, 8))
            {
                g.FillPath(brush, path);
            }

            if (UiTheme.HasIconFont)
            {
                FluentDraw.DrawGlyph(g, UiTheme.Glyph.Switch, rect, Color.White);
            }
            else
            {
                using (Pen pen = new Pen(Color.White, 2f))
                {
                    pen.StartCap = LineCap.Round;
                    pen.EndCap = LineCap.Round;
                    int cy = Height / 2;
                    g.DrawLine(pen, 9, cy - 4, Width - 11, cy - 4);
                    g.DrawLine(pen, 11, cy + 4, Width - 9, cy + 4);
                    g.DrawLine(pen, Width - 13, cy - 8, Width - 9, cy - 4);
                    g.DrawLine(pen, 13, cy, 9, cy + 4);
                }
            }
        }
    }
}
