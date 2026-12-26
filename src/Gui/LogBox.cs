using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace PPTUOS
{
    /// <summary>
    /// 日志控件：真正的 RichTextBox（只读、按级别着色、自动滚动）。
    /// 另外保留一份日志行副本：RichEdit 原生控件不响应 WM_PRINT/WM_PRINTCLIENT，
    /// 用 DrawToBitmap 截图时会出现空白，所以截图（打印）时自己补画一遍。
    /// 屏幕上的显示仍由 RichTextBox 原生绘制，行为不受影响。
    /// </summary>
    internal sealed class LogBox : RichTextBox
    {
        private sealed class LogLine
        {
            public string Time;
            public string Text;
            public Color Color;
        }

        private const int WmPrint = 0x0317;
        private const int WmPrintClient = 0x0318;

        private readonly List<LogLine> _lines = new List<LogLine>();

        public void AddLine(string time, string text, Color color)
        {
            LogLine line = new LogLine();
            line.Time = time == null ? "" : time;
            line.Text = text == null ? "" : text;
            line.Color = color;
            _lines.Add(line);
            while (_lines.Count > 2000) _lines.RemoveAt(0);
        }

        public void ClearLines()
        {
            _lines.Clear();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            NativeTheme.ApplyDarkScrollbar(this);
        }

        protected override void WndProc(ref Message m)
        {
            if ((m.Msg == WmPrint || m.Msg == WmPrintClient) && m.WParam != IntPtr.Zero)
            {
                try
                {
                    PaintToHdc(m.WParam);
                }
                catch (Exception)
                {
                }
                m.Result = IntPtr.Zero;
                return;
            }
            base.WndProc(ref m);
        }

        private void PaintToHdc(IntPtr hdc)
        {
            using (Graphics g = Graphics.FromHdc(hdc))
            {
                using (SolidBrush background = new SolidBrush(BackColor))
                {
                    g.FillRectangle(background, ClientRectangle);
                }

                int left = 2;
                int top = 2;
                int width = Math.Max(120, ClientSize.Width - 8);
                int lineHeight = Font.Height + 2;
                TextFormatFlags prefixFlags = TextFormatFlags.NoPadding | TextFormatFlags.SingleLine;
                TextFormatFlags textFlags = TextFormatFlags.NoPadding | TextFormatFlags.WordBreak;

                foreach (LogLine line in _lines)
                {
                    if (top > ClientSize.Height) break;
                    string prefix = "[" + line.Time + "] ";
                    Size prefixSize = TextRenderer.MeasureText(g, prefix, Font, new Size(int.MaxValue, lineHeight), prefixFlags);
                    TextRenderer.DrawText(g, prefix, Font,
                        new Rectangle(left, top, prefixSize.Width, lineHeight), UiTheme.MutedLight, prefixFlags);
                    int textLeft = left + prefixSize.Width;
                    int textWidth = Math.Max(60, width - prefixSize.Width);
                    Size textSize = TextRenderer.MeasureText(g, line.Text, Font, new Size(textWidth, 0), textFlags);
                    TextRenderer.DrawText(g, line.Text, Font,
                        new Rectangle(textLeft, top, textWidth, Math.Max(lineHeight, textSize.Height)), line.Color, textFlags);
                    top += Math.Max(lineHeight, textSize.Height);
                }
            }
        }
    }
}
