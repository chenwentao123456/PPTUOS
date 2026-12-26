using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Text;
using System.Windows.Forms;

namespace PPTUOS
{
    /// <summary>内置帮助文本（assets/help.txt 与内嵌资源都不存在时的最终兜底）。</summary>
    internal static class GuiHelpTexts
    {
        public static readonly string Fallback =
@"PPT 到 UOS 兼容工具 · 使用帮助

一、这个工具做什么
  把在 Windows 上用 PowerPoint 做的 .pptx / .pptm 处理成在统信 UOS（WPS、永中、LibreOffice 等）
  打开时不串行、不错位、字体正确的版本。单文件免安装、完全离线运行。

二、四步快速上手
  1. 把 PPT 文件（或整个文件夹）拖进左侧文件清单，也可以点「添加文件」。
  2. 在「① 选择处理模式」里选择需要的处理方式。
  3. 在「② 处理选项」里按需调整参数（一般保持默认即可）。
  4. 点右下角绿色的「开始处理」，等待进度条走完，在状态列查看每个文件的结果。
     双击某个结果行可以直接打开处理后的文件。

三、四种模式怎么选
  · 诊断：只扫描不改文件，输出一份报告，列出字体、缺失字体、行距与自动调整风险。
    建议先诊断，知道问题在哪再决定后续模式。
  · 排版固化：把每一页渲染成图片再放回 PPT，UOS 上和 Windows 上 100% 一致，
    但生成的文件不可再编辑。适合定稿、对外发布、重要汇报。
    需要本机装有 PowerPoint 或 WPS 演示（用它们渲染）。
  · 字体映射：保持文字可编辑，把缺失字体替换成 UOS 上已有的字体，
    同时自动修正固定磅值行距、锁定自动调整，减少串行/错位。
    适合还需要继续编辑的稿件。输出文件名默认加 _UOS 后缀。
  · 字体随行包：把 PPT 用到的字体文件和 UOS 安装脚本打包到一起带走，
    适合对方 UOS 机器可以安装字体的场景（注意字体版权）。

四、常见问题
  · 提示找不到 PowerPoint：排版固化依赖 Office 渲染；可以改用「字体映射」，
    或在装有 PowerPoint 的电脑上处理。
  · UOS 上打开提示字体缺失：先点右上角「导入 UOS 字体清单」，
    在 UOS 上用 fc-list 导出字体名保存为 txt 再导入，映射表里就能看到哪些替换字体确实存在。
  · 想自定义替换规则：在「字体映射」模式点「编辑映射表…」，修改后点确定，
    会保存到程序同目录的 mapping.user.json，下次启动自动生效。
  · 处理失败怎么办：日志区会给出中文原因；右键结果行可以打开所在文件夹查看产物。
  · 处理后的文件在哪里：看底部「输出目录」设置；勾选「与源文件同目录」时就在原文件旁边。

五、安全提示
  请只处理你本人拥有或已获得授权的文件；字体随行包仅限内部合规使用，
  请遵守相应字体的授权条款，不要分发无授权的字体文件。";
    }

    /// <summary>帮助对话框：优先读 exe 同级 assets\help.txt，再读内嵌资源，最后用内置文本。</summary>
    internal sealed class HelpDialog : Form
    {
        public HelpDialog()
        {
            UiTheme.StyleDialog(this);
            FluentDwm.Apply(this);
            Text = "使用帮助";
            ClientSize = new Size(800, 600);
            MinimumSize = new Size(640, 480);
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = true;
            FormBorderStyle = FormBorderStyle.Sizable;

            GlassScenePanel host = new GlassScenePanel();
            host.Dock = DockStyle.Fill;
            host.Padding = new Padding(12, 12, 12, 8);
            Controls.Add(host);

            RichTextBox box = new RichTextBox();
            box.Dock = DockStyle.Fill;
            box.ReadOnly = true;
            box.BorderStyle = BorderStyle.None;
            box.BackColor = UiTheme.FrameBed;
            box.ForeColor = UiTheme.TextMain;
            box.Font = UiTheme.Body;
            box.WordWrap = true;
            box.ScrollBars = RichTextBoxScrollBars.Vertical;
            box.DetectUrls = false;
            box.HideSelection = false;
            box.Text = LoadHelpText();
            box.HandleCreated += delegate { NativeTheme.ApplyDarkScrollbar(box); };
            host.Controls.Add(box);

            Panel footer = new Panel();
            footer.Dock = DockStyle.Bottom;
            footer.Height = 46;
            footer.BackColor = UiTheme.WindowBg;
            Controls.Add(footer);

            FlowLayoutPanel actions = new FlowLayoutPanel();
            actions.Dock = DockStyle.Right;
            actions.Width = 120;
            actions.FlowDirection = FlowDirection.RightToLeft;
            actions.WrapContents = false;
            actions.Padding = new Padding(0, 6, 12, 6);
            actions.BackColor = Color.Transparent;
            footer.Controls.Add(actions);

            Button btnClose = UiTheme.SecondaryButton("关闭", 88, 32);
            btnClose.DialogResult = DialogResult.OK;
            actions.Controls.Add(btnClose);
            AcceptButton = btnClose;
            CancelButton = btnClose;
        }

        /// <summary>帮助文本加载顺序：exe\assets\help.txt → 内嵌 assets.help.txt → 内置中文帮助。</summary>
        public static string LoadHelpText()
        {
            string text = null;
            try
            {
                string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "assets", "help.txt");
                if (File.Exists(path)) text = GuiUtil.ReadTextAuto(path);
            }
            catch (Exception) { text = null; }
            if (string.IsNullOrEmpty(text)) text = GuiUtil.GetEmbeddedText("assets.help.txt");
            if (string.IsNullOrEmpty(text)) text = GuiHelpTexts.Fallback;
            return text;
        }
    }

    /// <summary>关于对话框：版本、编译时间、运行环境与免责声明。</summary>
    internal sealed class AboutDialog : Form
    {
        private readonly string _envText;

        public AboutDialog()
        {
            UiTheme.StyleDialog(this);
            FluentDwm.Apply(this);
            Text = "关于";
            ClientSize = new Size(580, 528);

            Panel footer = new Panel();
            footer.Dock = DockStyle.Bottom;
            footer.Height = 52;
            footer.BackColor = UiTheme.WindowBg;
            Controls.Add(footer);

            FlowLayoutPanel actions = new FlowLayoutPanel();
            actions.Dock = DockStyle.Right;
            actions.Width = 300;
            actions.FlowDirection = FlowDirection.RightToLeft;
            actions.WrapContents = false;
            actions.Padding = new Padding(0, 10, 14, 10);
            actions.BackColor = Color.Transparent;
            footer.Controls.Add(actions);

            Button btnOk = UiTheme.SecondaryButton("确定", 88, 32);
            btnOk.DialogResult = DialogResult.OK;
            actions.Controls.Add(btnOk);
            AcceptButton = btnOk;
            CancelButton = btnOk;

            _envText = BuildEnvironmentText();
            Button btnCopy = UiTheme.SecondaryButton("复制环境信息", 120, 32);
            btnCopy.Click += delegate { CopyEnvironment(); };
            actions.Controls.Add(btnCopy);

            GlassRoot root = new GlassRoot();
            root.Dock = DockStyle.Fill;
            root.Padding = new Padding(24, 18, 24, 8);
            root.ColumnCount = 1;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            Controls.Add(root);
            root.BringToFront();

            AddRow(root, MakeTitle("PPT 到 UOS 兼容工具"));
            AddRow(root, MakeWrap("把 Windows 上制作的 PPT 处理成统信 UOS 上不串行、不错位、字体正确的版本。单文件免安装，全程离线。",
                UiTheme.Body, UiTheme.TextMuted));

            int major = 0;
            string version = "1.0.0";
            try
            {
                Version v = Assembly.GetExecutingAssembly().GetName().Version;
                if (v != null)
                {
                    major = v.Major;
                    string text = v.ToString();
                    if (text != "0.0.0.0") version = text;
                }
            }
            catch (Exception) { }
            string built = "";
            try
            {
                built = File.GetLastWriteTime(Application.ExecutablePath).ToString("yyyy-MM-dd HH:mm");
            }
            catch (Exception) { built = "未知"; }

            AddRow(root, MakeWrap("版本：" + version + (major == 0 ? "（开发构建）" : "") + "    编译时间：" + built,
                UiTheme.Body, UiTheme.TextMain));
            AddRow(root, MakeWrap(_envText, UiTheme.Small, UiTheme.TextMuted));
            AddRow(root, MakeSeparator());
            AddRow(root, MakeWrap("免责声明", UiTheme.BodyBold, UiTheme.TextMain));
            AddRow(root, MakeWrap("1. 请仅处理你本人拥有或已获得明确授权的文件；请勿用本工具处理他人版权内容。",
                UiTheme.Body, UiTheme.WarnFg));
            AddRow(root, MakeWrap("2. 「排版固化」会把每页转成图片，生成的文件不可再编辑；处理前请先备份原始文件。",
                UiTheme.Body, UiTheme.WarnFg));
            AddRow(root, MakeWrap("3. 「字体随行包」会收集字体文件，请遵守相应字体的授权条款，仅限合规的内部使用，不要对外分发无授权的字体。",
                UiTheme.Body, UiTheme.WarnFg));
            AddRow(root, MakeWrap("4. 本工具只读写你指定的 PPT 文件与输出目录，不联网、不上传任何数据。",
                UiTheme.Body, UiTheme.TextMuted));
        }

        private void CopyEnvironment()
        {
            try
            {
                Clipboard.SetText(_envText);
                MessageBox.Show(this, "环境信息已复制到剪贴板。", "关于",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "复制失败：" + ex.Message, "关于",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static string BuildEnvironmentText()
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("运行环境：.NET Framework ").Append(Environment.Version.ToString());
            sb.Append(" · ").Append(Environment.OSVersion.VersionString).Append("\r\n");
            string host = null;
            try { host = OfficeDetector.Detect(); }
            catch (Exception) { host = null; }
            sb.Append("Office 自动化：").Append(host == null ? "未检测到（排版固化不可用）" : host).Append("\r\n");
            string env = null;
            try { env = Engine.EnvironmentSummary(); }
            catch (Exception ex) { env = "无法读取（" + ex.Message + "）"; }
            if (!string.IsNullOrEmpty(env)) sb.Append("引擎：").Append(env);
            return sb.ToString();
        }

        private static void AddRow(TableLayoutPanel root, Control control)
        {
            int index = root.RowCount;
            root.RowCount = index + 1;
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            control.Margin = new Padding(0, 0, 0, 8);
            root.Controls.Add(control, 0, index);
        }

        private static Label MakeTitle(string text)
        {
            Label l = new Label();
            l.Text = text;
            l.Font = UiTheme.Title;
            l.ForeColor = UiTheme.Accent;
            l.AutoSize = true;
            l.BackColor = Color.Transparent;
            l.Margin = new Padding(0, 0, 0, 10);
            return l;
        }

        private static Label MakeWrap(string text, Font font, Color color)
        {
            Label l = new Label();
            l.Text = text;
            l.Font = font;
            l.ForeColor = color;
            l.AutoSize = true;
            l.BackColor = Color.Transparent;
            l.MaximumSize = new Size(524, 0);
            return l;
        }

        private static Panel MakeSeparator()
        {
            Panel p = new Panel();
            p.Height = 1;
            p.BackColor = UiTheme.Border;
            p.Margin = new Padding(0, 2, 0, 10);
            p.Dock = DockStyle.Top;
            return p;
        }
    }

    /// <summary>报告查看对话框：显示 FixReport 的纯文本版本，可另存为 HTML 或文本。</summary>
    internal sealed class ReportDialog : Form
    {
        private readonly FileResult _result;
        private readonly string _baseName;

        public ReportDialog(FileResult result)
        {
            _result = result ?? new FileResult();
            _baseName = BuildBaseName(_result);

            UiTheme.StyleDialog(this);
            FluentDwm.Apply(this);
            Text = "查看报告 - " + _baseName;
            ClientSize = new Size(820, 620);
            MinimumSize = new Size(620, 420);
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = true;

            Panel footer = new Panel();
            footer.Dock = DockStyle.Bottom;
            footer.Height = 52;
            footer.BackColor = UiTheme.WindowBg;
            Controls.Add(footer);

            FlowLayoutPanel actions = new FlowLayoutPanel();
            actions.Dock = DockStyle.Right;
            actions.Width = 420;
            actions.FlowDirection = FlowDirection.RightToLeft;
            actions.WrapContents = false;
            actions.Padding = new Padding(0, 10, 14, 10);
            actions.BackColor = Color.Transparent;
            footer.Controls.Add(actions);

            Button btnClose = UiTheme.SecondaryButton("关闭", 88, 32);
            btnClose.DialogResult = DialogResult.OK;
            actions.Controls.Add(btnClose);
            AcceptButton = btnClose;
            CancelButton = btnClose;

            Button btnHtml = UiTheme.SecondaryButton("另存为 HTML…", 124, 32);
            btnHtml.Click += delegate { SaveReport(".html"); };
            actions.Controls.Add(btnHtml);

            Button btnText = UiTheme.SecondaryButton("另存为文本…", 120, 32);
            btnText.Click += delegate { SaveReport(".txt"); };
            actions.Controls.Add(btnText);

            GlassScenePanel host = new GlassScenePanel();
            host.Dock = DockStyle.Fill;
            host.Padding = new Padding(12, 12, 12, 4);
            Controls.Add(host);
            host.BringToFront();

            RichTextBox box = new RichTextBox();
            box.Dock = DockStyle.Fill;
            box.ReadOnly = true;
            box.BorderStyle = BorderStyle.None;
            box.BackColor = UiTheme.FrameBed;
            box.ForeColor = UiTheme.TextMain;
            box.Font = UiTheme.Mono;
            box.WordWrap = false;
            box.ScrollBars = RichTextBoxScrollBars.Both;
            box.DetectUrls = false;
            box.HideSelection = false;
            box.Text = BuildReportText();
            box.HandleCreated += delegate { NativeTheme.ApplyDarkScrollbar(box); };
            host.Controls.Add(box);
        }

        private static string BuildBaseName(FileResult result)
        {
            try
            {
                if (result != null && result.Report != null && !string.IsNullOrEmpty(result.Report.FileName))
                    return result.Report.FileName;
                if (result != null && !string.IsNullOrEmpty(result.SourcePath))
                    return Path.GetFileName(result.SourcePath);
            }
            catch (Exception) { }
            return "报告";
        }

        private string BuildReportText()
        {
            try
            {
                if (_result.Report != null) return _result.Report.ToPlainText();
            }
            catch (Exception ex)
            {
                return "生成报告文本失败：" + ex.Message;
            }
            return "该文件没有生成报告内容。";
        }

        private void SaveReport(string extension)
        {
            string defaultName = _baseName + (extension == ".html" ? "_诊断报告.html" : "_诊断报告.txt");
            using (SaveFileDialog dlg = new SaveFileDialog())
            {
                dlg.Title = "保存报告";
                dlg.Filter = extension == ".html"
                    ? "HTML 文件 (*.html)|*.html|所有文件 (*.*)|*.*"
                    : "文本文件 (*.txt)|*.txt|所有文件 (*.*)|*.*";
                dlg.FileName = GuiUtil.SafeFileName(defaultName);
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    string content;
                    if (extension == ".html" && _result.Report != null) content = _result.Report.ToHtml();
                    else content = BuildReportText();
                    File.WriteAllText(dlg.FileName, content, new UTF8Encoding(false));
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "保存报告失败：" + ex.Message, "保存失败",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                MessageBox.Show(this, "报告已保存到：\n" + dlg.FileName, "保存完成",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
    }
}
