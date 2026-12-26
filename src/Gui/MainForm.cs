using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace PPTUOS
{
    /// <summary>
    /// 主窗口：选择模式 → 添加文件 → 设置输出 → 后台 STA 线程调用引擎 → 进度/日志/结果。
    /// 所有耗时操作都在后台线程执行，UI 通过 BeginInvoke 更新，保证界面永不冻结。
    /// </summary>
    public class MainForm : Form
    {
        private const int FrameBand = 6;

        [DllImport("user32.dll")]
        private static extern bool IsZoomed(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern IntPtr MonitorFromWindow(IntPtr hWnd, int flags);

        [DllImport("user32.dll")]
        private static extern bool GetMonitorInfo(IntPtr hMonitor, ref MonitorInfo info);

        [DllImport("user32.dll")]
        private static extern int GetSystemMetrics(int index);

        [StructLayout(LayoutKind.Sequential)]
        private struct NativePoint
        {
            public int X;
            public int Y;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct MinMaxInfo
        {
            public NativePoint Reserved;
            public NativePoint MaxSize;
            public NativePoint MaxPosition;
            public NativePoint MinTrackSize;
            public NativePoint MaxTrackSize;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct MonitorInfo
        {
            public int Size;
            public Rectangle Monitor;
            public Rectangle Work;
            public int Flags;
        }

        // ==================== 状态类型 ====================
        private enum RowState { Pending, Running, Success, Failed, Skipped }

        private sealed class FileRow
        {
            public string FullPath;
            public string FileName;
            public long SizeBytes;
            public int Pages = -1;
            public ListViewItem Item;
            public FileResult Result;
            public RowState State = RowState.Pending;
        }

        private sealed class BatchJob
        {
            public List<FileRow> Rows;
            public FixOptions Options;
            public FixMode Mode;
        }

        private const string SameDirPlaceholder = "（与源文件同目录）";

        private static readonly string[] ModeDescriptions = new string[]
        {
            "只扫描文件并生成报告，不修改任何内容。先看清字体缺失与排版风险，再决定后续处理方式。",
            "把每一页渲染成高清图片后写回 PPT，在 UOS 上显示与 Windows 完全一致；生成的文件不能再编辑。",
            "保持文字可编辑，把缺失字体替换成 UOS 已有字体，并自动修正行距与自动调整，减少串行、错位。",
            "把 PPT 用到的字体文件和 UOS 安装脚本打包带走，对方在 UOS 上安装字体后即可正常打开。",
            "用 PowerPoint 把用到的字体直接写进 PPT，对方不装字体也能正确显示，文字仍可编辑。"
        };

        private static readonly string[] ModeKickers = new string[]
        {
            "MODE 01 / 只读体检",
            "MODE 02 / 保真优先",
            "MODE 03 / 可编辑优先",
            "MODE 04 / 随文件带走",
            "MODE 05 / 写进文件"
        };

        private static readonly string[] ModeTitles = new string[]
        {
            "诊断", "排版固化", "字体映射", "字体随行包", "字体嵌入"
        };

        private static readonly string[] ModeHeadlines = new string[]
        {
            "先看清风险，再动手改",
            "把 PPT 原样搬进 UOS",
            "让文字在 UOS 里还能改",
            "把字体一起带走",
            "把字体写进 PPT"
        };

        private static readonly string[] ModeSubtitles = new string[]
        {
            "扫描字体缺失、固定行距与自动调整，输出可直接归档的 HTML 报告。",
            "先诊断字体与排版风险，再选保真固化或可编辑映射。",
            "替换缺失字体并修正行距与自动调整，保留文字可编辑。",
            "导出字体文件和 UOS 安装脚本，对方装好字体即可正常打开。",
            "用 PowerPoint 把字体写进文件，对方不装字体也能正确显示。"
        };

        private static readonly string[] ModeActions = new string[]
        {
            "体检", "固化", "映射", "打包", "嵌入"
        };

        private static readonly string[] ModeStartTexts = new string[]
        {
            "开始诊断", "开始固化", "开始映射", "生成字体包", "开始嵌入"
        };

        private static readonly string[] SupportedExtensions = new string[]
        {
            ".pptx", ".pptm"
        };

        // ==================== 数据状态 ====================
        private readonly string _exeDir;
        private readonly string _mappingPath;
        private readonly string _uosFontListPath;
        private readonly List<string> _startupWarnings = new List<string>();
        private readonly List<FileRow> _rows = new List<FileRow>();
        private readonly List<Control> _runControls = new List<Control>();

        private Dictionary<string, string> _mapping;
        private Dictionary<string, string> _builtinMapping;
        private List<string> _mappingUosFonts;
        private bool _mappingUserExists;
        private int _uosFontCount;
        private string _officeHost;
        private bool _officeAvailable;
        private bool _previewDemo;

        // ==================== 控件 ====================
        private FluentListView _filesList;
        private Control _emptyHint;
        private Panel _listHost;
        private TableLayoutPanel _filesLayout;
        private RowStyle _riskRowStyle;
        private RowStyle _retentionRowStyle;
        private FluentBanner _riskPanel;
        private ContextMenuStrip _itemMenu;
        private ToolStripMenuItem _menuOpenFile;
        private ToolStripMenuItem _menuOpenFolder;
        private ToolStripMenuItem _menuViewReport;
        private ToolStripMenuItem _menuRemove;

        private RadioButton[] _modeRadios;
        private Label _modeDesc;
        private KickerLabel _modeKicker;
        private Label _modeTitleBig;
        private int _currentModeIndex;

        private KickerLabel _headKicker;
        private Label _headTitle;
        private Label _headSub;
        private MetaBlock _metaOffice;
        private MetaBlock _metaFont;
        private MetaBlock _metaQueue;
        private SectionHeading _filesHeading;
        private Label _riskText;
        private Panel _retentionPanel;
        private Panel _idlePanel;
        private Panel _runPanel;
        private Label _runPercent;
        private Label _runStage;
        private Label _runFile;
        private Panel _logHost;
        private TableLayoutPanel _mainLayout;
        private SwissTitleBar _titleBar;
        private RowStyle _logRowStyle;
        private bool _logExpanded;
        private Button _logToggle;

        private Panel _optionsHost;
        private TableLayoutPanel[] _optionPanels;

        private RadioButton _rdoReportBeside;
        private RadioButton _rdoReportOut;

        private ComboBox _cboDpi;
        private RadioButton _rdoPng;
        private RadioButton _rdoJpg;
        private CheckBox _chkPdf;
        private CheckBox _chkTransitions;
        private CheckBox _chkAnimations;
        private CheckBox _chkFlattenBackup;
        private Panel _flattenWarn;

        private CheckBox _chkFixSpacing;
        private CheckBox _chkLockAutoFit;
        private ComboBox _cboSingleFamily;
        private Button _btnEditMapping;
        private Label _lblMappingSummary;
        private FluentInput _txtSuffix;
        private CheckBox _chkRemapBackup;
        private Label _lblUosRemap;

        private RadioButton _rdoPackMissing;
        private RadioButton _rdoPackAll;
        private Label _lblUosPack;

        private FluentInput _txtOutDir;
        private Button _btnBrowseOut;
        private CheckBox _chkSameDir;
        private CheckBox _chkEmbedRemap;
        private Label _lblEmbedInfo;
        private Button _btnStart;
        private Button _btnCancel;
        private FluentProgress _progress;
        private Label _lblStage;
        private Label _lblStatus;
        private LogBox _log;

        private Button _btnImportFonts;
        private Button _btnAddFiles;
        private Button _btnAddFolder;
        private Button _btnRemove;
        private Button _btnClear;
        private Button _btnCopyLog;
        private Button _btnClearLog;

        // ==================== 运行状态 ====================
        private bool _running;
        private volatile bool _cancelRequested;
        private BatchJob _job;
        private Stopwatch _runStopwatch;
        private long _runElapsedMs;
        private int _currentFileIndex;
        private int _totalFiles;

        private enum LogLevel { Info, Success, Warn, Error }

        // ==================== 构造 ====================
        public MainForm()
        {
            _exeDir = AppDomain.CurrentDomain.BaseDirectory;
            _mappingPath = Path.Combine(_exeDir, "mapping.user.json");
            _uosFontListPath = Path.Combine(_exeDir, "uos_fonts.user.txt");

            LoadState();
            BuildUi();
            BuildItemMenu();
            SelectMode(0);
            ApplyPreviewEnvironment();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            FluentDwm.Apply(this);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.Style |= 0x00020000 | 0x00010000 | 0x00040000;
                return cp;
            }
        }

        protected override void WndProc(ref Message m)
        {
            const int WmGetMinMaxInfo = 0x0024;
            const int WmNcCalcSize = 0x0083;
            const int WmNcHitTest = 0x0084;
            if (m.Msg == WmGetMinMaxInfo)
            {
                ApplyMaximizedWorkArea(m.LParam);
                m.Result = IntPtr.Zero;
                return;
            }
            if (m.Msg == WmNcCalcSize && m.WParam != IntPtr.Zero && !IsZoomed(Handle))
            {
                m.Result = IntPtr.Zero;
                return;
            }
            if (m.Msg == WmNcHitTest && !IsZoomed(Handle))
            {
                long lp = m.LParam.ToInt64();
                int sx = unchecked((short)(lp & 0xFFFF));
                int sy = unchecked((short)((lp >> 16) & 0xFFFF));
                Point p = PointToClient(new Point(sx, sy));
                bool left = p.X < FrameBand;
                bool right = p.X >= ClientSize.Width - FrameBand;
                bool top = p.Y < FrameBand;
                bool bottom = p.Y >= ClientSize.Height - FrameBand;
                int ht = 0;
                if (top && left) ht = 13;
                else if (top && right) ht = 14;
                else if (bottom && left) ht = 16;
                else if (bottom && right) ht = 17;
                else if (left) ht = 10;
                else if (right) ht = 11;
                else if (top) ht = 12;
                else if (bottom) ht = 15;
                if (ht != 0)
                {
                    m.Result = new IntPtr(ht);
                    return;
                }
            }
            base.WndProc(ref m);
        }

        private void ApplyMaximizedWorkArea(IntPtr lParam)
        {
            if (lParam == IntPtr.Zero) return;
            MinMaxInfo info = (MinMaxInfo)Marshal.PtrToStructure(lParam, typeof(MinMaxInfo));
            IntPtr monitor = MonitorFromWindow(Handle, 2);
            MonitorInfo mi = new MonitorInfo();
            mi.Size = Marshal.SizeOf(typeof(MonitorInfo));
            if (monitor != IntPtr.Zero && GetMonitorInfo(monitor, ref mi))
            {
                int frameX = GetSystemMetrics(32) + GetSystemMetrics(92);
                int frameY = GetSystemMetrics(33) + GetSystemMetrics(92);
                info.MaxPosition.X = mi.Work.Left - frameX;
                info.MaxPosition.Y = mi.Work.Top - frameY;
                info.MaxSize.X = mi.Work.Width + frameX * 2;
                info.MaxSize.Y = mi.Work.Height + frameY * 2;
                if (info.MaxTrackSize.X < info.MaxSize.X) info.MaxTrackSize.X = info.MaxSize.X;
                if (info.MaxTrackSize.Y < info.MaxSize.Y) info.MaxTrackSize.Y = info.MaxSize.Y;
                Marshal.StructureToPtr(info, lParam, false);
            }
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            bool maximized = WindowState == FormWindowState.Maximized;
            Padding = maximized ? new Padding(0) : new Padding(FrameBand);
            BackColor = UiTheme.Paper;
            if (_titleBar != null) _titleBar.SyncWindowState();
            InvalidateFrame();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            if (WindowState == FormWindowState.Maximized) return;
            int w = ClientSize.Width;
            int h = ClientSize.Height;
            if (w < FrameBand * 2 || h < FrameBand * 2) return;
            int inset = FrameBand - 1;
            using (SolidBrush brush = new SolidBrush(UiTheme.LineStrong))
            {
                e.Graphics.FillRectangle(brush, inset, inset, w - inset * 2, 1);
                e.Graphics.FillRectangle(brush, inset, h - inset - 1, w - inset * 2, 1);
                e.Graphics.FillRectangle(brush, inset, inset, 1, h - inset * 2);
                e.Graphics.FillRectangle(brush, w - inset - 1, inset, 1, h - inset * 2);
            }
        }

        private void InvalidateFrame()
        {
            int w = ClientSize.Width;
            int h = ClientSize.Height;
            if (w <= 0 || h <= 0) return;
            int band = FrameBand + 1;
            Invalidate(new Rectangle(0, 0, w, Math.Min(band, h)));
            Invalidate(new Rectangle(0, Math.Max(0, h - band), w, Math.Min(band, h)));
            Invalidate(new Rectangle(0, 0, Math.Min(band, w), h));
            Invalidate(new Rectangle(Math.Max(0, w - band), 0, Math.Min(band, w), h));
        }

        // ==================== 启动数据加载 ====================
        private void LoadState()
        {
            _builtinMapping = GuiJson.LoadBuiltinMapping(out _mappingUosFonts);
            _mapping = _builtinMapping;
            _mappingUserExists = false;

            if (File.Exists(_mappingPath))
            {
                try
                {
                    List<string> fonts;
                    Dictionary<string, string> userMap = GuiJson.LoadMappingFile(_mappingPath, out fonts);
                    if (userMap != null && userMap.Count > 0)
                    {
                        _mapping = userMap;
                        _mappingUosFonts = fonts;
                        _mappingUserExists = true;
                    }
                }
                catch (Exception ex)
                {
                    _startupWarnings.Add("mapping.user.json 读取失败，已改用内置映射表（" + ex.Message + "）");
                }
            }

            try
            {
                _officeHost = OfficeDetector.Detect();
                _officeAvailable = !string.IsNullOrEmpty(_officeHost);
            }
            catch (Exception)
            {
                _officeHost = null;
                _officeAvailable = false;
            }

            _uosFontCount = 0;
            if (File.Exists(_uosFontListPath))
            {
                try
                {
                    List<string> fonts = GuiJson.ParseFontList(GuiUtil.ReadTextAuto(_uosFontListPath));
                    _uosFontCount = fonts.Count;
                }
                catch (Exception ex)
                {
                    _startupWarnings.Add("uos_fonts.user.txt 读取失败（" + ex.Message + "）");
                }
            }
        }

        // ==================== 界面构建 ====================
        private void BuildUi()
        {
            SuspendLayout();
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = UiTheme.Body;
            BackColor = UiTheme.WindowBg;
            ForeColor = UiTheme.TextMain;
            Text = "PPT 到 UOS 兼容工具";
            FormBorderStyle = FormBorderStyle.None;
            ClientSize = new Size(1192, 820);
            MinimumSize = new Size(1132, 780);
            StartPosition = FormStartPosition.CenterScreen;
            DoubleBuffered = true;
            KeyPreview = true;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); }
            catch (Exception) { }

            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.Padding = new Padding(0);
            root.Margin = new Padding(0);
            root.BackColor = UiTheme.Paper;
            root.ColumnCount = 2;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 232F));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowCount = 1;
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            root.Controls.Add(BuildSidebar(), 0, 0);
            root.Controls.Add(BuildMain(), 1, 0);

            TableLayoutPanel shell = new TableLayoutPanel();
            shell.Dock = DockStyle.Fill;
            shell.Padding = new Padding(0);
            shell.Margin = new Padding(0);
            shell.BackColor = UiTheme.Paper;
            shell.ColumnCount = 1;
            shell.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            shell.RowCount = 2;
            shell.RowStyles.Add(new RowStyle(SizeType.Absolute, 52F));
            shell.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            _titleBar = new SwissTitleBar();
            _titleBar.Dock = DockStyle.Fill;
            _titleBar.Margin = new Padding(0);
            shell.Controls.Add(_titleBar, 0, 0);
            shell.Controls.Add(root, 0, 1);
            Controls.Add(shell);

            ResumeLayout(true);
        }

        private Control BuildSidebar()
        {
            SwissSidebar bar = new SwissSidebar();
            bar.Dock = DockStyle.Fill;

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.Margin = new Padding(0);
            layout.BackColor = UiTheme.Night;
            layout.ColumnCount = 1;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.RowCount = 11;
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 96F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            for (int i = 0; i < 5; i++) layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 66F));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 114F));
            bar.Controls.Add(layout);

            Panel brand = new Panel();
            brand.Dock = DockStyle.Fill;
            brand.BackColor = UiTheme.Night;
            FluentLogo logo = new FluentLogo();
            logo.Location = new Point(22, 24);
            brand.Controls.Add(logo);
            Label name = UiTheme.MakeLabel("PPTUOS", new Font(UiTheme.FamilyName, 15F, FontStyle.Bold), UiTheme.Paper);
            name.Location = new Point(64, 18);
            brand.Controls.Add(name);
            Label tag = UiTheme.MakeLabel("WORKBENCH", UiTheme.Micro, Color.FromArgb(0x88, 0x88, 0x88));
            tag.Location = new Point(66, 44);
            brand.Controls.Add(tag);
            layout.Controls.Add(brand, 0, 0);

            Panel modeCaption = new Panel();
            modeCaption.Dock = DockStyle.Fill;
            modeCaption.BackColor = UiTheme.Night;
            modeCaption.Paint += delegate (object s, PaintEventArgs e)
            {
                FluentDraw.DrawHLine(e.Graphics, Color.FromArgb(0x3A, 0x3A, 0x3A), 22, modeCaption.Width - 18, modeCaption.Height - 10);
            };
            Label modeLabel = UiTheme.MakeLabel("处理方式 / MODE", UiTheme.Micro, Color.FromArgb(0x8A, 0x8A, 0x8A));
            modeLabel.Location = new Point(22, 2);
            modeCaption.Controls.Add(modeLabel);
            layout.Controls.Add(modeCaption, 0, 1);

            string[] numbers = new string[] { "01", "02", "03", "04", "05" };
            string[] titles = new string[] { "诊断", "排版固化", "字体映射", "字体随行包", "字体嵌入" };
            string[] subs = new string[]
            {
                "只读扫描，生成风险报告",
                "整页转图，百分之百保真",
                "改写 OOXML，保留可编辑",
                "导出字体与安装脚本",
                "写进 PPT，对方不装也能看"
            };
            _modeRadios = new RadioButton[5];
            for (int i = 0; i < 5; i++)
            {
                SwissModeTab tab = new SwissModeTab();
                tab.Dock = DockStyle.Fill;
                tab.Margin = new Padding(0);
                tab.Number = numbers[i];
                tab.TitleText = titles[i];
                tab.Subtitle = subs[i];
                tab.Text = titles[i];
                tab.Checked = (i == 0);
                int index = i;
                tab.CheckedChanged += delegate
                {
                    if (tab.Checked && _currentModeIndex != index) SelectMode(index);
                };
                layout.Controls.Add(tab, 0, 2 + i);
                _modeRadios[i] = tab;
                _runControls.Add(tab);
            }

            Panel spacer = new Panel();
            spacer.Dock = DockStyle.Fill;
            spacer.BackColor = UiTheme.Night;
            layout.Controls.Add(spacer, 0, 7);

            Panel statusLine = new Panel();
            statusLine.Dock = DockStyle.Fill;
            statusLine.BackColor = UiTheme.Night;
            Label state = UiTheme.MakeLabel("● 离线运行 · 不上传", UiTheme.Micro, Color.FromArgb(0xA8, 0xA8, 0xA8));
            state.Location = new Point(22, 9);
            statusLine.Controls.Add(state);
            layout.Controls.Add(statusLine, 0, 8);

            Panel bottom = new Panel();
            bottom.Dock = DockStyle.Fill;
            bottom.BackColor = UiTheme.Night;

            _btnImportFonts = SidebarLink("导入 UOS 字体清单  ↗", 0, delegate { ImportUosFontList(); });
            bottom.Controls.Add(_btnImportFonts);

            Panel env = new Panel();
            env.Location = new Point(0, 28);
            env.Size = new Size(232, 26);
            env.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            env.BackColor = UiTheme.Night;
            Label envLabel = UiTheme.MakeLabel("环境检测", UiTheme.Small, Color.FromArgb(0x9A, 0x9A, 0x9A));
            envLabel.Location = new Point(22, 5);
            env.Controls.Add(envLabel);
            Label envValue = UiTheme.MakeLabel(_officeAvailable ? _officeHost : "不可用", UiTheme.Small, _officeAvailable ? UiTheme.Paper : UiTheme.Signal);
            envValue.AutoSize = false;
            envValue.TextAlign = ContentAlignment.MiddleRight;
            envValue.Location = new Point(112, 4);
            envValue.Size = new Size(98, 18);
            env.Controls.Add(envValue);
            bottom.Controls.Add(env);

            Label help = SidebarLabel("帮助与关于  ?", 56);
            help.Click += delegate { ShowHelp(); };
            bottom.Controls.Add(help);

        Label version = UiTheme.MakeLabel("V 2.0.0  ·  OFFLINE  ·  MIT", UiTheme.Micro, Color.FromArgb(0x6A, 0x6A, 0x6A));
            version.Location = new Point(22, 92);
            bottom.Controls.Add(version);
            layout.Controls.Add(bottom, 0, 9);
            return bar;
        }

        private static Button SidebarLink(string text, int top, EventHandler click)
        {
            FluentButton button = new FluentButton();
            button.Text = text;
            button.ButtonStyle = FluentButtonStyle.Subtle;
            button.TextLeft = true;
            button.Font = UiTheme.Small;
            button.ForeColor = Color.FromArgb(0xD0, 0xD0, 0xD0);
            button.BackColor = Color.Transparent;
            button.Location = new Point(0, top);
            button.Size = new Size(232, 26);
            button.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            button.Click += click;
            return button;
        }

        private static Label SidebarLabel(string text, int top)
        {
            Label label = new Label();
            label.Text = text;
            label.Font = UiTheme.Small;
            label.ForeColor = Color.FromArgb(0x9A, 0x9A, 0x9A);
            label.BackColor = Color.Transparent;
            label.AutoSize = false;
            label.TextAlign = ContentAlignment.MiddleLeft;
            label.Padding = new Padding(22, 0, 0, 0);
            label.Location = new Point(0, top);
            label.Size = new Size(232, 26);
            label.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            label.Cursor = Cursors.Hand;
            return label;
        }

        private Control BuildMain()
        {
            TableLayoutPanel main = new TableLayoutPanel();
            main.Dock = DockStyle.Fill;
            main.Margin = new Padding(0);
            main.BackColor = UiTheme.Paper;
            main.ColumnCount = 1;
            main.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            main.RowCount = 2;
            main.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            _logRowStyle = new RowStyle(SizeType.Absolute, 36F);
            main.RowStyles.Add(_logRowStyle);
            _mainLayout = main;

            TableLayoutPanel body = new TableLayoutPanel();
            body.Dock = DockStyle.Fill;
            body.Margin = new Padding(0);
            body.BackColor = UiTheme.Paper;
            body.ColumnCount = 2;
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60F));
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40F));
            body.RowCount = 2;
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 118F));
            body.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            Control header = BuildWorkHeader();
            body.Controls.Add(header, 0, 0);
            body.SetColumnSpan(header, 2);

            Panel left = new Panel();
            left.Dock = DockStyle.Fill;
            left.Margin = new Padding(0);
            left.Padding = new Padding(26, 0, 18, 0);
            left.BackColor = UiTheme.Paper;
            left.Controls.Add(BuildFilesSection());

            SwissRightRail right = new SwissRightRail();
            right.Dock = DockStyle.Fill;
            right.Margin = new Padding(0);
            right.Padding = new Padding(22, 0, 22, 0);
            right.Controls.Add(BuildRightColumn());

            body.Controls.Add(left, 0, 1);
            body.Controls.Add(right, 1, 1);
            main.Controls.Add(body, 0, 0);
            main.Controls.Add(BuildLogSection(), 0, 1);
            return main;
        }

        private Control BuildWorkHeader()
        {
            Panel header = new Panel();
            header.Dock = DockStyle.Fill;
            header.BackColor = UiTheme.Paper;
            header.Padding = new Padding(26, 0, 22, 0);

            _headKicker = new KickerLabel();
            _headKicker.Text = "WORKBENCH / 转换工作台";
            _headKicker.Location = new Point(26, 2);
            _headKicker.Size = new Size(360, 18);
            header.Controls.Add(_headKicker);

            _headTitle = new Label();
            _headTitle.Text = "把 PPT 原样搬进 UOS";
            _headTitle.Font = UiTheme.Display;
            _headTitle.ForeColor = UiTheme.Ink;
            _headTitle.BackColor = Color.Transparent;
            _headTitle.AutoSize = false;
            _headTitle.Location = new Point(23, 22);
            _headTitle.Size = new Size(500, 46);
            _headTitle.TextAlign = ContentAlignment.MiddleLeft;
            header.Controls.Add(_headTitle);

            _headSub = new Label();
            _headSub.Text = "先诊断字体与排版风险，再选保真固化或可编辑映射。";
            _headSub.Font = UiTheme.Subtitle;
            _headSub.ForeColor = UiTheme.TextMuted;
            _headSub.BackColor = Color.Transparent;
            _headSub.AutoSize = false;
            _headSub.Location = new Point(26, 70);
            _headSub.Size = new Size(560, 22);
            _headSub.TextAlign = ContentAlignment.MiddleLeft;
            header.Controls.Add(_headSub);

            FlowLayoutPanel meta = new FlowLayoutPanel();
            meta.Dock = DockStyle.Right;
            meta.Width = 378;
            meta.Height = 62;
            meta.FlowDirection = FlowDirection.LeftToRight;
            meta.WrapContents = false;
            meta.BackColor = UiTheme.Paper;
            meta.Padding = new Padding(0, 6, 0, 0);

            _metaOffice = new MetaBlock();
            _metaOffice.Caption = "OFFICE";
            _metaOffice.Value = _officeAvailable ? _officeHost + " 可用" : "未检测到";
            _metaOffice.Size = new Size(126, 48);
            _metaOffice.Margin = new Padding(0);
            meta.Controls.Add(_metaOffice);

            _metaFont = new MetaBlock();
            _metaFont.Caption = "FONT MAP";
            _metaFont.Value = _mapping == null ? "-" : _mapping.Count + " 项映射";
            _metaFont.Divider = true;
            _metaFont.Size = new Size(126, 48);
            _metaFont.Margin = new Padding(0);
            meta.Controls.Add(_metaFont);

            _metaQueue = new MetaBlock();
            _metaQueue.Caption = "QUEUE";
            _metaQueue.Value = "0 个文件";
            _metaQueue.Divider = true;
            _metaQueue.Size = new Size(126, 48);
            _metaQueue.Margin = new Padding(0);
            meta.Controls.Add(_metaQueue);

            header.Controls.Add(meta);
            return header;
        }

        private Control BuildRightColumn()
        {
            Panel host = new Panel();
            host.Dock = DockStyle.Fill;
            host.BackColor = UiTheme.Paper;

            _idlePanel = new Panel();
            _idlePanel.Dock = DockStyle.Fill;
            _idlePanel.BackColor = UiTheme.Paper;
            host.Controls.Add(_idlePanel);

            TableLayoutPanel idle = new TableLayoutPanel();
            idle.Dock = DockStyle.Fill;
            idle.Margin = new Padding(0);
            idle.BackColor = UiTheme.Paper;
            idle.ColumnCount = 1;
            idle.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            idle.RowCount = 5;
            idle.RowStyles.Add(new RowStyle(SizeType.Absolute, 138F));
            idle.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            idle.RowStyles.Add(new RowStyle(SizeType.Absolute, 92F));
            idle.RowStyles.Add(new RowStyle(SizeType.Absolute, 58F));
            idle.RowStyles.Add(new RowStyle(SizeType.Absolute, 18F));
            _idlePanel.Controls.Add(idle);

            idle.Controls.Add(BuildModeHeader(), 0, 0);
            idle.Controls.Add(BuildOptionsHost(), 0, 1);
            idle.Controls.Add(BuildOutputSection(), 0, 2);
            idle.Controls.Add(BuildStartSection(), 0, 3);

            Label foot = UiTheme.MakeLabel("全程离线 · 不上传任何文件 · 可随时取消", UiTheme.Micro, UiTheme.MutedLight);
            foot.Dock = DockStyle.Fill;
            foot.TextAlign = ContentAlignment.MiddleCenter;
            idle.Controls.Add(foot, 0, 4);

            _runPanel = BuildRunPanel();
            _runPanel.Dock = DockStyle.Fill;
            _runPanel.Visible = false;
            host.Controls.Add(_runPanel);
            return host;
        }

        private Control BuildModeHeader()
        {
            Panel panel = new Panel();
            panel.Dock = DockStyle.Fill;
            panel.BackColor = UiTheme.Paper;
            panel.Padding = new Padding(0);

            SectionHeading heading = new SectionHeading();
            heading.Number = "02";
            heading.Caption = "处理选项";
            heading.Note = "按当前模式";
            heading.Location = new Point(0, 0);
            heading.Size = new Size(326, 26);
            heading.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            panel.Controls.Add(heading);

            _modeKicker = new KickerLabel();
            _modeKicker.Location = new Point(0, 32);
            _modeKicker.Size = new Size(320, 18);
            panel.Controls.Add(_modeKicker);

            _modeTitleBig = new Label();
            _modeTitleBig.Text = "诊断";
            _modeTitleBig.Font = new Font(UiTheme.FamilyName, 20F, FontStyle.Bold);
            _modeTitleBig.ForeColor = UiTheme.Ink;
            _modeTitleBig.BackColor = Color.Transparent;
            _modeTitleBig.AutoSize = false;
            _modeTitleBig.Location = new Point(-2, 50);
            _modeTitleBig.Size = new Size(330, 34);
            _modeTitleBig.TextAlign = ContentAlignment.MiddleLeft;
            panel.Controls.Add(_modeTitleBig);

            _modeDesc = new Label();
            _modeDesc.Text = ModeDescriptions[0];
            _modeDesc.Font = UiTheme.Small;
            _modeDesc.ForeColor = UiTheme.TextMuted;
            _modeDesc.BackColor = Color.Transparent;
            _modeDesc.AutoSize = false;
            _modeDesc.Location = new Point(0, 86);
            _modeDesc.Size = new Size(326, 46);
            panel.Controls.Add(_modeDesc);
            return panel;
        }

        private Control BuildOptionsHost()
        {
            _optionsHost = new Panel();
            _optionsHost.Dock = DockStyle.Fill;
            _optionsHost.BackColor = UiTheme.Paper;
            _optionsHost.AutoScroll = true;
            _optionsHost.Padding = new Padding(0, 2, 2, 0);
            _optionsHost.HandleCreated += delegate { NativeTheme.ApplyDarkScrollbar(_optionsHost); };
            _runControls.Add(_optionsHost);

            _optionPanels = new TableLayoutPanel[5];
            _optionPanels[0] = BuildDiagnosePanel();
            _optionPanels[1] = BuildFlattenPanel();
            _optionPanels[2] = BuildRemapPanel();
            _optionPanels[3] = BuildFontPackPanel();
            _optionPanels[4] = BuildEmbedPanel();
            for (int i = 0; i < _optionPanels.Length; i++)
            {
                _optionPanels[i].Visible = (i == 0);
                _optionsHost.Controls.Add(_optionPanels[i]);
            }
            return _optionsHost;
        }

        private Control BuildOutputSection()
        {
            TableLayoutPanel panel = new TableLayoutPanel();
            panel.Dock = DockStyle.Fill;
            panel.BackColor = UiTheme.Paper;
            panel.Padding = new Padding(0, 4, 0, 0);
            panel.ColumnCount = 1;
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            panel.RowCount = 3;
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            panel.Margin = new Padding(0);

            SectionHeading heading = new SectionHeading();
            heading.Number = "03";
            heading.Caption = "输出";
            heading.Note = "默认与源文件同目录";
            heading.Dock = DockStyle.Fill;
            heading.Margin = new Padding(0);
            panel.Controls.Add(heading, 0, 0);

            TableLayoutPanel row = new TableLayoutPanel();
            row.Dock = DockStyle.Fill;
            row.Margin = new Padding(0);
            row.BackColor = UiTheme.Paper;
            row.ColumnCount = 2;
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 72F));
            row.RowCount = 1;
            row.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            _txtOutDir = new FluentInput();
            _txtOutDir.Dock = DockStyle.Fill;
            _txtOutDir.Font = UiTheme.Body;
            _txtOutDir.Margin = new Padding(0, 3, 8, 3);
            _txtOutDir.Text = SameDirPlaceholder;
            _txtOutDir.Enabled = false;
            row.Controls.Add(_txtOutDir, 0, 0);

            _btnBrowseOut = UiTheme.SecondaryButton("浏览", 64, 28);
            _btnBrowseOut.Dock = DockStyle.Fill;
            _btnBrowseOut.Margin = new Padding(0, 3, 0, 3);
            _btnBrowseOut.Click += delegate { BrowseOutputDir(); };
            row.Controls.Add(_btnBrowseOut, 1, 0);
            panel.Controls.Add(row, 0, 1);

            _chkSameDir = MakeCheck("与源文件同目录（推荐）", true);
            _chkSameDir.Dock = DockStyle.Fill;
            _chkSameDir.Margin = new Padding(0);
            _chkSameDir.CheckedChanged += delegate { UpdateOutputControls(); };
            panel.Controls.Add(_chkSameDir, 0, 2);

            _runControls.Add(_txtOutDir);
            _runControls.Add(_btnBrowseOut);
            _runControls.Add(_chkSameDir);
            return panel;
        }

        private Control BuildStartSection()
        {
            Panel panel = new Panel();
            panel.Dock = DockStyle.Fill;
            panel.BackColor = UiTheme.Paper;
            panel.Padding = new Padding(0, 4, 0, 4);

            _btnStart = UiTheme.PrimaryButton("开始处理", 320, 48);
            FluentButton start = _btnStart as FluentButton;
            if (start != null)
            {
                start.ArrowRight = true;
                start.Glyph = null;
            }
            _btnStart.Dock = DockStyle.Fill;
            _btnStart.Click += delegate { StartProcessing(); };
            panel.Controls.Add(_btnStart);
            return panel;
        }

        private Panel BuildRunPanel()
        {
            Panel panel = new Panel();
            panel.BackColor = UiTheme.Paper;

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.Margin = new Padding(0);
            layout.ColumnCount = 1;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.RowCount = 10;
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 22F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 52F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 18F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 24F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 64F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 116F));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 46F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 20F));
            panel.Controls.Add(layout);

            KickerLabel kicker = new KickerLabel();
            kicker.Text = "RUNNING / 实时进度";
            kicker.Dock = DockStyle.Fill;
            kicker.Margin = new Padding(0);
            layout.Controls.Add(kicker, 0, 0);

            _runPercent = new Label();
            _runPercent.Text = "0%";
            _runPercent.Font = new Font(UiTheme.FamilyName, 30F, FontStyle.Bold);
            _runPercent.ForeColor = UiTheme.Signal;
            _runPercent.BackColor = Color.Transparent;
            _runPercent.AutoSize = false;
            _runPercent.Dock = DockStyle.Fill;
            _runPercent.Margin = new Padding(-2, 0, 0, 0);
            _runPercent.TextAlign = ContentAlignment.MiddleLeft;
            layout.Controls.Add(_runPercent, 0, 1);

            _runStage = new Label();
            _runStage.Text = "等待开始";
            _runStage.Font = UiTheme.Small;
            _runStage.ForeColor = UiTheme.TextMuted;
            _runStage.BackColor = Color.Transparent;
            _runStage.AutoSize = false;
            _runStage.Dock = DockStyle.Fill;
            _runStage.Margin = new Padding(0);
            _runStage.TextAlign = ContentAlignment.MiddleLeft;
            layout.Controls.Add(_runStage, 0, 2);

            _progress = new FluentProgress();
            _progress.Minimum = 0;
            _progress.Maximum = 100;
            _progress.Dock = DockStyle.Fill;
            _progress.Margin = new Padding(0, 4, 0, 4);
            layout.Controls.Add(_progress, 0, 3);

            Panel rule = new Panel();
            rule.Dock = DockStyle.Fill;
            rule.Margin = new Padding(0, 12, 0, 11);
            rule.BackColor = UiTheme.Line;
            layout.Controls.Add(rule, 0, 4);

            _runFile = new Label();
            _runFile.Text = "尚未开始";
            _runFile.Font = UiTheme.BodyBold;
            _runFile.ForeColor = UiTheme.Ink;
            _runFile.BackColor = Color.Transparent;
            _runFile.AutoSize = false;
            _runFile.Dock = DockStyle.Fill;
            _runFile.Margin = new Padding(0);
            _runFile.TextAlign = ContentAlignment.MiddleLeft;
            layout.Controls.Add(_runFile, 0, 5);

            _lblStage = new Label();
            _lblStage.Text = "等待开始";
            _lblStage.Font = UiTheme.Small;
            _lblStage.ForeColor = UiTheme.TextMuted;
            _lblStage.BackColor = Color.Transparent;
            _lblStage.AutoSize = false;
            _lblStage.Dock = DockStyle.Fill;
            _lblStage.Margin = new Padding(0);
            layout.Controls.Add(_lblStage, 0, 6);

            TableLayoutPanel settings = new TableLayoutPanel();
            settings.Dock = DockStyle.Fill;
            settings.Margin = new Padding(0, 10, 0, 0);
            settings.BackColor = UiTheme.Paper;
            settings.ColumnCount = 2;
            settings.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            settings.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            settings.RowCount = 3;
            settings.RowStyles.Add(new RowStyle(SizeType.Absolute, 22F));
            settings.RowStyles.Add(new RowStyle(SizeType.Absolute, 40F));
            settings.RowStyles.Add(new RowStyle(SizeType.Absolute, 40F));

            Label settingsTitle = UiTheme.MakeLabel("本文件设置", UiTheme.SmallBold, UiTheme.TextMuted);
            settingsTitle.Dock = DockStyle.Fill;
            settingsTitle.Margin = new Padding(0);
            settings.Controls.Add(settingsTitle, 0, 0);
            settings.SetColumnSpan(settingsTitle, 2);

            settings.Controls.Add(MakeMeta("DPI", "150"), 0, 1);
            settings.Controls.Add(MakeMeta("FORMAT", "PNG 无损"), 1, 1);
            settings.Controls.Add(MakeMeta("MOTION", "保留"), 0, 2);
            settings.Controls.Add(MakeMeta("PDF", "同步导出"), 1, 2);
            layout.Controls.Add(settings, 0, 7);

            _btnCancel = UiTheme.SecondaryButton("取消剩余任务", 320, 46);
            _btnCancel.Dock = DockStyle.Fill;
            _btnCancel.Margin = new Padding(0);
            _btnCancel.Enabled = false;
            _btnCancel.Click += delegate { RequestCancel(); };
            layout.Controls.Add(_btnCancel, 0, 9);

            Label foot = UiTheme.MakeLabel("取消后，已完成文件的产物不会被删除", UiTheme.Micro, UiTheme.MutedLight);
            foot.AutoSize = false;
            foot.Dock = DockStyle.Fill;
            foot.Margin = new Padding(0);
            foot.TextAlign = ContentAlignment.MiddleCenter;
            layout.Controls.Add(foot, 0, 10);
            return panel;
        }

        private static MetaBlock MakeMeta(string caption, string value)
        {
            MetaBlock meta = new MetaBlock();
            meta.Caption = caption;
            meta.Value = value;
            meta.Dock = DockStyle.Fill;
            meta.Margin = new Padding(0);
            return meta;
        }

        private Control BuildLogSection()
        {
            TableLayoutPanel section = new TableLayoutPanel();
            section.Dock = DockStyle.Fill;
            section.Margin = new Padding(0);
            section.BackColor = UiTheme.Paper;
            section.ColumnCount = 1;
            section.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            section.RowCount = 2;
            section.RowStyles.Add(new RowStyle(SizeType.Absolute, 35F));
            section.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            Panel barPanel = new Panel();
            barPanel.Dock = DockStyle.Fill;
            barPanel.Margin = new Padding(0);
            barPanel.BackColor = UiTheme.Paper;
            barPanel.Paint += delegate (object s, PaintEventArgs e)
            {
                FluentDraw.DrawHLine(e.Graphics, UiTheme.Line, 26, barPanel.Width - 26, 0);
            };

            Label title = UiTheme.MakeLabel("运行日志", UiTheme.SmallBold, UiTheme.TextMain);
            title.Location = new Point(26, 9);
            barPanel.Controls.Add(title);

            _lblStatus = new Label();
            _lblStatus.Text = "就绪：请添加 .pptx / .pptm 文件后开始处理。";
            _lblStatus.Font = UiTheme.Small;
            _lblStatus.ForeColor = UiTheme.TextMuted;
            _lblStatus.BackColor = UiTheme.Paper;
            _lblStatus.AutoSize = false;
            _lblStatus.AutoEllipsis = true;
            _lblStatus.TextAlign = ContentAlignment.MiddleLeft;
            _lblStatus.Location = new Point(82, 8);
            _lblStatus.Size = new Size(420, 20);
            _lblStatus.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            barPanel.Controls.Add(_lblStatus);

            FlowLayoutPanel tools = new FlowLayoutPanel();
            tools.Dock = DockStyle.Right;
            tools.Width = 250;
            tools.FlowDirection = FlowDirection.RightToLeft;
            tools.WrapContents = false;
            tools.BackColor = UiTheme.Paper;
            tools.Padding = new Padding(0, 5, 22, 0);

            _logToggle = UiTheme.SecondaryButton("展开", 54, 24);
            _logToggle.Margin = new Padding(0, 0, 0, 0);
            _logToggle.Click += delegate { ToggleLog(); };
            tools.Controls.Add(_logToggle);

            _btnCopyLog = UiTheme.SecondaryButton("复制", 50, 24);
            _btnCopyLog.Margin = new Padding(0, 0, 8, 0);
            _btnCopyLog.Click += delegate { CopyLog(); };
            tools.Controls.Add(_btnCopyLog);

            _btnClearLog = UiTheme.SecondaryButton("清空", 50, 24);
            _btnClearLog.Margin = new Padding(0, 0, 8, 0);
            _btnClearLog.Click += delegate
            {
                if (_log != null)
                {
                    _log.Clear();
                    _log.ClearLines();
                }
            };
            tools.Controls.Add(_btnClearLog);
            barPanel.Controls.Add(tools);
            section.Controls.Add(barPanel, 0, 0);

            _logHost = new Panel();
            _logHost.Dock = DockStyle.Fill;
            _logHost.Margin = new Padding(0);
            _logHost.BackColor = UiTheme.Paper;
            _logHost.Padding = new Padding(26, 4, 24, 8);
            _logHost.Visible = false;

            _log = new LogBox();
            _log.Dock = DockStyle.Fill;
            _log.ReadOnly = true;
            _log.BorderStyle = BorderStyle.None;
            _log.BackColor = UiTheme.LogBg;
            _log.ForeColor = UiTheme.TextMain;
            _log.Font = UiTheme.Mono;
            _log.WordWrap = true;
            _log.ScrollBars = RichTextBoxScrollBars.Vertical;
            _log.HideSelection = false;
            _log.DetectUrls = false;
            _logHost.Controls.Add(_log);
            section.Controls.Add(_logHost, 0, 1);
            return section;
        }

        private void ToggleLog()
        {
            _logExpanded = !_logExpanded;
            if (_logHost != null) _logHost.Visible = _logExpanded;
            if (_logToggle != null) _logToggle.Text = _logExpanded ? "收起" : "展开";
            if (_logRowStyle != null) _logRowStyle.Height = _logExpanded ? 210F : 36F;
            if (_mainLayout != null) _mainLayout.PerformLayout();
        }

        private Control BuildFilesSection()
        {
            TableLayoutPanel panel = new TableLayoutPanel();
            _filesLayout = panel;
            panel.Dock = DockStyle.Fill;
            panel.Margin = new Padding(0);
            panel.BackColor = UiTheme.Paper;
            panel.ColumnCount = 1;
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            panel.RowCount = 5;
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 32F));
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 66F));
            panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            _riskRowStyle = new RowStyle(SizeType.Absolute, 58F);
            panel.RowStyles.Add(_riskRowStyle);
            _retentionRowStyle = new RowStyle(SizeType.Absolute, 64F);
            panel.RowStyles.Add(_retentionRowStyle);

            _filesHeading = new SectionHeading();
            _filesHeading.Number = "01";
            _filesHeading.Caption = "待处理文件";
            _filesHeading.Note = "尚未添加文件";
            _filesHeading.Dock = DockStyle.Fill;
            _filesHeading.Margin = new Padding(0);
            panel.Controls.Add(_filesHeading, 0, 0);

            Panel strip = new Panel();
            strip.Dock = DockStyle.Fill;
            strip.Margin = new Padding(0, 8, 0, 8);
            strip.BackColor = UiTheme.Paper;
            strip.Paint += delegate (object s, PaintEventArgs e)
            {
                using (Pen pen = new Pen(UiTheme.LineStrong, 1f))
                {
                    e.Graphics.DrawRectangle(pen, 0, 0, strip.Width - 1, strip.Height - 1);
                }
            };

            Panel plus = new Panel();
            plus.Location = new Point(12, 12);
            plus.Size = new Size(32, 32);
            plus.BackColor = UiTheme.Ink;
            plus.Cursor = Cursors.Hand;
            plus.Paint += delegate (object s, PaintEventArgs e)
            {
                using (Pen pen = new Pen(UiTheme.Paper, 1.6f))
                {
                    e.Graphics.DrawLine(pen, 16, 9, 16, 23);
                    e.Graphics.DrawLine(pen, 9, 16, 23, 16);
                }
            };
            plus.Click += delegate { BrowseFiles(); };
            strip.Controls.Add(plus);

            Label stripTitle = UiTheme.MakeLabel("拖入 PPT，或点击选择", UiTheme.BodyBold, UiTheme.Ink);
            stripTitle.Location = new Point(54, 11);
            strip.Controls.Add(stripTitle);

            Label stripHint = UiTheme.MakeLabel("支持 .pptx / .pptm，可一次拖入多个", UiTheme.Small, UiTheme.TextMuted);
            stripHint.Location = new Point(54, 31);
            strip.Controls.Add(stripHint);

            FlowLayoutPanel stripTools = new FlowLayoutPanel();
            stripTools.Dock = DockStyle.Right;
            stripTools.Width = 212;
            stripTools.Height = 64;
            stripTools.FlowDirection = FlowDirection.LeftToRight;
            stripTools.WrapContents = true;
            stripTools.BackColor = UiTheme.Paper;
            stripTools.Padding = new Padding(0, 7, 6, 0);

            _btnAddFiles = UiTheme.SecondaryButton("添加文件", 84, 24);
            _btnAddFiles.Margin = new Padding(0, 0, 6, 4);
            _btnAddFiles.Click += delegate { BrowseFiles(); };
            stripTools.Controls.Add(_btnAddFiles);

            _btnAddFolder = UiTheme.SecondaryButton("添加文件夹", 96, 24);
            _btnAddFolder.Margin = new Padding(0, 0, 6, 4);
            _btnAddFolder.Click += delegate { BrowseFolder(); };
            stripTools.Controls.Add(_btnAddFolder);

            _btnRemove = UiTheme.SecondaryButton("移除", 56, 24);
            _btnRemove.Margin = new Padding(0, 0, 6, 0);
            _btnRemove.Enabled = false;
            _btnRemove.Click += delegate { RemoveSelectedRows(); };
            stripTools.Controls.Add(_btnRemove);

            _btnClear = UiTheme.SecondaryButton("清空", 50, 24);
            _btnClear.Margin = new Padding(0, 0, 0, 0);
            _btnClear.Enabled = false;
            _btnClear.Click += delegate { ClearRows(); };
            stripTools.Controls.Add(_btnClear);

            strip.Controls.Add(stripTools);
            _runControls.Add(_btnAddFiles);
            _runControls.Add(_btnAddFolder);
            _runControls.Add(_btnRemove);
            _runControls.Add(_btnClear);
            panel.Controls.Add(strip, 0, 1);

            _listHost = new FluentFrame();
            _listHost.Dock = DockStyle.Fill;
            _listHost.Margin = new Padding(0);
            _listHost.BackColor = UiTheme.Paper;
            _listHost.Padding = new Padding(1);
            _listHost.AllowDrop = true;
            _listHost.DragEnter += OnFilesDragEnter;
            _listHost.DragDrop += OnFilesDragDrop;
            panel.Controls.Add(_listHost, 0, 2);

            _filesList = new FluentListView();
            _filesList.Dock = DockStyle.Fill;
            _filesList.View = View.Details;
            _filesList.FullRowSelect = true;
            _filesList.MultiSelect = true;
            _filesList.HideSelection = false;
            _filesList.ShowItemToolTips = true;
            _filesList.GridLines = false;
            _filesList.BorderStyle = BorderStyle.None;
            _filesList.Font = UiTheme.Body;
            _filesList.ForeColor = UiTheme.TextMain;
            _filesList.BackColor = UiTheme.Paper;
            _filesList.HeaderStyle = ColumnHeaderStyle.Nonclickable;
            _filesList.AllowDrop = true;
            _filesList.DragEnter += OnFilesDragEnter;
            _filesList.DragDrop += OnFilesDragDrop;
            _filesList.Resize += delegate { AdjustNameColumn(); };
            _filesList.SelectedIndexChanged += delegate { UpdateFileButtons(); };
            _filesList.ItemActivate += delegate { OpenRowOutput(RowFromSelection()); };
            _filesList.MouseDown += OnFilesMouseDown;

            _filesList.Columns.Add("文件名", 210, HorizontalAlignment.Left);
            _filesList.Columns.Add("页数", 44, HorizontalAlignment.Center);
            _filesList.Columns.Add("大小", 64, HorizontalAlignment.Right);
            _filesList.Columns.Add("状态", 70, HorizontalAlignment.Left);
            _filesList.Columns.Add("输出位置", 120, HorizontalAlignment.Left);
            _listHost.Controls.Add(_filesList);

            DropZone drop = new DropZone();
            drop.Dock = DockStyle.Fill;
            drop.Title = "拖入 PPT 开始体检";
            drop.Hint = "或 浏览文件 · 一次可加入多个";
            drop.AllowDrop = true;
            drop.DragEnter += OnFilesDragEnter;
            drop.DragDrop += OnFilesDragDrop;
            drop.Click += delegate { if (!_running) BrowseFiles(); };
            _emptyHint = drop;
            _listHost.Controls.Add(drop);
            drop.BringToFront();

            FluentBanner risk = new FluentBanner();
            _riskPanel = risk;
            risk.Dock = DockStyle.Fill;
            risk.Margin = new Padding(0, 8, 0, 0);
            risk.Padding = new Padding(16, 6, 10, 4);
            _riskText = new Label();
            _riskText.Dock = DockStyle.Fill;
            _riskText.AutoSize = false;
            _riskText.Font = UiTheme.Small;
            _riskText.ForeColor = UiTheme.WarnFg;
            _riskText.BackColor = Color.Transparent;
            _riskText.TextAlign = ContentAlignment.MiddleLeft;
            _riskText.Text = "添加文件后，这里会显示本次批次的字体与排版风险摘要。";
            risk.Controls.Add(_riskText);
            panel.Controls.Add(risk, 0, 3);

            _retentionPanel = BuildRetentionPanel();
            _retentionPanel.Dock = DockStyle.Fill;
            _retentionPanel.Margin = new Padding(0, 8, 0, 0);
            _retentionPanel.Visible = false;
            panel.Controls.Add(_retentionPanel, 0, 4);
            return panel;
        }

        private Panel BuildRetentionPanel()
        {
            Panel panel = new Panel();
            panel.BackColor = UiTheme.Paper;
            panel.Paint += delegate (object s, PaintEventArgs e)
            {
                FluentDraw.DrawHLine(e.Graphics, UiTheme.LineStrong, 0, panel.Width, 0);
            };

            Label title = UiTheme.MakeLabel("固化后仍会保留", UiTheme.SmallBold, UiTheme.Ink);
            title.Location = new Point(0, 7);
            panel.Controls.Add(title);

            Label note = UiTheme.MakeLabel("无需额外设置", UiTheme.Micro, UiTheme.MutedLight);
            note.AutoSize = false;
            note.TextAlign = ContentAlignment.MiddleRight;
            note.Location = new Point(260, 7);
            note.Size = new Size(220, 16);
            note.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            panel.Controls.Add(note);

            string[] heads = new string[] { "音频 / 视频", "超链接", "切换与动画", "PDF 副本" };
            string[] lines = new string[] { "留在原位置", "仍可点击跳转", "逐页按形状固化", "可选同步导出" };
            Label[] headLabels = new Label[4];
            Label[] lineLabels = new Label[4];
            for (int i = 0; i < 4; i++)
            {
                Label head = UiTheme.MakeLabel(heads[i], UiTheme.SmallBold, UiTheme.Ink);
                head.Location = new Point(i * 128, 26);
                panel.Controls.Add(head);
                headLabels[i] = head;
                Label line = UiTheme.MakeLabel(lines[i], UiTheme.Micro, UiTheme.TextMuted);
                line.Location = new Point(i * 128, 42);
                panel.Controls.Add(line);
                lineLabels[i] = line;
            }
            panel.Resize += delegate
            {
                int column = Math.Max(96, panel.ClientSize.Width / 4);
                for (int i = 0; i < 4; i++)
                {
                    if (headLabels[i] != null) headLabels[i].Location = new Point(i * column, 26);
                    if (lineLabels[i] != null) lineLabels[i].Location = new Point(i * column, 42);
                }
            };
            return panel;
        }

        private Control BuildHeader()
        {
            GlassNavBar header = new GlassNavBar();
            header.Dock = DockStyle.Fill;
            header.Margin = new Padding(0, 0, 0, 6);

            FluentLogo logo = new FluentLogo();
            logo.Location = new Point(10, 4);
            header.Controls.Add(logo);

            Label title = UiTheme.MakeLabel("PPT 到 UOS 兼容工具", UiTheme.Title, UiTheme.TextMain);
            title.Location = new Point(56, 3);
            header.Controls.Add(title);

            Label sub = UiTheme.MakeLabel(
                "把 Windows 上制作的 PPT 处理成在统信 UOS 上不串行、不错位、字体正确的版本",
                UiTheme.Subtitle, UiTheme.TextMuted);
            sub.Location = new Point(58, 34);
            header.Controls.Add(sub);

            FlowLayoutPanel actions = new FlowLayoutPanel();
            actions.Dock = DockStyle.Right;
            actions.Width = 396;
            actions.FlowDirection = FlowDirection.RightToLeft;
            actions.WrapContents = false;
            actions.Padding = new Padding(0, 8, 8, 0);
            actions.BackColor = Color.Transparent;

            Button btnAbout = UiTheme.SecondaryButton("关于", UiTheme.Glyph.Info, 76, 28);
            btnAbout.Margin = new Padding(8, 0, 0, 0);
            btnAbout.Click += delegate { ShowAbout(); };
            actions.Controls.Add(btnAbout);

            Button btnHelp = UiTheme.SecondaryButton("帮助", UiTheme.Glyph.Help, 76, 28);
            btnHelp.Margin = new Padding(8, 0, 0, 0);
            btnHelp.Click += delegate { ShowHelp(); };
            actions.Controls.Add(btnHelp);

            _btnImportFonts = UiTheme.SecondaryButton("导入 UOS 字体清单…", UiTheme.Glyph.Import, 186, 28);
            _btnImportFonts.Margin = new Padding(8, 0, 0, 0);
            _btnImportFonts.Click += delegate { ImportUosFontList(); };
            actions.Controls.Add(_btnImportFonts);

            header.Controls.Add(actions);
            _runControls.Add(_btnImportFonts);
            return header;
        }

        private Control BuildModeGroup()
        {
            GroupBox group = UiTheme.MakeGroup("① 选择处理模式");
            group.Dock = DockStyle.Fill;
            group.Margin = new Padding(0, 0, 0, 8);

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.BackColor = UiTheme.Card;
            layout.ColumnCount = 1;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.RowCount = 2;
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30F));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            layout.Padding = new Padding(0);

            FlowLayoutPanel flow = new FlowLayoutPanel();
            flow.Dock = DockStyle.Fill;
            flow.WrapContents = false;
            flow.FlowDirection = FlowDirection.LeftToRight;
            flow.Margin = new Padding(0);
            flow.BackColor = UiTheme.Card;

            string[] texts = new string[]
            {
                "诊断（只扫描）", "排版固化（图片版）", "字体映射（可编辑）", "字体随行包（导出字体）", "字体嵌入（写进 PPT）"
            };
            _modeRadios = new RadioButton[5];
            for (int i = 0; i < 5; i++)
            {
                RadioButton radio = new FluentRadio();
                radio.Text = texts[i];
                radio.AutoSize = true;
                radio.Font = UiTheme.BodyBold;
                radio.ForeColor = UiTheme.TextMain;
                radio.BackColor = UiTheme.Card;
                radio.Margin = new Padding(0, 3, 28, 0);
                radio.Checked = (i == 0);
                int index = i;
                radio.CheckedChanged += delegate
                {
                    if (radio.Checked && _currentModeIndex != index) SelectMode(index);
                };
                flow.Controls.Add(radio);
                _modeRadios[i] = radio;
                _runControls.Add(radio);
            }
            layout.Controls.Add(flow, 0, 0);

            _modeDesc = new Label();
            _modeDesc.Dock = DockStyle.Fill;
            _modeDesc.AutoSize = false;
            _modeDesc.TextAlign = ContentAlignment.MiddleLeft;
            _modeDesc.Font = UiTheme.Body;
            _modeDesc.ForeColor = UiTheme.TextMuted;
            _modeDesc.BackColor = UiTheme.Card;
            _modeDesc.Text = ModeDescriptions[0];
            layout.Controls.Add(_modeDesc, 0, 1);

            group.Controls.Add(layout);
            return group;
        }

        private Control BuildMiddle()
        {
            TableLayoutPanel middle = new TableLayoutPanel();
            middle.Dock = DockStyle.Fill;
            middle.Margin = new Padding(0, 0, 0, 10);
            middle.BackColor = UiTheme.WindowBg;
            middle.ColumnCount = 2;
            middle.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 65F));
            middle.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35F));
            middle.RowCount = 1;
            middle.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            middle.Controls.Add(BuildFilesGroup(), 0, 0);
            middle.Controls.Add(BuildOptionsGroup(), 1, 0);
            return middle;
        }

        private Control BuildFilesGroup()
        {
            GroupBox group = UiTheme.MakeGroup("文件清单");
            group.Dock = DockStyle.Fill;
            group.Margin = new Padding(0, 0, 8, 0);

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.BackColor = UiTheme.Card;
            layout.ColumnCount = 1;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.RowCount = 2;
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            FlowLayoutPanel tools = new FlowLayoutPanel();
            tools.Dock = DockStyle.Fill;
            tools.WrapContents = false;
            tools.FlowDirection = FlowDirection.LeftToRight;
            tools.Margin = new Padding(0, 0, 0, 4);
            tools.BackColor = UiTheme.Card;

            _btnAddFiles = UiTheme.SecondaryButton("添加文件…", UiTheme.Glyph.Add, 118, 28);
            _btnAddFiles.Margin = new Padding(0, 0, 6, 0);
            _btnAddFiles.Click += delegate { BrowseFiles(); };
            tools.Controls.Add(_btnAddFiles);

            _btnAddFolder = UiTheme.SecondaryButton("添加文件夹…", UiTheme.Glyph.Folder, 128, 28);
            _btnAddFolder.Margin = new Padding(0, 0, 6, 0);
            _btnAddFolder.Click += delegate { BrowseFolder(); };
            tools.Controls.Add(_btnAddFolder);

            _btnRemove = UiTheme.SecondaryButton("移除选中", UiTheme.Glyph.Remove, 108, 28);
            _btnRemove.Margin = new Padding(0, 0, 6, 0);
            _btnRemove.Enabled = false;
            _btnRemove.Click += delegate { RemoveSelectedRows(); };
            tools.Controls.Add(_btnRemove);

            _btnClear = UiTheme.SecondaryButton("清空", UiTheme.Glyph.Clear, 88, 28);
            _btnClear.Margin = new Padding(0, 0, 10, 0);
            _btnClear.Enabled = false;
            _btnClear.Click += delegate { ClearRows(); };
            tools.Controls.Add(_btnClear);

            Label hint = UiTheme.MakeLabel("支持拖入文件或文件夹", UiTheme.Small, UiTheme.TextMuted);
            hint.Margin = new Padding(2, 7, 0, 0);
            tools.Controls.Add(hint);

            _runControls.Add(_btnAddFiles);
            _runControls.Add(_btnAddFolder);
            _runControls.Add(_btnRemove);
            _runControls.Add(_btnClear);

            layout.Controls.Add(tools, 0, 0);

            _listHost = new FluentFrame();
            _listHost.Dock = DockStyle.Fill;
            _listHost.Margin = new Padding(0);
            _listHost.BackColor = UiTheme.FrameBed;
            _listHost.Padding = new Padding(1);
            _listHost.AllowDrop = true;
            _listHost.DragEnter += OnFilesDragEnter;
            _listHost.DragDrop += OnFilesDragDrop;
            layout.Controls.Add(_listHost, 0, 1);

            _filesList = new FluentListView();
            _filesList.Dock = DockStyle.Fill;
            _filesList.View = View.Details;
            _filesList.FullRowSelect = true;
            _filesList.MultiSelect = true;
            _filesList.HideSelection = false;
            _filesList.ShowItemToolTips = true;
            _filesList.GridLines = false;
            _filesList.BorderStyle = BorderStyle.None;
            _filesList.Font = UiTheme.Body;
            _filesList.ForeColor = UiTheme.TextMain;
            _filesList.BackColor = UiTheme.FrameBed;
            _filesList.HeaderStyle = ColumnHeaderStyle.Nonclickable;
            _filesList.AllowDrop = true;
            _filesList.DragEnter += OnFilesDragEnter;
            _filesList.DragDrop += OnFilesDragDrop;
            _filesList.Resize += delegate { AdjustNameColumn(); };
            _filesList.SelectedIndexChanged += delegate { UpdateFileButtons(); };
            _filesList.ItemActivate += delegate { OpenRowOutput(RowFromSelection()); };
            _filesList.MouseDown += OnFilesMouseDown;

            _filesList.Columns.Add("文件名", 250, HorizontalAlignment.Left);
            _filesList.Columns.Add("页数", 52, HorizontalAlignment.Center);
            _filesList.Columns.Add("大小", 78, HorizontalAlignment.Right);
            _filesList.Columns.Add("状态", 86, HorizontalAlignment.Left);
            _filesList.Columns.Add("输出位置", 200, HorizontalAlignment.Left);
            _listHost.Controls.Add(_filesList);

            Label oldEmpty = new Label();
            oldEmpty.Dock = DockStyle.Fill;
            oldEmpty.TextAlign = ContentAlignment.MiddleCenter;
            oldEmpty.Font = UiTheme.Body;
            oldEmpty.ForeColor = UiTheme.MutedLight;
            oldEmpty.BackColor = UiTheme.FrameBed;
            oldEmpty.Cursor = Cursors.Hand;
            oldEmpty.AutoSize = false;
            oldEmpty.Text = "尚未添加文件";
            oldEmpty.AllowDrop = true;
            oldEmpty.DragEnter += OnFilesDragEnter;
            oldEmpty.DragDrop += OnFilesDragDrop;
            oldEmpty.Click += delegate { if (!_running) BrowseFiles(); };
            _listHost.Controls.Add(oldEmpty);
            oldEmpty.BringToFront();

            group.Controls.Add(layout);
            return group;
        }

        private Control BuildOptionsGroup()
        {
            GroupBox group = UiTheme.MakeGroup("② 处理选项");
            group.Dock = DockStyle.Fill;
            group.Margin = new Padding(0);

            _optionsHost = new Panel();
            _optionsHost.Dock = DockStyle.Fill;
            _optionsHost.BackColor = UiTheme.Card;
            _optionsHost.AutoScroll = true;
            _optionsHost.Padding = new Padding(0, 2, 4, 2);
            _optionsHost.HandleCreated += delegate { NativeTheme.ApplyDarkScrollbar(_optionsHost); };
            _runControls.Add(_optionsHost);

            _optionPanels = new TableLayoutPanel[5];
            _optionPanels[0] = BuildDiagnosePanel();
            _optionPanels[1] = BuildFlattenPanel();
            _optionPanels[2] = BuildRemapPanel();
            _optionPanels[3] = BuildFontPackPanel();
            _optionPanels[4] = BuildEmbedPanel();
            for (int i = 0; i < _optionPanels.Length; i++)
            {
                _optionPanels[i].Visible = (i == 0);
                _optionsHost.Controls.Add(_optionPanels[i]);
            }

            group.Controls.Add(_optionsHost);
            return group;
        }

        // ---------------- 选项面板构建 ----------------
        private static TableLayoutPanel MakeOptionPanel()
        {
            TableLayoutPanel panel = new TableLayoutPanel();
            panel.Dock = DockStyle.Top;
            panel.AutoSize = true;
            panel.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            panel.ColumnCount = 1;
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            panel.Padding = new Padding(0);
            panel.Margin = new Padding(0);
            panel.BackColor = UiTheme.Card;
            return panel;
        }

        private static void AddOptionRow(TableLayoutPanel panel, Control control, int bottomMargin)
        {
            int row = panel.RowCount;
            panel.RowCount = row + 1;
            panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            control.Margin = new Padding(0, 0, 0, bottomMargin);
            panel.Controls.Add(control, 0, row);
        }

        private static FlowLayoutPanel MakeRow(params Control[] controls)
        {
            FlowLayoutPanel flow = new FlowLayoutPanel();
            flow.Dock = DockStyle.Top;
            flow.AutoSize = true;
            flow.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            flow.WrapContents = false;
            flow.FlowDirection = FlowDirection.LeftToRight;
            flow.Margin = new Padding(0);
            flow.BackColor = UiTheme.Card;
            foreach (Control c in controls) flow.Controls.Add(c);
            return flow;
        }

        private static Label RowLabel(string text)
        {
            Label label = UiTheme.MakeLabel(text, UiTheme.Body, UiTheme.TextMain);
            label.Margin = new Padding(0, 3, 6, 0);
            return label;
        }

        private static Label RowHint(string text)
        {
            Label label = UiTheme.MakeLabel(text, UiTheme.Small, UiTheme.TextMuted);
            label.Margin = new Padding(0, 7, 8, 0);
            return label;
        }

        private static Label SectionLabel(string text)
        {
            Label label = UiTheme.MakeLabel(text, UiTheme.SmallBold, UiTheme.TextMuted);
            label.Margin = new Padding(0, 1, 0, 2);
            return label;
        }

        private static Label IntroLabel(string text, int height)
        {
            Label label = UiTheme.MakeWrapLabel(text, UiTheme.Body, UiTheme.TextMuted, height);
            label.Margin = new Padding(0, 0, 0, 4);
            return label;
        }

        private static Label WrapHint(string text, int height)
        {
            Label label = UiTheme.MakeWrapLabel(text, UiTheme.Small, UiTheme.TextMuted, height);
            label.Margin = new Padding(0, 0, 0, 2);
            return label;
        }

        private static RadioButton MakeRadio(string text, bool isChecked)
        {
            RadioButton radio = new FluentRadio();
            radio.Text = text;
            radio.AutoSize = true;
            radio.Font = UiTheme.Body;
            radio.ForeColor = UiTheme.TextMain;
            radio.BackColor = UiTheme.Card;
            radio.Margin = new Padding(0, 2, 16, 2);
            radio.Checked = isChecked;
            return radio;
        }

        private static CheckBox MakeCheck(string text, bool isChecked)
        {
            CheckBox check = new FluentCheck();
            check.Text = text;
            check.AutoSize = true;
            check.Font = UiTheme.Body;
            check.ForeColor = UiTheme.TextMain;
            check.BackColor = UiTheme.Card;
            check.Margin = new Padding(0, 2, 16, 2);
            check.Checked = isChecked;
            return check;
        }

        private static ComboBox MakeCombo(int width, bool editable)
        {
            FluentComboBox combo = new FluentComboBox();
            combo.DropDownStyle = editable ? ComboBoxStyle.DropDown : ComboBoxStyle.DropDownList;
            combo.FlatStyle = FlatStyle.Flat;
            combo.Font = UiTheme.Body;
            combo.Width = width;
            combo.Margin = new Padding(0, 1, 8, 0);
            combo.BackColor = UiTheme.Card;
            return combo;
        }

        private TableLayoutPanel BuildDiagnosePanel()
        {
            TableLayoutPanel panel = MakeOptionPanel();
            AddOptionRow(panel, SectionLabel("报告保存位置"), 4);

            _rdoReportBeside = MakeRadio("保存到源文件所在目录（推荐）", true);
            _rdoReportOut = MakeRadio("保存到下方「输出目录」", false);
            AddOptionRow(panel, MakeRow(_rdoReportBeside), 2);
            AddOptionRow(panel, MakeRow(_rdoReportOut), 6);
            AddOptionRow(panel, WrapHint("报告文件名形如「原文件名_诊断报告.html」，可在右键菜单「查看报告」里阅读。", 34), 4);
            return panel;
        }

        private TableLayoutPanel BuildFlattenPanel()
        {
            TableLayoutPanel panel = MakeOptionPanel();

            _flattenWarn = new FluentBanner();
            _flattenWarn.Dock = DockStyle.Top;
            _flattenWarn.Height = 46;
            _flattenWarn.BackColor = UiTheme.WarnBg;
            _flattenWarn.Padding = new Padding(30, 4, 8, 4);
            Label warnText = new Label();
            warnText.Dock = DockStyle.Fill;
            warnText.AutoSize = false;
            warnText.Font = UiTheme.Small;
            warnText.ForeColor = UiTheme.WarnFg;
            warnText.BackColor = Color.Transparent;
            warnText.TextAlign = ContentAlignment.MiddleLeft;
            warnText.Text = "未检测到 PowerPoint（或 WPS 演示）：排版固化依赖 Office 渲染。\r\n建议改用「字体映射」或「字体随行包」模式。";
            _flattenWarn.Controls.Add(warnText);
            _flattenWarn.Visible = false;
            AddOptionRow(panel, _flattenWarn, 6);

            _cboDpi = MakeCombo(88, false);
            _cboDpi.Items.AddRange(new object[] { "96", "150", "200", "300" });
            _cboDpi.SelectedIndex = 1;
            AddOptionRow(panel, MakeRow(RowLabel("渲染精度（DPI）："), _cboDpi), 2);
            AddOptionRow(panel, WrapHint("推荐 150 DPI：越高越清晰，但图片体积也越大。", 20), 6);

            _rdoPng = MakeRadio("PNG（无损）", true);
            _rdoJpg = MakeRadio("JPG（更小）", false);
            AddOptionRow(panel, MakeRow(RowLabel("图片格式："), _rdoPng, _rdoJpg), 6);

            _chkPdf = MakeCheck("同时导出 PDF 版本", false);
            _chkTransitions = MakeCheck("保留切换效果", true);
            _chkAnimations = MakeCheck("保留页内动画", true);
            AddOptionRow(panel, MakeRow(_chkPdf, _chkTransitions), 4);

            _chkFlattenBackup = MakeCheck("保留原始可编辑副本（推荐）", true);
            AddOptionRow(panel, MakeRow(_chkAnimations), 2);
            AddOptionRow(panel, MakeRow(_chkFlattenBackup), 8);
            return panel;
        }

        private TableLayoutPanel BuildRemapPanel()
        {
            TableLayoutPanel panel = MakeOptionPanel();

            _chkFixSpacing = MakeCheck("自动修正固定行距（磅值 → 倍数，防止串行）", true);
            AddOptionRow(panel, MakeRow(_chkFixSpacing), 2);

            _chkLockAutoFit = MakeCheck("锁定自动调整（防止文本框缩放导致错位）", true);
            AddOptionRow(panel, MakeRow(_chkLockAutoFit), 2);

            _cboSingleFamily = MakeCombo(232, false);
            _cboSingleFamily.Items.Add("不统一（逐个按映射表替换）");
            _cboSingleFamily.Items.Add("Noto Sans CJK SC");
            _cboSingleFamily.Items.Add("Noto Serif CJK SC");
            _cboSingleFamily.Items.Add("Source Han Sans SC");
            _cboSingleFamily.Items.Add("Source Han Serif SC");
            _cboSingleFamily.Items.Add("思源黑体");
            _cboSingleFamily.Items.Add("思源宋体");
            _cboSingleFamily.Items.Add("Noto Sans");
            _cboSingleFamily.Items.Add("Liberation Sans");
            _cboSingleFamily.Items.Add("Liberation Serif");
            _cboSingleFamily.SelectedIndex = 0;
            AddOptionRow(panel, MakeRow(RowLabel("统一字体："), _cboSingleFamily), 2);

            _btnEditMapping = UiTheme.SecondaryButton("编辑映射表…", UiTheme.Glyph.Edit, 138, 28);
            _btnEditMapping.Margin = new Padding(0, 0, 8, 0);
            _btnEditMapping.Click += delegate { EditMapping(); };
            _lblMappingSummary = new Label();
            _lblMappingSummary.AutoSize = true;
            _lblMappingSummary.Font = UiTheme.Small;
            _lblMappingSummary.ForeColor = UiTheme.TextMuted;
            _lblMappingSummary.BackColor = UiTheme.Card;
            _lblMappingSummary.Margin = new Padding(0, 6, 0, 0);
            _lblMappingSummary.Text = "当前：内置映射表";
            AddOptionRow(panel, MakeRow(_btnEditMapping, _lblMappingSummary), 2);

            _txtSuffix = new FluentInput();
            _txtSuffix.Font = UiTheme.Body;
            _txtSuffix.Width = 92;
            _txtSuffix.Height = 24;
            _txtSuffix.Padding = new Padding(8, 2, 4, 2);
            _txtSuffix.Text = "_UOS";
            _txtSuffix.Margin = new Padding(0, 1, 8, 0);
            _chkRemapBackup = MakeCheck("保留备份", true);
            AddOptionRow(panel, MakeRow(RowLabel("输出后缀："), _txtSuffix, _chkRemapBackup), 2);

            _lblUosRemap = new Label();
            _lblUosRemap.Dock = DockStyle.Top;
            _lblUosRemap.AutoSize = false;
            _lblUosRemap.Height = 16;
            _lblUosRemap.Font = UiTheme.Small;
            _lblUosRemap.ForeColor = UiTheme.TextMuted;
            _lblUosRemap.BackColor = UiTheme.Card;
            _lblUosRemap.Text = "UOS 字体清单：内置默认";
            AddOptionRow(panel, _lblUosRemap, 0);
            return panel;
        }

        private TableLayoutPanel BuildFontPackPanel()
        {
            TableLayoutPanel panel = MakeOptionPanel();

            AddOptionRow(panel, SectionLabel("导出范围"), 2);
            _rdoPackMissing = MakeRadio("只包含缺失字体（推荐，体积小）", true);
            _rdoPackAll = MakeRadio("包含 PPT 中出现的全部字体", false);
            AddOptionRow(panel, MakeRow(_rdoPackMissing), 2);
            AddOptionRow(panel, MakeRow(_rdoPackAll), 2);

            AddOptionRow(panel, WrapHint("输出到「输出目录\\原文件名_字体包\\」：fonts\\ 字体文件、install-fonts.sh 脚本、readme.txt 说明。", 40), 4);

            _lblUosPack = new Label();
            _lblUosPack.Dock = DockStyle.Top;
            _lblUosPack.AutoSize = false;
            _lblUosPack.Height = 16;
            _lblUosPack.Font = UiTheme.Small;
            _lblUosPack.ForeColor = UiTheme.TextMuted;
            _lblUosPack.BackColor = UiTheme.Card;
            _lblUosPack.Text = "UOS 字体清单：内置默认";
            AddOptionRow(panel, _lblUosPack, 0);

            AddOptionRow(panel, WrapHint("提示：字体文件受版权保护，请仅用于有授权的内部场景。", 18), 0);
            return panel;
        }

        private TableLayoutPanel BuildEmbedPanel()
        {
            TableLayoutPanel panel = MakeOptionPanel();

            AddOptionRow(panel, SectionLabel("兜底处理"), 2);
            _chkEmbedRemap = MakeCheck("无法嵌入的字体自动映射为 UOS 字体（推荐）", true);
            AddOptionRow(panel, MakeRow(_chkEmbedRemap), 2);

            AddOptionRow(panel, WrapHint("PowerPoint 只允许嵌入部分字体；UOS 上 WPS/LibreOffice 支持不完全，仍缺字请改用「字体随行包」。", 40), 4);

            _lblEmbedInfo = new Label();
            _lblEmbedInfo.Dock = DockStyle.Top;
            _lblEmbedInfo.AutoSize = false;
            _lblEmbedInfo.Height = 16;
            _lblEmbedInfo.Font = UiTheme.Small;
            _lblEmbedInfo.ForeColor = UiTheme.TextMuted;
            _lblEmbedInfo.BackColor = UiTheme.Card;
            _lblEmbedInfo.Text = "字体清单：内置默认";
            AddOptionRow(panel, _lblEmbedInfo, 0);
            return panel;
        }

        // ---------------- 日志区 ----------------
        private Control BuildLogGroup()
        {
            GroupBox group = UiTheme.MakeGroup("处理日志");
            group.Dock = DockStyle.Fill;
            group.Margin = new Padding(0, 0, 0, 4);

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.BackColor = UiTheme.Card;
            layout.ColumnCount = 1;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.RowCount = 2;
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            FlowLayoutPanel tools = new FlowLayoutPanel();
            tools.Dock = DockStyle.Fill;
            tools.WrapContents = false;
            tools.FlowDirection = FlowDirection.RightToLeft;
            tools.Margin = new Padding(0, 0, 0, 4);
            tools.BackColor = UiTheme.Card;

            _btnCopyLog = UiTheme.SecondaryButton("复制全部", UiTheme.Glyph.Copy, 96, 22);
            _btnCopyLog.Margin = new Padding(6, 0, 0, 0);
            _btnCopyLog.Click += delegate { CopyLog(); };
            tools.Controls.Add(_btnCopyLog);

            _btnClearLog = UiTheme.SecondaryButton("清空", UiTheme.Glyph.Clear, 84, 22);
            _btnClearLog.Margin = new Padding(6, 0, 0, 0);
            _btnClearLog.Click += delegate
            {
                if (_log != null)
                {
                    _log.Clear();
                    _log.ClearLines();
                }
            };
            tools.Controls.Add(_btnClearLog);

            layout.Controls.Add(tools, 0, 0);

            Panel host = new FluentFrame();
            host.Dock = DockStyle.Fill;
            host.BackColor = UiTheme.LogBg;
            host.Padding = new Padding(4, 2, 2, 2);

            _log = new LogBox();
            _log.Dock = DockStyle.Fill;
            _log.ReadOnly = true;
            _log.BorderStyle = BorderStyle.None;
            _log.BackColor = UiTheme.LogBg;
            _log.ForeColor = UiTheme.TextMain;
            _log.Font = UiTheme.Mono;
            _log.WordWrap = true;
            _log.ScrollBars = RichTextBoxScrollBars.Vertical;
            _log.HideSelection = false;
            _log.DetectUrls = false;
            host.Controls.Add(_log);
            layout.Controls.Add(host, 0, 1);

            group.Controls.Add(layout);
            return group;
        }

        // ---------------- 底部执行区 ----------------
        private Control BuildBottomGroup()
        {
            GroupBox group = UiTheme.MakeGroup("③ 输出与执行");
            group.Dock = DockStyle.Fill;
            group.Margin = new Padding(0);

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.BackColor = UiTheme.Card;
            layout.ColumnCount = 2;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 340F));
            layout.RowCount = 3;
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 42F));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            // 第 1 行：输出目录
            TableLayoutPanel outRow = new TableLayoutPanel();
            outRow.Dock = DockStyle.Fill;
            outRow.Margin = new Padding(0);
            outRow.ColumnCount = 4;
            outRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            outRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            outRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 82F));
            outRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            outRow.RowCount = 1;
            outRow.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            Label lblOut = RowLabel("输出目录：");
            lblOut.Margin = new Padding(0, 4, 6, 0);
            outRow.Controls.Add(lblOut, 0, 0);

            _txtOutDir = new FluentInput();
            _txtOutDir.Dock = DockStyle.Fill;
            _txtOutDir.Font = UiTheme.Body;
            _txtOutDir.Margin = new Padding(0, 3, 8, 3);
            _txtOutDir.Text = SameDirPlaceholder;
            _txtOutDir.Enabled = false;
            outRow.Controls.Add(_txtOutDir, 1, 0);

            _btnBrowseOut = UiTheme.SecondaryButton("浏览…", 74, 24);
            _btnBrowseOut.Margin = new Padding(0, 2, 6, 0);
            _btnBrowseOut.Click += delegate { BrowseOutputDir(); };
            outRow.Controls.Add(_btnBrowseOut, 2, 0);

            _chkSameDir = MakeCheck("与源文件同目录", true);
            _chkSameDir.Margin = new Padding(2, 5, 0, 0);
            _chkSameDir.CheckedChanged += delegate { UpdateOutputControls(); };
            outRow.Controls.Add(_chkSameDir, 3, 0);

            layout.Controls.Add(outRow, 0, 0);
            layout.SetColumnSpan(outRow, 2);

            // 第 2 行左：阶段 + 进度条
            TableLayoutPanel progressRow = new TableLayoutPanel();
            progressRow.Dock = DockStyle.Fill;
            progressRow.Margin = new Padding(0, 0, 12, 0);
            progressRow.BackColor = UiTheme.Card;
            progressRow.ColumnCount = 1;
            progressRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            progressRow.RowCount = 2;
            progressRow.RowStyles.Add(new RowStyle(SizeType.Absolute, 20F));
            progressRow.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            _lblStage = new Label();
            _lblStage.Dock = DockStyle.Fill;
            _lblStage.AutoSize = false;
            _lblStage.Font = UiTheme.Small;
            _lblStage.ForeColor = UiTheme.TextMuted;
            _lblStage.BackColor = UiTheme.Card;
            _lblStage.AutoEllipsis = true;
            _lblStage.TextAlign = ContentAlignment.MiddleLeft;
            _lblStage.Text = "等待开始";
            progressRow.Controls.Add(_lblStage, 0, 0);

            _progress = new FluentProgress();
            _progress.Dock = DockStyle.Top;
            _progress.Height = 20;
            _progress.Minimum = 0;
            _progress.Maximum = 100;
            _progress.Margin = new Padding(0, 0, 0, 0);
            progressRow.Controls.Add(_progress, 0, 1);
            layout.Controls.Add(progressRow, 0, 1);

            // 第 2 行右：开始 / 取消
            FlowLayoutPanel actions = new FlowLayoutPanel();
            actions.Dock = DockStyle.Fill;
            actions.FlowDirection = FlowDirection.RightToLeft;
            actions.WrapContents = false;
            actions.Margin = new Padding(0, 0, 8, 2);
            actions.BackColor = UiTheme.Card;

            _btnStart = UiTheme.PrimaryButton("开始处理", UiTheme.Glyph.Play, 168, 38);
            _btnStart.Margin = new Padding(8, 2, 0, 0);
            _btnStart.Click += delegate { StartProcessing(); };
            actions.Controls.Add(_btnStart);

            _btnCancel = UiTheme.SecondaryButton("取消", UiTheme.Glyph.Cancel, 108, 38);
            _btnCancel.Margin = new Padding(10, 2, 0, 0);
            _btnCancel.Enabled = false;
            _btnCancel.Click += delegate { RequestCancel(); };
            actions.Controls.Add(_btnCancel);

            layout.Controls.Add(actions, 1, 1);

            // 第 3 行：状态栏
            _lblStatus = new Label();
            _lblStatus.Dock = DockStyle.Fill;
            _lblStatus.AutoSize = false;
            _lblStatus.Font = UiTheme.Small;
            _lblStatus.ForeColor = UiTheme.TextMuted;
            _lblStatus.BackColor = UiTheme.Card;
            _lblStatus.AutoEllipsis = true;
            _lblStatus.TextAlign = ContentAlignment.MiddleLeft;
            _lblStatus.Text = "就绪：请添加 .pptx / .pptm 文件后开始处理。";
            layout.Controls.Add(_lblStatus, 0, 2);
            layout.SetColumnSpan(_lblStatus, 2);

            group.Controls.Add(layout);

            _runControls.Add(_txtOutDir);
            _runControls.Add(_btnBrowseOut);
            _runControls.Add(_chkSameDir);
            return group;
        }

        private void BuildItemMenu()
        {
            _itemMenu = new ContextMenuStrip();
            _itemMenu.Font = UiTheme.Body;

            _menuOpenFile = new ToolStripMenuItem("打开输出文件");
            _menuOpenFile.Click += delegate { OpenRowOutput(RowFromSelection()); };
            _itemMenu.Items.Add(_menuOpenFile);

            _menuOpenFolder = new ToolStripMenuItem("打开所在文件夹");
            _menuOpenFolder.Click += delegate { OpenContainingFolder(RowFromSelection()); };
            _itemMenu.Items.Add(_menuOpenFolder);

            _menuViewReport = new ToolStripMenuItem("查看报告");
            _menuViewReport.Click += delegate { ShowRowReport(RowFromSelection()); };
            _itemMenu.Items.Add(_menuViewReport);

            _itemMenu.Items.Add(new ToolStripSeparator());

            _menuRemove = new ToolStripMenuItem("从列表移除");
            _menuRemove.Click += delegate { RemoveSelectedRows(); };
            _itemMenu.Items.Add(_menuRemove);

            _itemMenu.Opening += delegate { UpdateItemMenu(); };
            _filesList.ContextMenuStrip = _itemMenu;
        }

        // ==================== 模式切换 ====================
        private void SelectMode(int index)
        {
            if (index < 0 || index > 4) return;
            _currentModeIndex = index;
            for (int i = 0; i < _modeRadios.Length; i++)
            {
                _modeRadios[i].Checked = (i == index);
            }
            _modeDesc.Text = ModeDescriptions[index];
            if (_modeKicker != null) _modeKicker.Text = ModeKickers[index];
            if (_modeTitleBig != null) _modeTitleBig.Text = ModeTitles[index];
            if (!_running)
            {
                if (_headTitle != null) _headTitle.Text = ModeHeadlines[index];
                if (_headSub != null) _headSub.Text = ModeSubtitles[index];
            }
            if (_retentionPanel != null) _retentionPanel.Visible = (index == 1);
            DropZone drop = _emptyHint as DropZone;
            if (drop != null) drop.Title = "拖入 PPT 开始" + ModeActions[index];
            if (_optionPanels != null)
            {
                for (int i = 0; i < _optionPanels.Length; i++)
                {
                    if (_optionPanels[i] != null) _optionPanels[i].Visible = (i == index);
                }
            }
            if (_optionsHost != null) _optionsHost.AutoScrollPosition = new Point(0, 0);
            UpdateFlattenWarn();
            if (_btnStart != null)
            {
                string baseText = ModeStartTexts[index];
                _btnStart.Text = _rows.Count > 0 ? baseText + "  " + _rows.Count + " 个文件" : baseText;
            }
        }

        private void UpdateFlattenWarn()
        {
            if (_flattenWarn == null) return;
            _flattenWarn.Visible = (_currentModeIndex == 1) && !_officeAvailable;
        }

        private void ApplyPreviewEnvironment()
        {
            try
            {
                string size = Environment.GetEnvironmentVariable("PPTUOS_PREVIEW_SIZE");
                if (!string.IsNullOrEmpty(size))
                {
                    int split = size.IndexOf('x');
                    if (split < 0) split = size.IndexOf('X');
                    if (split > 0)
                    {
                        int width;
                        int height;
                        if (int.TryParse(size.Substring(0, split), out width) && int.TryParse(size.Substring(split + 1), out height))
                        {
                            if (width >= 900 && height >= 640) ClientSize = new Size(width, height);
                        }
                    }
                }
                if (Environment.GetEnvironmentVariable("PPTUOS_PREVIEW_FORCE_NOOFFICE") == "1")
                {
                    _officeHost = null;
                    _officeAvailable = false;
                }
                string mode = Environment.GetEnvironmentVariable("PPTUOS_PREVIEW_MODE");
                int index = 0;
                if (!string.IsNullOrEmpty(mode))
                {
                    mode = mode.Trim().ToLowerInvariant();
                    if (mode == "flatten") index = 1;
                    else if (mode == "remap") index = 2;
                    else if (mode == "fontpack") index = 3;
                    else if (mode == "embed") index = 4;
                    else index = 0;
                }
                SelectMode(index);
                _previewDemo = Environment.GetEnvironmentVariable("PPTUOS_PREVIEW_DEMO") == "1";
            }
            catch (Exception)
            {
            }
        }

        private void ApplyPreviewRunning()
        {
            try
            {
                if (_rows.Count > 1)
                {
                    _rows[1].State = RowState.Running;
                    UpdateRowVisual(_rows[1]);
                }
                SetRunning(true);
                if (_headKicker != null) _headKicker.Text = "RUNNING / 正在固化";
                if (_headTitle != null) _headTitle.Text = "第 2 个文件 · 第 12 / 18 页";
                if (_headSub != null)
                    _headSub.Text = "产品路线图（对外版）.pptx  →  产品路线图（对外版）_UOS.pptx";
                if (_runPercent != null) _runPercent.Text = "66%";
                if (_progress != null) _progress.Value = 66;
                if (_runStage != null) _runStage.Text = "总进度 2 / 3 文件";
                if (_runFile != null) _runFile.Text = "第 2 个文件 · 12 / 18 页";
                if (_lblStage != null)
                    _lblStage.Text = "通过 PowerPoint 导出第 12 页为 150 DPI PNG，再写回幻灯片背景。";
                if (_lblStatus != null)
                {
                    _lblStatus.Text = "正在渲染第 12 页…";
                    _lblStatus.ForeColor = UiTheme.Signal;
                }
                _logExpanded = true;
                if (_logHost != null) _logHost.Visible = true;
                if (_logToggle != null) _logToggle.Text = "收起";
                if (_logRowStyle != null) _logRowStyle.Height = 210F;
            }
            catch (Exception)
            {
            }
        }

        internal void EndPreviewSession()
        {
            if (_running) SetRunning(false);
        }

        // ==================== 生命周期 ====================
        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            try
            {
                AppendStartupLog();
                UpdateMappingSummary();
                UpdateUosLabels();
                UpdateFlattenWarn();
                UpdateFileButtons();
                UpdateOutputControls();
                if (_previewDemo) SetDemoData();
                UpdateEmptyState();
                if (Environment.GetEnvironmentVariable("PPTUOS_PREVIEW_RUNNING") == "1")
                    ApplyPreviewRunning();
                UpdateIdleStatus();
                AdjustNameColumn();
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "界面初始化时发生异常：" + ex.Message);
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (_running)
            {
                DialogResult answer = MessageBox.Show(this,
                    "当前仍在处理文件，确定要退出吗？\r\n未完成的文件会被标记为「已跳过」。",
                    "PPT 到 UOS 兼容工具", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (answer != DialogResult.Yes)
                {
                    e.Cancel = true;
                    return;
                }
                _cancelRequested = true;
            }
            base.OnFormClosing(e);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            try
            {
                if (e.KeyCode == Keys.Escape && _running)
                {
                    RequestCancel();
                    e.Handled = true;
                    return;
                }
                if (e.Control && e.KeyCode == Keys.O)
                {
                    if (!_running) BrowseFiles();
                    e.Handled = true;
                    return;
                }
                if (e.KeyCode == Keys.Delete && !_running && _filesList.Focused)
                {
                    RemoveSelectedRows();
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "快捷键处理失败：" + ex.Message);
            }
        }

        // ==================== 启动日志 ====================
        private void AppendStartupLog()
        {
            AppendLog(LogLevel.Info, "欢迎使用 PPT 到 UOS 兼容工具。");
            string env = _officeAvailable
                ? "已检测到 " + _officeHost + "（排版固化可用" +
                  (_officeHost != null && _officeHost.IndexOf("WPS", StringComparison.OrdinalIgnoreCase) >= 0
                       ? "；不同 WPS 版本导出能力略有差异，建议先用小样测试" : "") + "）"
                : "未检测到 PowerPoint / WPS 演示（排版固化不可用）";
            env += "；字体映射：" + (_mappingUserExists ? "已加载 mapping.user.json（" + _mapping.Count + " 项）" : "使用内置映射表（" + _mapping.Count + " 项）")
                + "；UOS 字体清单：" + (_uosFontCount > 0 ? "已导入 " + _uosFontCount + " 个字体" : "内置默认清单") + "。";
            AppendLog(_officeAvailable ? LogLevel.Info : LogLevel.Warn, env);
            foreach (string warning in _startupWarnings)
            {
                AppendLog(LogLevel.Warn, warning);
            }
        }

        private void UpdateIdleStatus()
        {
            if (_running) return;
            if (_lblStatus == null) return;
            if (_rows.Count == 0)
            {
                _lblStatus.Text = "就绪：请添加 .pptx / .pptm 文件后开始处理。";
            }
            else
            {
                _lblStatus.Text = "就绪：共 " + _rows.Count + " 个文件，确认模式与输出目录后点击「" + _btnStart.Text + "」。";
            }
            _lblStatus.ForeColor = UiTheme.TextMuted;
            if (_lblStage != null && string.IsNullOrEmpty(_lblStage.Text)) _lblStage.Text = "等待开始";
        }

        // ==================== 文件清单操作 ====================
        private void BrowseFiles()
        {
            if (_running) return;
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = "添加 PPT 文件";
                dlg.Filter = "PowerPoint 文件 (*.pptx;*.pptm)|*.pptx;*.pptm|所有文件 (*.*)|*.*";
                dlg.Multiselect = true;
                dlg.CheckFileExists = true;
                if (dlg.ShowDialog(this) == DialogResult.OK) AddFilesFromPaths(dlg.FileNames);
            }
        }

        private void BrowseFolder()
        {
            if (_running) return;
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = "选择包含 PPT 文件的文件夹（会递归查找其中的 .pptx / .pptm）";
                dlg.ShowNewFolderButton = false;
                if (dlg.ShowDialog(this) == DialogResult.OK) AddFilesFromPaths(new string[] { dlg.SelectedPath });
            }
        }

        private static bool IsSupportedFile(string path)
        {
            if (string.IsNullOrEmpty(path)) return false;
            string ext = Path.GetExtension(path);
            if (string.IsNullOrEmpty(ext)) return false;
            foreach (string supported in SupportedExtensions)
            {
                if (string.Equals(ext, supported, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        private void AddFilesFromPaths(string[] paths)
        {
            if (paths == null || paths.Length == 0) return;
            int added = 0;
            int ignored = 0;
            int failed = 0;
            _filesList.BeginUpdate();
            try
            {
                foreach (string path in paths)
                {
                    try
                    {
                        if (Directory.Exists(path))
                        {
                            AddFolderRecursive(path, ref added, ref ignored, ref failed);
                        }
                        else if (File.Exists(path))
                        {
                            if (AddFile(path)) added++;
                            else ignored++;
                        }
                        else
                        {
                            ignored++;
                        }
                    }
                    catch (Exception ex)
                    {
                        failed++;
                        AppendLog(LogLevel.Warn, "添加失败：" + path + "（" + ex.Message + "）");
                    }
                }
            }
            finally
            {
                _filesList.EndUpdate();
            }
            AdjustNameColumn();
            UpdateEmptyState();
            UpdateIdleStatus();

            if (added > 0) AppendLog(LogLevel.Info, "已添加 " + added + " 个文件。");
            if (ignored > 0) AppendLog(LogLevel.Info, "忽略 " + ignored + " 个（不支持的类型、Office 临时文件或重复添加）。");
            if (failed > 0) AppendLog(LogLevel.Warn, "有 " + failed + " 个文件无法添加，见上方日志。");
            if (added == 0 && ignored > 0) AppendLog(LogLevel.Warn, "没有添加任何文件，请确认选择的是 .pptx 或 .pptm。");
        }

        private void AddFolderRecursive(string folder, ref int added, ref int ignored, ref int failed)
        {
            Stack<string> stack = new Stack<string>();
            stack.Push(folder);
            while (stack.Count > 0)
            {
                string dir = stack.Pop();
                string[] files = null;
                string[] dirs = null;
                try
                {
                    files = Directory.GetFiles(dir);
                }
                catch (Exception ex)
                {
                    failed++;
                    AppendLog(LogLevel.Warn, "无法读取目录：" + dir + "（" + ex.Message + "）");
                }
                if (files != null)
                {
                    foreach (string file in files)
                    {
                        if (!IsSupportedFile(file)) continue;
                        try
                        {
                            if (AddFile(file)) added++;
                            else ignored++;
                        }
                        catch (Exception)
                        {
                            failed++;
                        }
                    }
                }
                try
                {
                    dirs = Directory.GetDirectories(dir);
                }
                catch (Exception)
                {
                    dirs = null;
                }
                if (dirs != null)
                {
                    foreach (string sub in dirs) stack.Push(sub);
                }
            }
        }

        private bool AddFile(string path)
        {
            if (!IsSupportedFile(path)) return false;
            string full;
            try { full = Path.GetFullPath(path); }
            catch (Exception) { return false; }
            string name = Path.GetFileName(full);
            if (name.StartsWith("~$", StringComparison.Ordinal)) return false;
            foreach (FileRow existing in _rows)
            {
                if (string.Equals(existing.FullPath, full, StringComparison.OrdinalIgnoreCase)) return false;
            }
            long size = 0;
            try { size = new FileInfo(full).Length; }
            catch (Exception) { }
            FileRow row = new FileRow();
            row.FullPath = full;
            row.FileName = name;
            row.SizeBytes = size;
            row.Pages = TryReadSlideCount(full);
            ListViewItem item = CreateListItem(row);
            _filesList.Items.Add(item);
            _rows.Add(row);
            UpdateRowVisual(row);
            return true;
        }

        private ListViewItem CreateListItem(FileRow row)
        {
            ListViewItem item = new ListViewItem(row.FileName);
            item.Tag = row;
            item.UseItemStyleForSubItems = false;
            item.SubItems.Add(row.Pages > 0 ? row.Pages.ToString() : "-");
            item.SubItems.Add(FormatSize(row.SizeBytes));
            item.SubItems.Add("等待处理");
            item.SubItems.Add("-");
            item.ToolTipText = row.FullPath;
            row.Item = item;
            return item;
        }

        private static int TryReadSlideCount(string path)
        {
            try
            {
                using (FileStream stream = File.OpenRead(path))
                {
                    using (ZipArchive archive = new ZipArchive(stream, ZipArchiveMode.Read))
                    {
                        int count = 0;
                        const string prefix = "ppt/slides/slide";
                        foreach (ZipArchiveEntry entry in archive.Entries)
                        {
                            string entryName = entry.FullName;
                            if (!entryName.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;
                            if (!entryName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) continue;
                            string middle = entryName.Substring(prefix.Length);
                            if (middle.Length <= 4) continue;
                            if (middle.IndexOf('/') >= 0) continue;
                            count++;
                        }
                        return count > 0 ? count : -1;
                    }
                }
            }
            catch (Exception)
            {
                return -1;
            }
        }

        private static string FormatSize(long bytes)
        {
            try { return FixReport.FormatBytes(bytes); }
            catch (Exception) { return bytes + " B"; }
        }

        private void RemoveSelectedRows()
        {
            if (_running) return;
            if (_filesList.SelectedItems.Count == 0) return;
            List<FileRow> removing = new List<FileRow>();
            foreach (ListViewItem item in _filesList.SelectedItems)
            {
                FileRow row = item.Tag as FileRow;
                if (row != null) removing.Add(row);
            }
            foreach (FileRow row in removing)
            {
                _rows.Remove(row);
                if (row.Item != null) _filesList.Items.Remove(row.Item);
            }
            UpdateEmptyState();
            UpdateIdleStatus();
        }

        private void ClearRows()
        {
            if (_running) return;
            if (_rows.Count == 0) return;
            if (MessageBox.Show(this, "确定要清空文件列表吗？", "清空列表",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            _filesList.Items.Clear();
            _rows.Clear();
            UpdateEmptyState();
            UpdateIdleStatus();
            AppendLog(LogLevel.Info, "已清空文件列表。");
        }

        private void OnFilesMouseDown(object sender, MouseEventArgs e)
        {
            try
            {
                if (e.Button != MouseButtons.Right) return;
                ListViewItem item = _filesList.GetItemAt(e.X, e.Y);
                if (item == null) return;
                _filesList.SelectedItems.Clear();
                item.Selected = true;
                item.Focused = true;
            }
            catch (Exception) { }
        }

        private void OnFilesDragEnter(object sender, DragEventArgs e)
        {
            if (_running)
            {
                e.Effect = DragDropEffects.None;
                return;
            }
            if (e.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy;
            else e.Effect = DragDropEffects.None;
        }

        private void OnFilesDragDrop(object sender, DragEventArgs e)
        {
            if (_running) return;
            try
            {
                string[] paths = e.Data == null ? null : e.Data.GetData(DataFormats.FileDrop) as string[];
                if (paths != null) AddFilesFromPaths(paths);
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "拖拽添加文件失败：" + ex.Message);
            }
        }

        private void AdjustNameColumn()
        {
            if (_filesList == null || _filesList.Columns.Count < 5) return;
            if (_filesList.ClientSize.Width <= 0) return;
            int others = 0;
            for (int i = 1; i < _filesList.Columns.Count; i++) others += _filesList.Columns[i].Width;
            int width = _filesList.ClientSize.Width - others - 4;
            if (width < 150) width = 150;
            _filesList.Columns[0].Width = width;
        }

        private void UpdateEmptyState()
        {
            if (_emptyHint == null || _filesList == null) return;
            bool empty = _filesList.Items.Count == 0;
            _emptyHint.Visible = empty;
            _filesList.Visible = !empty;
            if (empty) _emptyHint.BringToFront();
            if (_filesHeading != null)
            {
                _filesHeading.Note = empty
                    ? "尚未添加文件"
                    : _rows.Count + " 个文件 · " + FormatSize(TotalFileSize());
            }
            if (_metaQueue != null)
            {
                _metaQueue.Value = _rows.Count == 0 ? "0 个文件" : _rows.Count + " 个 · " + FormatSize(TotalFileSize());
            }
            if (_riskText != null)
            {
                int failed = 0;
                foreach (FileRow row in _rows)
                {
                    if (row.State == RowState.Failed) failed++;
                }
                if (_rows.Count == 0)
                {
                    _riskText.Text = "添加文件后，这里会显示本次批次的字体与排版风险摘要。";
                }
                else if (failed > 0)
                {
                    _riskText.Text = "预计 " + failed + " 个文件需要关注。先诊断，再决定固化或映射；运行日志里有逐条原因。";
                }
                else
                {
                    _riskText.Text = _rows.Count + " 个文件已进入队列。处理中可继续查看逐文件状态，随时取消剩余任务。";
                }
            }
            if (_btnStart != null && !_running)
            {
                string baseText = ModeStartTexts[_currentModeIndex];
                _btnStart.Text = _rows.Count > 0 ? baseText + "  " + _rows.Count + " 个文件" : baseText;
            }
            UpdateFileButtons();
        }

        private long TotalFileSize()
        {
            long total = 0;
            foreach (FileRow row in _rows) total += row.SizeBytes;
            return total;
        }

        private void UpdateFileButtons()
        {
            if (_btnRemove == null) return;
            _btnRemove.Enabled = !_running && _filesList.SelectedItems.Count > 0;
            _btnClear.Enabled = !_running && _rows.Count > 0;
        }

        private void UpdateRowVisual(FileRow row)
        {
            if (row == null || row.Item == null) return;
            ListViewItem item = row.Item;
            string status;
            Color color;
            switch (row.State)
            {
                case RowState.Running:
                    status = "处理中…";
                    color = UiTheme.Accent;
                    break;
                case RowState.Success:
                    status = "成功";
                    color = UiTheme.Green;
                    break;
                case RowState.Failed:
                    status = "失败";
                    color = UiTheme.Red;
                    break;
                case RowState.Skipped:
                    status = "已跳过";
                    color = UiTheme.Amber;
                    break;
                default:
                    status = "等待处理";
                    color = UiTheme.TextMuted;
                    break;
            }
            if (item.SubItems.Count >= 5)
            {
                item.SubItems[3].Text = status;
                item.SubItems[3].ForeColor = color;
                item.SubItems[3].Font = row.State == RowState.Pending ? UiTheme.Body : UiTheme.BodyBold;
                item.SubItems[1].Text = row.Pages > 0 ? row.Pages.ToString() : "-";
                item.SubItems[2].Text = FormatSize(row.SizeBytes);
                string output = "-";
                if (row.Result != null && !string.IsNullOrEmpty(row.Result.OutputPath))
                {
                    try
                    {
                        output = Directory.Exists(row.Result.OutputPath)
                            ? row.Result.OutputPath
                            : Path.GetFileName(row.Result.OutputPath);
                    }
                    catch (Exception)
                    {
                        output = row.Result.OutputPath;
                    }
                    item.ToolTipText = row.Result.OutputPath;
                }
                else if (row.Result != null && !string.IsNullOrEmpty(row.Result.ErrorMessage))
                {
                    item.ToolTipText = row.Result.ErrorMessage;
                }
                item.SubItems[4].Text = output;
            }
        }

        private FileRow RowFromSelection()
        {
            if (_filesList == null || _filesList.SelectedItems.Count == 0) return null;
            return _filesList.SelectedItems[0].Tag as FileRow;
        }

        private void UpdateItemMenu()
        {
            FileRow row = RowFromSelection();
            bool hasOutput = false;
            bool hasReport = false;
            if (row != null && row.Result != null)
            {
                hasOutput = !string.IsNullOrEmpty(row.Result.OutputPath)
                    && (File.Exists(row.Result.OutputPath) || Directory.Exists(row.Result.OutputPath));
                hasReport = row.Result.Report != null;
            }
            _menuOpenFile.Enabled = hasOutput;
            _menuOpenFolder.Enabled = hasOutput || (row != null && File.Exists(row.FullPath));
            _menuViewReport.Enabled = hasReport;
            _menuRemove.Enabled = row != null;
        }

        private void OpenRowOutput(FileRow row)
        {
            if (row == null) return;
            try
            {
                if (row.Result != null && !string.IsNullOrEmpty(row.Result.OutputPath))
                {
                    string output = row.Result.OutputPath;
                    if (File.Exists(output) || Directory.Exists(output))
                    {
                        Process.Start(output);
                        return;
                    }
                }
                if (row.Result != null && !row.Result.Success && !string.IsNullOrEmpty(row.Result.ErrorMessage))
                {
                    MessageBox.Show(this, row.FileName + " 处理未成功：\r\n" + row.Result.ErrorMessage,
                        "无法打开输出", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                MessageBox.Show(this, "该文件还没有可打开的输出。请先点击「" + _btnStart.Text + "」。",
                    "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "打开输出失败：" + row.FileName + "（" + ex.Message + "）");
            }
        }

        private void OpenContainingFolder(FileRow row)
        {
            if (row == null) return;
            try
            {
                string target = null;
                if (row.Result != null && !string.IsNullOrEmpty(row.Result.OutputPath))
                {
                    if (Directory.Exists(row.Result.OutputPath)) target = row.Result.OutputPath;
                    else if (File.Exists(row.Result.OutputPath)) target = row.Result.OutputPath;
                }
                if (target != null && Directory.Exists(target))
                {
                    Process.Start("explorer.exe", "\"" + target + "\"");
                    return;
                }
                if (target != null && File.Exists(target))
                {
                    Process.Start("explorer.exe", "/select,\"" + target + "\"");
                    return;
                }
                if (File.Exists(row.FullPath))
                {
                    Process.Start("explorer.exe", "/select,\"" + row.FullPath + "\"");
                    return;
                }
                AppendLog(LogLevel.Warn, "找不到可打开的文件夹：" + row.FileName);
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "打开所在文件夹失败：" + ex.Message);
            }
        }

        private void ShowRowReport(FileRow row)
        {
            if (row == null || row.Result == null) return;
            try
            {
                using (ReportDialog dlg = new ReportDialog(row.Result))
                {
                    dlg.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "查看报告失败：" + ex.Message);
            }
        }

        // ==================== 映射表 / UOS 清单 ====================
        private void EditMapping()
        {
            if (_running) return;
            try
            {
                using (MappingDialog dlg = new MappingDialog(_mapping, _builtinMapping, _mappingUosFonts, _mappingPath))
                {
                    if (dlg.ShowDialog(this) != DialogResult.OK || dlg.SavedMap == null) return;
                    _mapping = dlg.SavedMap;
                    _mappingUserExists = File.Exists(_mappingPath);
                    UpdateMappingSummary();
                    AppendLog(LogLevel.Info, "映射表已保存：" + _mappingPath + "（" + _mapping.Count + " 项）");
                }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "编辑映射表失败：" + ex.Message);
            }
        }

        private void UpdateMappingSummary()
        {
            if (_lblMappingSummary == null) return;
            string source = _mappingUserExists ? "用户映射" : "内置映射";
            _lblMappingSummary.Text = "当前：" + source + "（" + _mapping.Count + " 项）";
            if (_metaFont != null) _metaFont.Value = _mapping.Count + " 项映射";
        }

        private void UpdateUosLabels()
        {
            string text = _uosFontCount > 0
                ? "UOS 清单：已导入 " + _uosFontCount + " 个字体"
                : "UOS 清单：内置默认";
            if (_lblUosRemap != null) _lblUosRemap.Text = text;
            if (_lblUosPack != null) _lblUosPack.Text = text;
            if (_lblEmbedInfo != null) _lblEmbedInfo.Text = text;
        }

        private void ImportUosFontList()
        {
            if (_running) return;
            try
            {
                using (OpenFileDialog dlg = new OpenFileDialog())
                {
                    dlg.Title = "导入 UOS 字体清单";
                    dlg.Filter = "文本文件 (*.txt)|*.txt|所有文件 (*.*)|*.*";
                    dlg.CheckFileExists = true;
                    if (dlg.ShowDialog(this) != DialogResult.OK) return;

                    List<string> fonts = GuiJson.ParseFontList(GuiUtil.ReadTextAuto(dlg.FileName));
                    if (fonts.Count == 0)
                    {
                        MessageBox.Show(this, "所选文件中没有找到字体名。\r\n请确认文件每行写一个字体名（在 UOS 上用 fc-list 导出即可）。",
                            "导入 UOS 字体清单", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    StringBuilder sb = new StringBuilder();
                    sb.AppendLine("# UOS 字体清单（每行一个字体名）：由 PPT 到 UOS 兼容工具导入");
                    sb.AppendLine("# 来源文件：" + Path.GetFileName(dlg.FileName));
                    sb.AppendLine("# 导入时间：" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                    foreach (string font in fonts) sb.AppendLine(font);
                    File.WriteAllText(_uosFontListPath, sb.ToString(), new UTF8Encoding(false));
                    _uosFontCount = fonts.Count;
                    UpdateUosLabels();
                    AppendLog(LogLevel.Info, "已导入 UOS 字体清单：" + fonts.Count + " 个字体（" + _uosFontListPath + "）");
                    MessageBox.Show(this, "已导入 " + fonts.Count + " 个字体名，保存在程序同目录的 uos_fonts.user.txt。\r\n字体映射时会用它判断替换字体在 UOS 上是否存在。",
                        "导入完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "导入 UOS 字体清单失败：" + ex.Message);
                MessageBox.Show(this, "导入失败：" + ex.Message, "导入 UOS 字体清单",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ==================== 输出目录 ====================
        private void UpdateOutputControls()
        {
            if (_txtOutDir == null) return;
            bool sameDir = _chkSameDir.Checked;
            if (sameDir)
            {
                _txtOutDir.Text = SameDirPlaceholder;
                _txtOutDir.Enabled = false;
            }
            else
            {
                if (_txtOutDir.Text == SameDirPlaceholder) _txtOutDir.Text = "";
                _txtOutDir.Enabled = !_running;
            }
        }

        private void BrowseOutputDir()
        {
            if (_running) return;
            try
            {
                if (_chkSameDir.Checked) _chkSameDir.Checked = false;
                using (FolderBrowserDialog dlg = new FolderBrowserDialog())
                {
                    dlg.Description = "选择处理结果的输出目录";
                    dlg.ShowNewFolderButton = true;
                    if (!string.IsNullOrEmpty(_txtOutDir.Text) && Directory.Exists(_txtOutDir.Text))
                        dlg.SelectedPath = _txtOutDir.Text;
                    if (dlg.ShowDialog(this) == DialogResult.OK)
                    {
                        _txtOutDir.Text = dlg.SelectedPath;
                        _txtOutDir.Enabled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "选择输出目录失败：" + ex.Message);
            }
        }

        private bool ResolveOutputDir(out string dir, out string error)
        {
            dir = null;
            error = null;
            if (_chkSameDir.Checked) return true;
            string text = _txtOutDir.Text.Trim();
            if (text.Length == 0 || text == SameDirPlaceholder)
            {
                error = "请点击「浏览…」选择输出目录，或勾选「与源文件同目录」。";
                return false;
            }
            try
            {
                dir = Path.GetFullPath(text);
                Directory.CreateDirectory(dir);
            }
            catch (Exception ex)
            {
                error = "输出目录不可用：" + ex.Message;
                return false;
            }
            return true;
        }

        // ==================== 开始处理 ====================
        private void StartProcessing()
        {
            if (_running) return;
            try
            {
                if (_rows.Count == 0)
                {
                    MessageBox.Show(this, "请先添加要处理的 PPT 文件（.pptx / .pptm）。",
                        "PPT 到 UOS 兼容工具", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                if (_currentModeIndex == 1 && !_officeAvailable)
                {
                    if (MessageBox.Show(this,
                            "未检测到 PowerPoint（或 WPS 演示），排版固化可能失败。\r\n建议改用「字体映射」模式。仍要继续吗？",
                            "排版固化不可用", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                        return;
                }

                string outDir;
                string error;
                if (!ResolveOutputDir(out outDir, out error))
                {
                    MessageBox.Show(this, error, "输出目录", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                FixOptions options = BuildOptions(outDir);

                foreach (FileRow row in _rows)
                {
                    row.State = RowState.Pending;
                    row.Result = null;
                    row.Item.ToolTipText = row.FullPath;
                    UpdateRowVisual(row);
                }

                BatchJob job = new BatchJob();
                job.Rows = new List<FileRow>(_rows);
                job.Options = options;
                job.Mode = options.Mode;
                _job = job;
                _cancelRequested = false;
                _currentFileIndex = 0;
                _totalFiles = job.Rows.Count;
                _progress.Value = 0;
                _lblStage.Text = "准备中…";
                _lblStatus.ForeColor = UiTheme.TextMuted;
                _lblStatus.Text = "开始处理 " + _totalFiles + " 个文件…";

                SetRunning(true);
                AppendLog(LogLevel.Info, "开始处理 " + _totalFiles + " 个文件，模式：" + FixOptions.ModeName(options.Mode) + "。");

                _runStopwatch = Stopwatch.StartNew();
                _runElapsedMs = 0;

                Thread worker = new Thread(new ParameterizedThreadStart(WorkerMain));
                worker.IsBackground = true;
                worker.Name = "PPTUOS-Worker";
                try { worker.SetApartmentState(ApartmentState.STA); }
                catch (Exception) { }
                worker.Start(job);
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "启动处理失败：" + ex.Message);
                SetRunning(false);
                _lblStatus.ForeColor = UiTheme.Red;
                _lblStatus.Text = "启动失败：" + ex.Message;
            }
        }

        private FixOptions BuildOptions(string outDir)
        {
            FixOptions options = new FixOptions();
            FixMode mode = (FixMode)_currentModeIndex;
            options.Mode = mode;
            options.OutputDir = outDir;
            options.UosFontListPath = File.Exists(_uosFontListPath) ? _uosFontListPath : null;

            switch (mode)
            {
                case FixMode.Diagnose:
                    options.OutputDir = _rdoReportBeside.Checked ? null : outDir;
                    break;

                case FixMode.Flatten:
                    int dpi = 150;
                    try
                    {
                        if (_cboDpi.SelectedItem != null) int.TryParse(_cboDpi.SelectedItem.ToString(), out dpi);
                    }
                    catch (Exception) { dpi = 150; }
                    if (dpi < 72) dpi = 72;
                    if (dpi > 600) dpi = 600;
                    options.Dpi = dpi;
                    options.JpegQualityMode = _rdoJpg.Checked;
                    options.ExportPdf = _chkPdf.Checked;
                    options.KeepTransitions = _chkTransitions.Checked;
                    options.PreserveAnimations = _chkAnimations.Checked;
                    options.BackupEditable = _chkFlattenBackup.Checked;
                    break;

                case FixMode.Remap:
                    string suffix = _txtSuffix.Text.Trim();
                    if (suffix.Length == 0) suffix = "_UOS";
                    suffix = GuiUtil.SafeFileName(suffix);
                    if (suffix.Length == 0) suffix = "_UOS";
                    options.OutputSuffix = suffix;
                    options.FixLineSpacing = _chkFixSpacing.Checked;
                    options.LockAutoFit = _chkLockAutoFit.Checked;
                    options.BackupEditable = _chkRemapBackup.Checked;
                    options.MappingPath = _mappingUserExists ? _mappingPath : null;
                    if (_cboSingleFamily.SelectedIndex > 0)
                    {
                        string family = _cboSingleFamily.SelectedItem == null ? null : _cboSingleFamily.SelectedItem.ToString();
                        options.SingleFamily = string.IsNullOrEmpty(family) ? null : family;
                    }
                    break;

                case FixMode.FontPack:
                    options.FontPackAll = _rdoPackAll.Checked;
                    break;

                case FixMode.EmbedFonts:
                    options.EmbedFallbackRemap = _chkEmbedRemap.Checked;
                    break;
            }
            return options;
        }

        private void WorkerMain(object state)
        {
            BatchJob job = state as BatchJob;
            if (job == null) return;
            int total = job.Rows.Count;
            try
            {
                for (int i = 0; i < total; i++)
                {
                    if (_cancelRequested) break;
                    FileRow row = job.Rows[i];
                    int index = i;
                    PostToUi(delegate { MarkFileRunning(index); });

                    FileResult result = null;
                    try
                    {
                        if (!File.Exists(row.FullPath))
                        {
                            result = new FileResult();
                            result.SourcePath = row.FullPath;
                            result.Mode = job.Mode;
                            result.Success = false;
                            result.ErrorMessage = "文件不存在或已被移动，无法处理。";
                        }
                        else
                        {
                            FixOptions fileOptions = job.Options.Clone();
                            if (job.Mode == FixMode.Diagnose)
                            {
                                result = Engine.Diagnose(row.FullPath, fileOptions);
                                if (result != null && result.Success) WriteDiagnoseReport(row, fileOptions, result);
                            }
                            else
                            {
                                result = Engine.Fix(row.FullPath, fileOptions, OnEngineProgress, IsCancelled);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        result = new FileResult();
                        result.SourcePath = row.FullPath;
                        result.Mode = job.Mode;
                        result.Success = false;
                        result.ErrorMessage = "处理时发生异常：" + ex.Message;
                    }

                    FileResult captured = result;
                    PostToUi(delegate { ApplyResult(index, captured); });
                }
            }
            catch (Exception ex)
            {
                PostToUi(delegate { AppendLog(LogLevel.Error, "后台处理线程异常终止：" + ex.Message); });
            }
            finally
            {
                try
                {
                    if (_runStopwatch != null)
                    {
                        _runStopwatch.Stop();
                        _runElapsedMs = _runStopwatch.ElapsedMilliseconds;
                    }
                }
                catch (Exception) { }
                PostToUi(FinalizeBatch);
            }
        }

        private void WriteDiagnoseReport(FileRow row, FixOptions options, FileResult result)
        {
            string targetForMessage = row.FullPath;
            try
            {
                string dir = string.IsNullOrEmpty(options.OutputDir) ? Path.GetDirectoryName(row.FullPath) : options.OutputDir;
                if (string.IsNullOrEmpty(dir)) dir = _exeDir;
                if (result.Report == null) result.Report = new FixReport();
                dir = Engine.ChooseWritableDir(dir, result.Warnings, "报告");
                string path = Path.Combine(dir, Path.GetFileNameWithoutExtension(row.FullPath) + "_诊断报告.html");
                targetForMessage = path;
                File.WriteAllText(path, result.Report.ToHtml(), new UTF8Encoding(false));
                result.OutputPath = path;
            }
            catch (Exception ex)
            {
                result.Success = false;
                result.ErrorMessage = Engine.DescribeWriteDenied(targetForMessage, ex);
            }
        }

        private bool IsCancelled()
        {
            return _cancelRequested;
        }

        private void OnEngineProgress(ProgressInfo info)
        {
            if (info == null) return;
            int index = _currentFileIndex;
            int total = _totalFiles;
            int percent = info.Percent;
            string stageText;
            if (!string.IsNullOrEmpty(info.Stage) && !string.IsNullOrEmpty(info.Message))
                stageText = info.Stage + "：" + info.Message;
            else if (!string.IsNullOrEmpty(info.Stage))
                stageText = info.Stage;
            else
                stageText = info.Message == null ? "" : info.Message;

            int overall = 0;
            if (percent >= 0)
            {
                if (percent > 100) percent = 100;
                overall = total <= 0 ? percent : (index * 100 + percent) / total;
                if (overall < 0) overall = 0;
                if (overall > 100) overall = 100;
            }

            PostToUi(delegate
            {
                if (_progress == null) return;
                if (_progress.Value != overall) _progress.Value = overall;
                if (_lblStage != null && stageText.Length > 0) _lblStage.Text = stageText;
                if (_runPercent != null) _runPercent.Text = overall + "%";
                if (_runStage != null && stageText.Length > 0) _runStage.Text = stageText;
                if (_runFile != null)
                {
                    _runFile.Text = "第 " + Math.Min(_totalFiles, _currentFileIndex + 1) + " / " + _totalFiles + " 个文件";
                }
            });
        }

        // ==================== UI 线程回调 ====================
        private void PostToUi(MethodInvoker action)
        {
            if (action == null) return;
            try
            {
                if (IsDisposed || !IsHandleCreated) return;
                BeginInvoke(action);
            }
            catch (Exception)
            {
            }
        }

        private void MarkFileRunning(int index)
        {
            if (_job == null || index < 0 || index >= _job.Rows.Count) return;
            FileRow row = _job.Rows[index];
            row.State = RowState.Running;
            UpdateRowVisual(row);
            _currentFileIndex = index;
            int overall = _totalFiles <= 0 ? 0 : (index * 100) / _totalFiles;
            if (_progress.Value != overall) _progress.Value = overall;
            _lblStage.Text = "正在处理（" + (index + 1) + "/" + _totalFiles + "）：" + row.FileName;
            _lblStatus.ForeColor = UiTheme.TextMuted;
            _lblStatus.Text = "正在处理：" + row.FileName;
            if (_runPercent != null) _runPercent.Text = overall + "%";
            if (_runFile != null) _runFile.Text = "第 " + (index + 1) + " / " + _totalFiles + " 个文件 · " + row.FileName;
            if (_headTitle != null) _headTitle.Text = "第 " + (index + 1) + " 个文件 · 处理中";
        }

        private void ApplyResult(int index, FileResult result)
        {
            if (_job == null || index < 0 || index >= _job.Rows.Count) return;
            FileRow row = _job.Rows[index];
            row.Result = result;

            if (result == null)
            {
                row.State = RowState.Failed;
            }
            else if (result.Success)
            {
                row.State = RowState.Success;
            }
            else if (!string.IsNullOrEmpty(result.ErrorMessage) && result.ErrorMessage == "已取消")
            {
                row.State = RowState.Skipped;
            }
            else
            {
                row.State = RowState.Failed;
            }
            UpdateRowVisual(row);

            if (row.State == RowState.Success)
            {
                long elapsed = result == null ? 0 : result.ElapsedMs;
                string extra = elapsed > 0 ? "，用时 " + GuiUtil.FormatElapsed(elapsed) : "";
                AppendLog(LogLevel.Success, row.FileName + "：处理成功" + extra + "。");
            }
            else if (row.State == RowState.Skipped)
            {
                AppendLog(LogLevel.Warn, row.FileName + "：已取消。");
            }
            else
            {
                string message = result == null || string.IsNullOrEmpty(result.ErrorMessage) ? "未知原因" : result.ErrorMessage;
                AppendLog(LogLevel.Error, row.FileName + "：处理失败（" + message + "）");
            }

            if (result != null && result.Warnings != null)
            {
                foreach (string warning in result.Warnings)
                {
                    if (!string.IsNullOrEmpty(warning)) AppendLog(LogLevel.Warn, row.FileName + "：" + warning);
                }
            }

            _lblStatus.Text = "已完成 " + (index + 1) + "/" + _totalFiles + "：" + row.FileName;
        }

        private void FinalizeBatch()
        {
            if (_job == null) return;
            int success = 0;
            int failed = 0;
            int skipped = 0;
            foreach (FileRow row in _job.Rows)
            {
                if (row.State == RowState.Pending || row.State == RowState.Running)
                {
                    row.State = RowState.Skipped;
                    UpdateRowVisual(row);
                }
                if (row.State == RowState.Success) success++;
                else if (row.State == RowState.Failed) failed++;
                else skipped++;
            }

            bool cancelled = _cancelRequested;
            SetRunning(false);
            _job = null;
            _currentFileIndex = 0;

            if (!cancelled && _progress.Value < 100) _progress.Value = 100;
            _lblStage.Text = cancelled ? "已取消" : "处理完成";

            string elapsedText = GuiUtil.FormatElapsed(_runElapsedMs);
            string summary = (cancelled ? "已取消" : "全部完成")
                + "：成功 " + success + " 个，失败 " + failed + " 个"
                + (skipped > 0 ? "，已跳过 " + skipped + " 个" : "")
                + "，用时 " + elapsedText + "。";
            _lblStatus.Text = summary;
            if (cancelled) _lblStatus.ForeColor = UiTheme.Amber;
            else if (failed > 0) _lblStatus.ForeColor = UiTheme.Red;
            else _lblStatus.ForeColor = UiTheme.Green;

            if (cancelled) AppendLog(LogLevel.Warn, summary);
            else if (failed > 0) AppendLog(LogLevel.Error, summary);
            else AppendLog(LogLevel.Success, summary);
        }

        private void SetRunning(bool running)
        {
            _running = running;
            foreach (Control control in _runControls)
            {
                if (control != null && !control.IsDisposed) control.Enabled = !running;
            }
            if (_btnStart != null) _btnStart.Enabled = !running;
            if (_btnCancel != null) _btnCancel.Enabled = running;
            if (_idlePanel != null) _idlePanel.Visible = !running;
            if (_runPanel != null) _runPanel.Visible = running;
            if (_headKicker != null) _headKicker.Text = running ? "RUNNING / 正在处理" : "WORKBENCH / 转换工作台";
            if (_headTitle != null) _headTitle.Text = running ? "正在处理文件" : ModeHeadlines[_currentModeIndex];
            if (_headSub != null)
            {
                _headSub.Text = running
                    ? "可随时取消，已完成文件的产物不会被删除。"
                    : ModeSubtitles[_currentModeIndex];
            }
            if (_filesHeading != null) _filesHeading.Caption = running ? "处理队列" : "待处理文件";
            if (_riskPanel != null) _riskPanel.Visible = !running;
            if (_riskRowStyle != null) _riskRowStyle.Height = running ? 0F : 58F;
            if (_retentionRowStyle != null) _retentionRowStyle.Height = running ? 0F : 64F;
            if (_retentionPanel != null) _retentionPanel.Visible = !running && _currentModeIndex == 1;
            if (_filesLayout != null) _filesLayout.PerformLayout();
            if (running) Text = "PPT 到 UOS 兼容工具 - 正在处理…";
            else Text = "PPT 到 UOS 兼容工具";
            UpdateOutputControls();
            UpdateFileButtons();
        }

        private void RequestCancel()
        {
            if (!_running) return;
            _cancelRequested = true;
            _btnCancel.Enabled = false;
            _lblStage.Text = "正在取消，等待当前文件收尾…";
            AppendLog(LogLevel.Warn, "已请求取消：当前文件完成后停止。");
        }

        // ==================== 日志 ====================
        private void AppendLog(LogLevel level, string message)
        {
            try
            {
                if (_log == null || _log.IsDisposed) return;
                if (message == null) message = "";
                Color color;
                switch (level)
                {
                    case LogLevel.Success: color = UiTheme.Green; break;
                    case LogLevel.Warn: color = UiTheme.Amber; break;
                    case LogLevel.Error: color = UiTheme.Red; break;
                    default: color = UiTheme.TextMain; break;
                }
                string stamp = DateTime.Now.ToString("HH:mm:ss");
                _log.SelectionStart = _log.TextLength;
                _log.SelectionLength = 0;
                _log.SelectionColor = UiTheme.MutedLight;
                _log.AppendText("[" + stamp + "] ");
                _log.SelectionColor = color;
                _log.AppendText(message + Environment.NewLine);
                _log.SelectionColor = _log.ForeColor;
                _log.SelectionStart = _log.TextLength;
                _log.ScrollToCaret();
                _log.AddLine(stamp, message, color);

                if (_log.TextLength > 80000)
                {
                    int cut = _log.TextLength - 50000;
                    _log.Select(0, cut);
                    _log.SelectedText = "";
                }
            }
            catch (Exception)
            {
            }
        }

        private void CopyLog()
        {
            try
            {
                if (_log == null || _log.TextLength == 0) return;
                Clipboard.SetText(_log.Text);
                AppendLog(LogLevel.Info, "已复制全部日志到剪贴板。");
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "复制日志失败：" + ex.Message, "复制失败",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // ==================== 对话框 ====================
        private void ShowHelp()
        {
            try
            {
                using (HelpDialog dlg = new HelpDialog())
                {
                    dlg.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "打开帮助失败：" + ex.Message);
            }
        }

        private void ShowAbout()
        {
            try
            {
                using (AboutDialog dlg = new AboutDialog())
                {
                    dlg.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                AppendLog(LogLevel.Error, "打开关于失败：" + ex.Message);
            }
        }

        // ==================== 演示数据（仅 --uipreview 截图自查用） ====================
        private void SetDemoData()
        {
            try
            {
                AddDemoRow("季度经营分析_2026.pptx", "D:\\演示\\季度经营分析_2026.pptx", 18, 4390000L,
                    RowState.Success, "季度经营分析_2026_UOS.pptx");
                AddDemoRow("产品路线图（对外版）.pptx", "D:\\演示\\产品路线图（对外版）.pptx", 12, 2840000L,
                    RowState.Failed, null);
                AddDemoRow("新员工培训_第三讲.pptm", "D:\\演示\\新员工培训_第三讲.pptm", 32, 6120000L,
                    RowState.Pending, null);

                AppendLog(LogLevel.Warn, "产品路线图（对外版）.pptx：第 9 页检测到固定行距，有串行风险。");
                AppendLog(LogLevel.Success, "季度经营分析_2026.pptx：全部 18 页已固化，用时 12.4 秒。");
                _lblStatus.Text = "就绪：共 3 个文件，确认模式与输出目录后点击「" + _btnStart.Text + "」。";
                _lblStatus.ForeColor = UiTheme.TextMuted;
                _lblStage.Text = "等待开始";
                UpdateEmptyState();
            }
            catch (Exception) { }
        }

        private void AddDemoRow(string name, string fullPath, int pages, long size, RowState state, string outputName)
        {
            FileRow row = new FileRow();
            row.FullPath = fullPath;
            row.FileName = name;
            row.SizeBytes = size;
            row.Pages = pages;
            row.State = state;
            if (state == RowState.Success)
            {
                FileResult result = new FileResult();
                result.SourcePath = fullPath;
                result.Mode = FixMode.Flatten;
                result.Success = true;
                result.OutputPath = Path.Combine("D:\\演示", outputName == null ? name : outputName);
                result.ElapsedMs = 12400;
                row.Result = result;
            }
            else if (state == RowState.Failed)
            {
                FileResult result = new FileResult();
                result.SourcePath = fullPath;
                result.Mode = FixMode.Flatten;
                result.Success = false;
                result.ErrorMessage = "第 9 页无法渲染（源文件引用了缺失的图片）。";
                row.Result = result;
            }
            ListViewItem item = CreateListItem(row);
            _filesList.Items.Add(item);
            _rows.Add(row);
            UpdateRowVisual(row);
        }
    }
}
