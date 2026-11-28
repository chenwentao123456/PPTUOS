# PPTUOS — PPT 跨平台排版修复器（Windows → 统信 UOS）

## 0. 背景与目标

在 Windows 上用 PowerPoint 制作的 .pptx，拿到统信 UOS（WPS Office / LibreOffice）打开时经常出现：

1. **字体错误**：Windows 专有字体（微软雅黑、宋体、等线、黑体、楷体、仿宋、方正系列…）在 UOS 不存在，被替换成其它字体，字形/字宽全变。
2. **串行**：替换字体后行高（ascent/descent/linegap）变大或变小，固定的“磅值行距”让相邻行互相压住。
3. **错位**：文本宽度变化导致自动换行位置改变、自动调整大小（spAutoFit）把文本框撑大或缩小，元素互相压盖、位置偏移。

`PPTUOS.exe` 是一个**单文件、免安装**的 Windows 桌面程序（C# WinForms，.NET Framework 4.x），提供四种处理方式：

| 模式 | 原理 | 结果 | 是否需要 Office |
|---|---|---|---|
| ① 排版固化 Flatten | 用本机 PowerPoint/WPS 把每页按原始排版**渲染成图片**，再把 pptx 每页替换为该整页图片 | UOS 上 100% 一致（图片不依赖字体），但不可编辑 | 需要 PowerPoint（推荐）或 WPS |
| ② 字体映射 Remap | 纯 OOXML 改写：把不可用字体换成 UOS 常见开源字体，并修主题字体、固定行距、自动调整 | 仍可编辑，视觉接近，不保证像素一致 | 不需要 |
| ③ 字体随行包 FontPack | 扫描用到的字体，导出字体文件 + UOS 一键安装脚本 + fontconfig 别名 | 在 UOS 装字体后等同原生 | 不需要 |
| ④ 诊断 Diagnose | 只扫描不动文件，输出字体清单/风险报告 | 报告（文本/HTML/CSV） | 不需要 |

关键工程结论（已在本机验证）：

- `Slide.Export(png, "PNG", w, h)` 可导出无损位图；`EMF`/`SVG` 导出仍以**字体**方式记录文字（EMF 里是 EMR_EXTTEXTOUTW + 字体名），到 UOS 依旧缺字体 → 不能用作固化格式。**固化必须用位图**。
- PowerPoint 自动化**不允许** `Application.Visible=False`（报 “Hiding the application window is not allowed”），必须 `Visible=True`，可再 `WindowState` 最小化。
- 包管理器网络被禁，**不能**加第三方依赖；只用 .NET Framework 自带：`System.IO.Compression`、`System.Xml.Linq`、`System.Drawing`、`Microsoft.CSharp`（dynamic COM）、WinForms。
- 编译：`csc.exe`（`C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe`），仅此一项，产物为单个 exe。

## 1. 目录与文件归属（写作用域）

```
PPTUOS/
  SPEC.md                     Lead
  build.ps1                   Lead
  src/CoreApi.cs              Lead   —— 对外数据契约（GUI 只依赖这个 + Engine）
  src/Engine.cs               Lead   —— static class Engine（真实实现入口）
  src/StubEngine.cs           Lead   —— 仅 -Gui 构建用的假 Engine
  src/Core/*.cs               Lead   —— 真实实现
  src/Gui/*.cs                gui-dev
  assets/*.sh, *.json, *.txt  qa-docs
  assets/app.ico              Lead
  test/*.py, test/*.ps1       qa-docs
  docs/*.md                   qa-docs
  out/                        build 产物
```

`build.ps1` 用法：

```powershell
# 完整构建（真实引擎 + GUI）→ out\PPTUOS.exe
powershell -ExecutionPolicy Bypass -File build.ps1
# 只构建 GUI（用 StubEngine，不依赖 Core 实现）→ out\PPTUOS_gui.exe
powershell -ExecutionPolicy Bypass -File build.ps1 -Gui
# 构建并跑引擎自检（无界面）
out\PPTUOS.exe --selftest
```

GUI 开发方只信 `src/CoreApi.cs`；两个构建目标里 `Engine` 的公开签名完全一致。

## 2. 对外契约（摘要，详见 src/CoreApi.cs）

```csharp
public enum FixMode { Diagnose, Flatten, Remap, FontPack }

public sealed class FixOptions {
    public FixMode Mode;
    public string OutputDir;        // null = 源文件所在目录
    public string OutputSuffix = "_UOS";   // 输出文件名后缀
    public int Dpi = 220;                 // Flatten
    public bool JpegQualityMode;          // false=PNG(默认), true=JPG
    public int JpegQuality = 92;
    public bool BackupEditable = true;    // 另存一份原始可编辑副本 *_原始可编辑.pptx
    public bool ExportPdf;               // Flatten 时顺便导出 PDF
    public bool FixLineSpacing = true;   // Remap：固定磅值行距 → 倍数行距
    public bool LockAutoFit = true;      // Remap：spAutoFit → noAutofit，防几何漂移
    public string SingleFamily;          // Remap：全文统一到某字体（null=按映射表逐字体替换）
    public string MappingPath;           // 自定义映射 JSON（null=内置）
    public string UosFontListPath;       // 自定义 UOS 字体清单（null=内置）
}

public sealed class ProgressInfo { public int Percent; public string Stage; public string Message; }

public sealed class FileResult {
    public string SourcePath; public FixMode Mode; public bool Success;
    public string OutputPath;            // 主产物（Diagnose 为报告路径，可为 null）
    public List<string> ExtraOutputs;    // 备份副本 / PDF 等
    public string ErrorMessage;
    public List<string> Warnings;
    public FixReport Report;
    public long ElapsedMs;
}

public sealed class FontUsage {
    public string Typeface; public int Count; public bool InTheme;
    public List<string> Categories;      // latin/ea/cs/theme/diagram/chart...
    public List<string> Parts;           // 出现位置（页/母版名，最多 5 条）
    public bool AvailableOnUos;          // 内置/自定义 UOS 清单中
    public string ReplaceWith;           // 建议替换（映射表）
    public string Risk;                  // "high"/"medium"/"low"
    public string Note;
}

public sealed class FixReport {
    public List<FontUsage> Fonts; public List<string> MissingOnUos;
    public Dictionary<string,string> AppliedMappings;
    public int SlidesTotal, SlidesFlattened, SlidesFallback;
    public long OutputBytes; public string SlideSize; public string OfficeHost;
    public List<string> Notes;
    public string ToPlainText(); public string ToHtml();
}

public static class Engine {
    public static FileResult Diagnose(string pptxPath, FixOptions opt);
    public static FileResult Fix(string pptxPath, FixOptions opt,
                                 Action<ProgressInfo> progress, Func<bool> isCancelled);
}
```

约定：
- `Fix` 永不修改源文件；所有产物写到 `OutputDir`（默认源目录），命名 `原名{suffix}.pptx`。
- `progress` 回调可在后台线程调用（约每页一次）；GUI 里必须 `Invoke` 回 UI 线程。
- `isCancelled` 返回 true 时应尽快停止并返回 `Success=false, ErrorMessage="已取消"`。
- 异常一律捕获成 `FileResult{Success=false, ErrorMessage}`，不向外抛。
- CLI（`src/Gui/Program.cs` 的 `--cli` 分支）契约：
  `PPTUOS.exe --cli --mode flatten|remap|fontpack|diagnose --out DIR [--dpi N] [--pdf] [--single-family NAME] file1.pptx [file2.pptx ...]`
  逐文件打印 `RESULT<TAB>ok|fail<TAB>输出路径<TAB>错误`；全部成功退出码 0，任一失败退出码 2。

## 3. 引擎实现要点

### 3.1 OOXML 包读写（Core/Zip.cs）
- 用 `System.IO.Compression.ZipArchive`。
- `PptxPackage`：`ExtractToDir()`、`Files()`、`ReadText(part)`、`WriteText(part, xml)`、`AddBinary(part, bytes)`、`Save(path)`。
- 保持 `[Content_Types].xml` 为第一个条目；DEFLATE 压缩。
- 所有 XML 用 `XDocument`（`PreserveWhitespace`）读写，命名空间常量集中放 `Core/Ooxml.cs`：
  `p, a, r, mc, p14, c, dgm` 等。

### 3.2 字体扫描（Core/FontScanner.cs）
扫描范围：`ppt/slides/*.xml`、`ppt/slideLayouts/*.xml`、`ppt/slideMasters/*.xml`、
`ppt/notesSlides/*.xml`、`ppt/notesMasters/*.xml`、`ppt/handoutMasters/*.xml`、
`ppt/theme/*.xml`、`ppt/charts/*.xml`、`ppt/diagrams/*.xml`。

命中元素：
- `//a:latin|a:ea|a:cs|a:sym` 的 `typeface` 属性；
- 主题 `//a:majorFont|a:minorFont` 下 `a:latin/a:ea/a:cs/a:font[@script]` 的 `typeface`；
- 图表 `//c:txPr//a:latin` 等。
忽略：空串、`+mn-lt` / `+mj-ea` / `+mn-cs`（主题引用，改主题即可）、`a:buFont` 点符号字体（单独统计但不算高危）。

产出 `FontUsage` 列表：字体名归一化（去首尾空格、大小写不敏感去重），统计出现次数与类别；
`InTheme` 表示出现在 theme 的 fontScheme；`Risk` 规则：
- UOS 清单无 + 名称命中 Windows 专有字体表 → high
- UOS 清单无 + 其它 → medium
- UOS 清单有 → low

### 3.3 字体目录与映射（Core/FontCatalog.cs）
内置 `assets/mapping.json`（由 qa-docs 提供，Lead 可先写初版），结构：
```json
{ "version": 1,
  "uosFonts": ["Noto Sans CJK SC", "Noto Serif CJK SC", "Source Han Sans SC", ...],
  "map": { "微软雅黑": ["Noto Sans CJK SC", "Source Han Sans SC"], ... } }
```
`map` 值可为字符串或数组（取第一个真正常用的）。匹配规则：精确名 → 去空格/大小写 → 子串（如 "微软雅黑 Light"→"微软雅黑"）。
`SingleFamily` 非空时，所有字体一律替换为该家族。

### 3.4 Remap（Core/RemapFixer.cs）
1. 所有扫描到的 `typeface`（含 theme 的 major/minorFont 各槽位、`a:font[@script]`）替换；
   `a:font[@script="Hans"]` 也按"中文字体"映射。
2. `FixLineSpacing`：段落若有 `a:lnSpc/a:spcPts val="N"`，改为 `a:lnSpc/a:spcPct val="{round(N/(maxRunSize*1.2)*100000)}"`，
   `maxRunSize` 取该段最大 `sz`（1/100 pt），缺省 1800；`spcPct` 范围限制 [50000, 300000]。
   同时处理 `<a:lnSpc><a:spcPct>`（保持不动）。
3. `LockAutoFit`：`a:spAutoFit` → `a:noAutofit`（保留 `a:normAutofit`）。
4. 同时把 `ppt/presentation.xml` 里 `<p:defaultTextStyle>` 的字体一并替换。
5. 输出前校验每个改写过的 part 能被 `XDocument.Parse` 回读；失败则该 part 原样保留并 warning。

### 3.5 Flatten（Core/FlattenFixer.cs + Core/OfficeCom.cs）
步骤：
1. COM 打开演示文稿（只读），读取 `PageSetup.SlideWidth/Height`（pt）→ 目标像素 = pt/72*dpi。
   逐页 `slide.Export(tmpPng, "PNG", pxW, pxH)`（或用 `Export` 4 参数）。
   COM 必须在 **STA** 线程；`Application.DisplayAlerts = ppAlertsNone`；
   `Presentations.Open(path, ReadOnly:=msoTrue, Untitled:=msoFalse, WithWindow:=msoFalse)`。
   PowerPoint 必须 `Visible=True`；打开后 `WindowState=ppWindowMinimized`，结束 `Quit()` 并释放所有 RCW。
   失败/超时 → 该页标记 fallback。
2. 纯 XML 重建（不依赖 COM）：复制源包到临时目录 →
   对每一页 `ppt/slides/slideN.xml`：
   - 在 `<p:spTree>` 中**删除**除 `p:nvGrpSpPr`、`p:grpSpPr` 外的所有子元素；
   - 追加整页 `<p:pic>`：`r:embed` 指向新图片 rel，`off(0,0)`，`ext = sldSz(cx,cy)`；
   - 在 `ppt/slides/_rels/slideN.xml.rels` 加 image Relationship（Id 不能与现有冲突，例如 `rIdUOSIMG`);
   - 图片写入 `ppt/media/pptuos_s{i:000}.png`；
   - `[Content_Types].xml` 若无 png/jpeg Default 则补。
3. `ExportPdf`：COM `pres.SaveAs(pdf, 32)`（ppSaveAsPDF）。
4. `BackupEditable`：把源文件字节复制为 `原名_原始可编辑.pptx`。
5. 输出：`原名_UOS.pptx`。若所有页都 fallback → Success=false。
6. 提示 Notes：动画/切换/视频/音频/超链接在图片页中丢失（写入 report.Notes）。

### 3.6 FontPack（Core/FontPack.cs）
1. 扫描字体 → 对每个非 UOS 字体在 Windows 注册表
   `HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts` 查文件名（值名形如 "微软雅黑 & 微软雅黑 Light (TrueType)"），
   文件在 `%WINDIR%\Fonts\`；也扫描 `%LOCALAPPDATA%\Microsoft\Windows\Fonts`。
2. 输出目录 `原名_UOS字体包/`：
   - `fonts/*.ttf|*.ttc`
   - `install-fonts.sh`（用户级安装到 `~/.local/share/fonts/pptuos/` + `fc-cache -f` + 安装结果校验）
   - `check-fonts.sh`（在 UOS 上列出系统已有字体，供回填）
   - `fonts.conf`（fontconfig 别名：把 Windows 字体名 alias 到开源字体，兜底）
   - `readme.txt`（版权提示：微软/方正等字体仅限本单位内部使用）
   - `fontpack.manifest.json`
3. 脚本模板从内嵌资源 `assets/install_fonts.sh`、`assets/check_fonts.sh` 读取，替换占位符
   `@@FONT_FILES@@`、`@@FONT_COUNT@@`、`@@GENERATED@@`；**必须保持 UTF-8 无 BOM、LF 换行**。

### 3.7 报告（Core/ReportWriter.cs）
`ToPlainText()` 输出可直接贴邮件/微信的中文报告；`ToHtml()` 输出带表格的单文件 HTML（内联 CSS，可打印）。
诊断模式同时导出 `原名_诊断报告.html`（或仅界面展示 + 用户点保存）。

## 4. GUI 要求（src/Gui/*.cs，gui-dev）

- 中文界面，WinForms，窗口 ~1080x760，可缩放，高 DPI 友好（`AutoScaleMode.Dpi`）。
- 顶部：模式选择（4 个 RadioButton/分段按钮 + 一句话说明），"添加文件/添加文件夹"、"清空"。
- 中部左：文件清单 ListView（文件名、大小、页数、状态、结果），支持拖拽添加（`AllowDrop`）。
- 中部右：选项面板（随模式切换显示/隐藏）：
  - Flatten：DPI（150/220/300/600 下拉 + 自定义）、格式 PNG/JPG、顺便导出 PDF、保留可编辑备份。
  - Remap：固定行距修正、锁定自动调整、统一字体下拉（含"不统一"）、映射表编辑按钮。
  - FontPack：包含全部字体 / 仅缺失字体。
- 底部：输出目录选择（默认"与源文件同目录"）、"开始处理"、"取消"、进度条 + 当前文件/页进度、日志 `RichTextBox`（等宽，自动滚动）。
- 双击结果行 → 打开输出文件；右键 → 打开所在目录。
- 菜单/按钮：帮助（显示 docs 摘要 + 常见问题）、关于、导入 UOS 字体清单（`check-fonts.sh` 的输出 txt）。
- 映射表编辑对话框：两列表格（Windows 字体 → UOS 字体），可增删改，保存到 exe 同级 `mapping.user.json`；"恢复内置"。
- 处理在后台线程（STA，因为 COM），UI 不卡死；进度分段（读取→渲染→重建→保存）。
- 失败必须以中文可读原因显示（如"未检测到 PowerPoint / WPS，无法使用排版固化模式"）。
- 关闭窗口前若在运行 → 询问。
- `Program.cs`：`--selftest` 交给 Engine；`--cli` 走命令行模式；其余启动 GUI。
- 自测要求：`build.ps1 -Gui` 必须零警告零错误通过；用 `DrawToBitmap` 生成一张界面截图 `docs/gui.png`（`--uipreview out.png` 隐藏参数）。

## 5. QA 要求（test/、docs/，qa-docs）

- `test/make_sample.py`（python-pptx，用本机 Python：`C:\Users\tian1\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe`）
  生成至少 4 个样本到 `test/samples/`：
  1. `sample_basic.pptx`：标题页 + 要点页，微软雅黑/宋体/Calibri 混排，16:9；
  2. `sample_dense.pptx`：密集正文、固定 20 磅行距、`spAutoFit` 文本框、表格、图表；
  3. `sample_4x3.pptx`：4:3 页面、母版/占位符、备注、隐藏页；
  4. `sample_big.pptx`：20 页以上，含图片、组合形状、旋转文字，用于性能/批处理测试。
- `test/verify.py`：对产物做结构校验（zip 完整、slide 数一致、每页恰好 1 个整页 pic、`r:embed` 存在、Content_Types 有 png/jpeg、可被 python-pptx 重新打开、字体已替换）；
  并调用 PowerPoint COM（PowerShell 内联或 python 通过 powershell）把产物重新渲染成 PNG，与原文件渲染结果对比：
  尺寸一致、平均像素差 MAD < 2.0（图片模式）、SSIM 可选。
- `test/qa.ps1`：一键跑完 4 个样本 × 4 个模式 + 校验，输出 `test/report.md` 摘要（通过/失败/耗时）。
- `docs/README.md`：项目说明、编译方法、依赖、验证结论。
- `docs/使用说明.md`：给最终用户（非程序员）的中文说明：四种模式怎么选、UOS 上怎么装字体、
  常见问题（固化后不能编辑怎么办、WPS/LibreOffice 差异、字体版权、宏/视频丢失）。
- `docs/帮助文本.md`：GUI"帮助"对话框用的纯文本（≤ 3KB）。
- 在 UOS 上运行的脚本必须用 `bash -n` 语法检查（本机 `C:\msys64\usr\bin\bash.exe` 可用）。

## 6. 已知风险与决定

1. **COM 不可用**（用户只装了 WPS 或没有 Office）：Flatten 报错并引导用 Remap/FontPack；自动尝试 `KWPP.Application`（WPS）。
2. **超大文件**：每页图片约 0.3–3MB；300DPI PNG 体积大 → 提供 JPG(质量92) 选项；报告里给出体积对比。
3. **图片页不可编辑**：默认同时输出 `_原始可编辑.pptx` 备份；UI 明示。
4. **字体版权**：FontPack 只导出，不内嵌进 pptx；脚本/说明里写明仅限内部使用。
5. **`.ppt` 旧格式**：先 COM 转存为 pptx（`SaveAs(ppSaveAsOpenXMLPresentation=24)`），日志提示。
6. **主题字体 vs 显式字体**：两者都要改，否则占位符文本（用 `+mj-lt`）仍会错。
