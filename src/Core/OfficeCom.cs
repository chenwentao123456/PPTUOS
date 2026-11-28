using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;

namespace PPTUOS
{
    /// <summary>COM 渲染结果。</summary>
    public sealed class ComExportResult
    {
        public List<string> Images = new List<string>();   // 与幻灯片顺序对应，失败页为 ""
        public string PdfPath = "";
        public int SlideCount;
        public string Host = "";                            // 如 "PowerPoint 16.0"
        public readonly List<string> Warnings = new List<string>();
    }

    /// <summary>逐形状截图结果：幻灯片序号(1 起) → 形状 id → 图片路径。</summary>
    public sealed class ShapeShotResult
    {
        public readonly Dictionary<int, Dictionary<int, string>> Files = new Dictionary<int, Dictionary<int, string>>();
        public string Host = "";
        public readonly List<string> Warnings = new List<string>();
    }

    /// <summary>
    /// 通过 PowerPoint（或 WPS）COM 自动化把每页幻灯片渲染成图片，并可导出 PDF。
    /// 约束（实测）：Visible 必须为 true，否则抛 “Hiding the application window is not allowed”；
    /// 因此渲染时窗口会短暂出现，我们尽量最小化。只关闭自己创建的实例，绝不 Quit 用户已开着的 PowerPoint。
    /// </summary>
    /// <summary>字体嵌入结果（PowerPoint 原生“嵌入 TrueType 字体”）。</summary>
    public sealed class FontEmbedResult
    {
        public bool Ok;
        public string OutputPath = "";
        public string Host = "";
        public List<string> Warnings = new List<string>();
    }

    /// <summary>差异层：形状在整页渲染中被 PowerPoint 绘制出的那部分像素（透明 PNG + 磅单位几何）。</summary>
    public sealed class LayerShot
    {
        public string Path;
        public double LeftPt, TopPt, WidthPt, HeightPt;
    }

    public static class OfficeCom
    {
        private const string PptProgId = "PowerPoint.Application";

        /// <summary>检测可用的渲染宿主；返回空串表示没有。</summary>
        public static string DetectHost()
        {
            string prog = FindProgId();
            if (prog == null) return "";
            bool wps = IsWps(prog);
            string ver = wps ? RegistryVersion("WPS") : RegistryVersion("PowerPoint");
            if (!wps) return ver != null ? "PowerPoint " + ver : "PowerPoint";
            return ver != null ? "WPS 演示 " + ver : "WPS 演示";
        }

        public static bool IsAvailable()
        {
            return FindProgId() != null;
        }

        private static string FindProgId()
        {
            if (Type.GetTypeFromProgID(PptProgId, false) != null) return PptProgId;
            return FindWpsProgId();
        }

        /// <summary>WPS 演示（金山）的自动化 ProgID 在不同版本/安装方式下并不统一，尽量多探几个。</summary>
        private static string FindWpsProgId()
        {
            string[] wpsIds = new string[] {
                "KWPP.Application", "Kwpp.Application", "kpp.Application",
                "WPP.Application", "wpp.Application", "Kingsoft.Presentation", "Kingsoft.WPP"
            };
            foreach (string id in wpsIds)
                if (Type.GetTypeFromProgID(id, false) != null) return id;
            return null;
        }

        /// <summary>本机是否注册了 Microsoft PowerPoint 的自动化接口。</summary>
        public static bool HasPowerPoint()
        {
            return Type.GetTypeFromProgID(PptProgId, false) != null;
        }

        /// <summary>本机是否注册了 WPS 演示的自动化接口。</summary>
        public static bool HasWps()
        {
            return FindWpsProgId() != null;
        }

        /// <summary>给 --check-office 用的多行检测说明。</summary>
        public static string DescribeHostDetail()
        {
            StringBuilder sb = new StringBuilder();
            string prog = FindProgId();
            sb.AppendLine(prog == null
                ? "可自动化的演示软件：未找到（「排版固化」不可用，「字体映射」「字体随行包」「诊断」不受影响）"
                : "可自动化的演示软件：" + DetectHost() + "（ProgID=" + prog + "）");
            sb.AppendLine("Microsoft PowerPoint：" + (HasPowerPoint() ? "已安装" : "未安装"));
            string wps = FindWpsProgId();
            sb.AppendLine("WPS 演示：" + (wps != null ? "已安装（ProgID=" + wps + "）" : "未安装"));
            return sb.ToString();
        }

        /// <summary>该 ProgID 是否是 WPS 演示（而不是 Microsoft PowerPoint）。</summary>
        private static bool IsWps(string progId)
        {
            return !string.Equals(progId, PptProgId, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>渲染宿主对应的进程名：PowerPoint 是 POWERPNT，WPS 演示通常是 wpp（旧版 wps）。</summary>
        private static string[] HostProcessNames(string progId)
        {
            return IsWps(progId) ? new string[] { "wpp", "wps", "KWPP" } : new string[] { "POWERPNT" };
        }

        private static string RegistryVersion(string product)
        {
            try
            {
                string[] roots = new string[] { @"Software\Microsoft\Office\", @"Software\Kingsoft\Office\" };
                foreach (string root in roots)
                {
                    using (RegistryKey baseKey = Registry.CurrentUser.OpenSubKey(root))
                    {
                        if (baseKey == null) continue;
                        foreach (string ver in baseKey.GetSubKeyNames())
                        {
                            using (RegistryKey app = baseKey.OpenSubKey(ver + @"\" + product))
                            {
                                if (app != null) return ver;
                            }
                        }
                    }
                    using (RegistryKey hklm = Registry.LocalMachine.OpenSubKey(root))
                    {
                        if (hklm == null) continue;
                        foreach (string ver in hklm.GetSubKeyNames())
                        {
                            using (RegistryKey app = hklm.OpenSubKey(ver + @"\" + product))
                            {
                                if (app != null) return ver;
                            }
                        }
                    }
                }
            }
            catch { }
            return null;
        }

        /// <summary>
        /// 渲染幻灯片为图片。pxWidth/pxHeight 为每页像素尺寸（已含 DPI 换算）。
        /// onSlide(当前页, 总页数)。返回的 Images 与页序对应。
        /// </summary>
        public static ComExportResult RenderSlides(string pptxPath, string tempDir, int pxWidth, int pxHeight,
                                                   bool useJpeg, bool exportPdf, string pdfPath,
                                                   Action<int, int> onSlide, Func<bool> isCancelled)
        {
            ComExportResult result = new ComExportResult();
            string progId = FindProgId();
            if (progId == null)
                throw new InvalidOperationException(
                    "未检测到 Microsoft PowerPoint，也没有找到可自动化调用的 WPS 演示。\n" +
                    "「排版固化」需要本机装有 PowerPoint 或 WPS 演示，把每页渲染成图片后写回 PPT。\n" +
                    "请安装 Microsoft Office 或 WPS Office 后重试；如果只是字体/行距问题，可改用「字体映射」模式" +
                    "（纯 XML 改写，不需要任何演示软件）。");

            if (!Directory.Exists(tempDir)) Directory.CreateDirectory(tempDir);

            string[] procNames = HostProcessNames(progId);
            HashSet<int> pidsBefore = HostPids(procNames);
            bool weCreated = pidsBefore.Count == 0;
            int ourPid = 0;
            object appObj = null;
            object presObj = null;
            try
            {
                appObj = CreateApplication(progId);
                ourPid = FindNewHostPid(pidsBefore, procNames);
                dynamic app = appObj;

                try { app.Visible = -1; } catch { }                    // msoTrue，必须显示，否则 Export 失败
                try { app.DisplayAlerts = 1; } catch { }               // ppAlertsNone
                try { result.Host = (IsWps(progId) ? "WPS 演示 " : "PowerPoint ") + app.Version; } catch { result.Host = DetectHost(); }
                try { app.WindowState = 2; } catch { }                 // ppWindowMinimized

                try
                {
                    presObj = app.Presentations.Open(pptxPath, -1, 0, -1); // 只读、无标题、带窗口
                }
                catch (COMException)
                {
                    presObj = app.Presentations.Open(pptxPath, -1, 0, 0);
                }
                dynamic pres = presObj;
                int count = (int)pres.Slides.Count;
                result.SlideCount = count;
                if (count <= 0) throw new InvalidDataException("演示文稿里没有幻灯片");

                string filter = useJpeg ? "JPG" : "PNG";
                string ext = useJpeg ? ".jpg" : ".png";
                bool firstFailureRetried = false;
                for (int i = 1; i <= count; i++)
                {
                    if (isCancelled != null && isCancelled()) break;
                    string imgPath = Path.Combine(tempDir, "slide" + i + ext);
                    bool ok = false;
                    for (int attempt = 0; attempt < 2 && !ok; attempt++)
                    {
                        try
                        {
                            dynamic slide = pres.Slides[i];
                            bool sized = TryExportSlide(slide, imgPath, filter, pxWidth, pxHeight);
                            if (!sized && i == 1)
                                result.Warnings.Add("该演示软件不支持指定渲染分辨率，已按幻灯片原始尺寸导出（清晰度可能略低）。");
                            if (!File.Exists(imgPath))
                                throw new IOException("导出后没有生成图片文件。");
                            ok = true;
                        }
                        catch (Exception ex)
                        {
                            if (attempt == 0)
                            {
                                // 常见原因：窗口最小化后 Export 被拒。恢复窗口再试一次。
                                try { app.WindowState = 1; } catch { }
                                if (!firstFailureRetried)
                                    firstFailureRetried = true;
                                else
                                    result.Warnings.Add("第 " + i + " 页渲染失败：" + ShortEx(ex));
                            }
                            else
                            {
                                result.Warnings.Add("第 " + i + " 页渲染失败：" + ShortEx(ex));
                            }
                        }
                    }
                    result.Images.Add(ok && File.Exists(imgPath) ? imgPath : "");
                    if (onSlide != null) onSlide(i, count);
                }

                if (exportPdf && !string.IsNullOrEmpty(pdfPath))
                {
                    try
                    {
                        ExportPdf(pres, pdfPath);
                        if (File.Exists(pdfPath)) result.PdfPath = pdfPath;
                        else result.Warnings.Add("PDF 导出未生成文件。");
                    }
                    catch (Exception ex)
                    {
                        result.Warnings.Add("PDF 导出失败：" + ShortEx(ex));
                    }
                }
            }
            finally
            {
                if (presObj != null)
                {
                    try { ((dynamic)presObj).Close(); } catch { }
                    try { Marshal.ReleaseComObject(presObj); } catch { }
                }
                if (appObj != null)
                {
                    if (weCreated || ourPid > 0)
                    {
                        try { ((dynamic)appObj).Quit(); } catch { }
                        try { Marshal.ReleaseComObject(appObj); } catch { }
                        // 只等待/清理本次自己启动的那个 POWERPNT 进程，避免残留无窗口实例把
                        // 后续的自动化全部拖死（CO_E_SERVER_EXEC_FAILURE）。
                        WaitForPidExit(ourPid > 0 ? ourPid : 0, weCreated, 5000, procNames);
                    }
                    else
                    {
                        try { Marshal.ReleaseComObject(appObj); } catch { }
                    }
                }
                else
                {
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
            }
            return result;
        }

        /// <summary>
        /// 逐形状导出透明 PNG（用于“保留页内动画”：把顶层形状换成同尺寸图片，<p:timing> 中的 spid 不变，
        /// 动画/出场顺序继续生效）。jobs 每项为 [幻灯片序号(1 起), 形状 id1, 形状 id2, ...]。
        /// </summary>
        public static ShapeShotResult RenderShapeShots(string pptxPath, string tempDir, double pxPerPoint,
            List<int[]> jobs, Action<int, int> onSlide, Func<bool> isCancelled)
        {
            ShapeShotResult result = new ShapeShotResult();
            string progId = FindProgId();
            if (progId == null) throw new InvalidOperationException("未检测到 Microsoft PowerPoint，也没有找到可自动化调用的 WPS 演示。");
            string[] procNames = HostProcessNames(progId);
            HashSet<int> pidsBefore = HostPids(procNames);
            bool weCreated = pidsBefore.Count == 0;
            int ourPid = 0;
            object appObj = null;
            object presObj = null;
            try
            {
                appObj = CreateApplication(progId);
                ourPid = FindNewHostPid(pidsBefore, procNames);
                dynamic app = appObj;
                try { app.Visible = -1; } catch { }
                try { app.DisplayAlerts = 1; } catch { }
                try { result.Host = (IsWps(progId) ? "WPS 演示 " : "PowerPoint ") + app.Version; } catch { result.Host = DetectHost(); }
                try { app.WindowState = 2; } catch { }
                try
                {
                    presObj = app.Presentations.Open(pptxPath, -1, 0, -1);
                }
                catch (COMException)
                {
                    presObj = app.Presentations.Open(pptxPath, -1, 0, 0);
                }
                dynamic pres = presObj;
                int slideCount = (int)pres.Slides.Count;
                int done = 0;
                foreach (int[] job in jobs)
                {
                    if (job == null || job.Length < 2) continue;
                    int slideNo = job[0];
                    if (slideNo < 1 || slideNo > slideCount) continue;
                    if (isCancelled != null && isCancelled()) break;
                    Dictionary<int, string> map = new Dictionary<int, string>();
                    HashSet<int> wanted = new HashSet<int>();
                    for (int k = 1; k < job.Length; k++) wanted.Add(job[k]);
                    try
                    {
                        dynamic slide = pres.Slides[slideNo];
                        foreach (object shObj in slide.Shapes)
                        {
                            dynamic shape = shObj;
                            int id = (int)shape.Id;
                            if (!wanted.Contains(id)) continue;
                            double wPt = (double)shape.Width;
                            double hPt = (double)shape.Height;
                            if (wPt <= 0 || hPt <= 0) continue;
                            string path = Path.Combine(tempDir, "sh" + slideNo + "_" + id + ".png");
                            // PowerPoint 的 Shape.Export(File, Filter, ScaleWidth, ScaleHeight) 第 3/4 参数是
                            // “百分比缩放”而不是像素：传像素会得到 2036×16 这类荒谬尺寸。这里只用 2 参数
                            // 导出（约 96 DPI、按形状外框等比、背景透明），再对可安全缩放的矢量形状临时
                            // 放大到目标 DPI 导出，最后恢复原几何，从而得到清晰图片。
                            int shapeType = 0;
                            try { shapeType = (int)shape.Type; } catch { }
                            bool canScale = shapeType != 3 && shapeType != 13 && shapeType != 16 && shapeType != 19;
                            double k = Math.Min(4.0, Math.Max(1.0, pxPerPoint / (96.0 / 72.0)));
                            bool scaled = false;
                            double left0 = 0, top0 = 0, w0 = wPt, h0 = hPt;
                            try
                            {
                                if (canScale && k > 1.02)
                                {
                                    try
                                    {
                                        left0 = (double)shape.Left; top0 = (double)shape.Top;
                                        shape.Left = left0 * k; shape.Top = top0 * k;
                                        shape.Width = wPt * k; shape.Height = hPt * k;
                                        scaled = true;
                                    }
                                    catch { scaled = false; }
                                }
                                try { shape.Export(path, 2); }   // ppShapeFormatPNG
                                catch (Exception ex) { result.Warnings.Add("第 " + slideNo + " 页形状 " + id + " 导出失败：" + ShortEx(ex)); }
                            }
                            finally
                            {
                                if (scaled)
                                {
                                    try { shape.Left = left0; shape.Top = top0; shape.Width = w0; shape.Height = h0; }
                                    catch { }
                                }
                            }
                            if (File.Exists(path)) map[id] = path;
                        }
                    }
                    catch (Exception ex)
                    {
                        result.Warnings.Add("第 " + slideNo + " 页形状导出失败：" + ShortEx(ex));
                    }
                    result.Files[slideNo] = map;
                    done++;
                    if (onSlide != null) onSlide(done, jobs.Count);
                }
            }
            finally
            {
                if (presObj != null)
                {
                    try { ((dynamic)presObj).Close(); } catch { }
                    try { Marshal.ReleaseComObject(presObj); } catch { }
                }
                if (appObj != null)
                {
                    if (weCreated || ourPid > 0)
                    {
                        try { ((dynamic)appObj).Quit(); } catch { }
                        try { Marshal.ReleaseComObject(appObj); } catch { }
                        WaitForPidExit(ourPid > 0 ? ourPid : 0, weCreated, 5000, procNames);
                    }
                    else
                    {
                        try { Marshal.ReleaseComObject(appObj); } catch { }
                    }
                }
                else
                {
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
            }
            return result;
        }

        /// <summary>
        /// 用 PowerPoint 的 CreateVideo 导出 MP4（完整保留切换、动画、音频）。返回生成的视频路径，
        /// 失败返回空串并写入 warnings。注意：CreateVideoStatus 的返回值并不可靠（实测有状态=2 但文件 0 字节、
        /// 状态=3 但文件完整可播），因此以“文件存在且大小稳定”为主要完成判据。
        /// </summary>
        public static string ExportVideo(string pptxPath, string mp4Path, int secondsPerSlide,
            int height, List<string> warnings)
        {
            string progId = FindProgId();
            if (progId == null) { warnings.Add("未检测到 PowerPoint，无法导出视频。"); return ""; }
            if (IsWps(progId)) { warnings.Add("WPS 演示不支持导出视频，已跳过（可用 PowerPoint 重试）。"); return ""; }
            if (File.Exists(mp4Path)) { try { File.Delete(mp4Path); } catch { } }
            string[] procNames = HostProcessNames(progId);
            HashSet<int> pidsBefore = HostPids(procNames);
            bool weCreated = pidsBefore.Count == 0;
            int ourPid = 0;
            object appObj = null;
            object presObj = null;
            try
            {
                appObj = CreateApplication(progId);
                ourPid = FindNewHostPid(pidsBefore, procNames);
                dynamic app = appObj;
                try { app.Visible = -1; } catch { }
                try { app.DisplayAlerts = 1; } catch { }
                try { app.WindowState = 2; } catch { }
                try { presObj = app.Presentations.Open(pptxPath, -1, 0, -1); }
                catch (COMException) { presObj = app.Presentations.Open(pptxPath, -1, 0, 0); }
                dynamic pres = presObj;
                pres.CreateVideo(mp4Path, true, secondsPerSlide, height, 30, 85);
                long lastSize = -1;
                int stable = 0;
                for (int i = 0; i < 300; i++)
                {
                    System.Threading.Thread.Sleep(2000);
                    long size = File.Exists(mp4Path) ? new FileInfo(mp4Path).Length : 0;
                    if (size > 0 && size == lastSize) { stable++; if (stable >= 3) break; }
                    else stable = 0;
                    lastSize = size;
                }
                if (File.Exists(mp4Path) && new FileInfo(mp4Path).Length > 0)
                {
                    System.Threading.Thread.Sleep(1000);
                    return mp4Path;
                }
                warnings.Add("视频导出超时或失败（未生成有效文件）。");
                return "";
            }
            catch (Exception ex)
            {
                warnings.Add("视频导出失败：" + ShortEx(ex));
                return "";
            }
            finally
            {
                if (presObj != null)
                {
                    try { ((dynamic)presObj).Close(); } catch { }
                    try { Marshal.ReleaseComObject(presObj); } catch { }
                }
                if (appObj != null)
                {
                    if (weCreated || ourPid > 0)
                    {
                        try { ((dynamic)appObj).Quit(); } catch { }
                        try { Marshal.ReleaseComObject(appObj); } catch { }
                        WaitForPidExit(ourPid > 0 ? ourPid : 0, weCreated, 5000, procNames);
                    }
                    else
                    {
                        try { Marshal.ReleaseComObject(appObj); } catch { }
                    }
                }
                else
                {
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
            }
        }

        /// <summary>
        /// 创建自动化对象。上一个实例刚 Quit 时，COM 的类工厂可能短暂不可用
        /// （RPC_E_DISCONNECTED：被调用的对象已与其客户端断开连接），这里做有限次重试。
        /// </summary>

        /// <summary>
        /// 为“保留页内动画”的页面生成形状叠加层：先用 PowerPoint 把该页待处理形状全部隐藏、导出一张背景，
        /// 然后用“正常整页渲染 − 背景渲染”的差异作为 alpha，按差异像素的真实包围盒裁剪出透明 PNG。
        /// 由于文字完全由 PowerPoint 自己渲染，字号、行距、换行、对齐、效果与原件逐像素一致，
        /// 不再依赖 Shape.Export 的尺寸/缩放语义。
        /// jobs: 幻灯片序号(1 起) → 该页要转图片的形状 id 列表；fullPageImages 与幻灯片顺序一一对应（0 基）。
        /// </summary>
        public static Dictionary<int, Dictionary<int, LayerShot>> RenderAnimationLayers(
            string pptxPath, string tempDir, int pxWidth, int pxHeight,
            Dictionary<int, List<int>> jobs, List<string> fullPageImages,
            Action<int, int> onSlide, Func<bool> isCancelled)
        {
            Dictionary<int, Dictionary<int, LayerShot>> result = new Dictionary<int, Dictionary<int, LayerShot>>();
            string progId = FindProgId();
            if (progId == null) throw new InvalidOperationException("未检测到 Microsoft PowerPoint，也没有找到可自动化调用的 WPS 演示。");
            string[] procNames = HostProcessNames(progId);
            HashSet<int> pidsBefore = HostPids(procNames);
            bool weCreated = pidsBefore.Count == 0;
            int ourPid = 0;
            object appObj = null;
            object presObj = null;
            try
            {
                appObj = CreateApplication(progId);
                dynamic app = appObj;
                try { app.DisplayAlerts = 1; } catch { }
                try { app.WindowState = 2; } catch { }
                try { presObj = app.Presentations.Open(pptxPath, -1, 0, -1); }
                catch (COMException) { presObj = app.Presentations.Open(pptxPath, -1, 0, 0); }
                ourPid = FindNewHostPid(pidsBefore, procNames);
                dynamic pres = presObj;
                double slideWidthPt = (double)pres.PageSetup.SlideWidth;
                double slideHeightPt = (double)pres.PageSetup.SlideHeight;
                double pxPerPointX = slideWidthPt > 0 ? pxWidth / slideWidthPt : 1.0;
                double pxPerPointY = slideHeightPt > 0 ? pxHeight / slideHeightPt : 1.0;
                int done = 0;
                foreach (KeyValuePair<int, List<int>> job in jobs)
                {
                    if (isCancelled != null && isCancelled()) throw new OperationCanceledException();
                    int slideNo = job.Key;
                    List<int> ids = job.Value ?? new List<int>();
                    Dictionary<int, LayerShot> map = new Dictionary<int, LayerShot>();
                    result[slideNo] = map;
                    if (slideNo < 1 || slideNo > (int)pres.Slides.Count) { done++; continue; }
                    string fullPath = (slideNo - 1) < fullPageImages.Count ? fullPageImages[slideNo - 1] : null;
                    if (fullPath == null || !File.Exists(fullPath)) { done++; continue; }
                    dynamic slide = pres.Slides.Item(slideNo);

                    HashSet<int> hidden = new HashSet<int>();
                    foreach (int id in ids)
                    {
                        dynamic sh = FindShapeById(slide, id);
                        if (sh == null) continue;
                        try { sh.Visible = 0; hidden.Add(id); } catch { }
                    }
                    string bgPath = Path.Combine(tempDir, "pptuos_bg" + slideNo + ".png");
                    try { slide.Export(bgPath, "PNG", pxWidth, pxHeight); } catch { }
                    foreach (int id in hidden)
                    {
                        try
                        {
                            dynamic sh = FindShapeById(slide, id);
                            if (sh != null) sh.Visible = -1;
                        }
                        catch { }
                    }
                    if (!File.Exists(bgPath)) { done++; continue; }

                    try
                    {
                        using (Bitmap full = LoadArgb(fullPath))
                        using (Bitmap bg = LoadArgb(bgPath))
                        {
                            foreach (int id in ids)
                            {
                                if (isCancelled != null && isCancelled()) throw new OperationCanceledException();
                                // 形状的可见范围可能超出它自身的 Left/Top/Width/Height（标注引线、阴影等），
                                // 所以用差异像素的真实包围盒确定裁剪区域。
                                Rectangle box;
                                if (!FindChangedBox(full, bg, 4, out box)) continue;
                                int x = box.X, y = box.Y, cw = box.Width, ch = box.Height;
                                double l = x / pxPerPointX, t = y / pxPerPointY;
                                double w = cw / pxPerPointX, h = ch / pxPerPointY;
                                LayerShot shot = CutLayer(full, bg, x, y, cw, ch, l, t, w, h,
                                    Path.Combine(tempDir, "pptuos_layer" + slideNo + "_" + id + ".png"));
                                if (shot != null) map[id] = shot;
                            }
                        }
                    }
                    finally
                    {
                        try { if (File.Exists(bgPath)) File.Delete(bgPath); } catch { }
                    }
                    done++;
                    if (onSlide != null) onSlide(done, jobs.Count);
                }
            }
            finally
            {
                if (presObj != null)
                {
                    try { ((dynamic)presObj).Close(); } catch { }
                    try { Marshal.ReleaseComObject(presObj); } catch { }
                }
                if (appObj != null)
                {
                    if (weCreated || ourPid > 0)
                    {
                        try { ((dynamic)appObj).Quit(); } catch { }
                        try { Marshal.ReleaseComObject(appObj); } catch { }
                        try { WaitForPidExit(ourPid > 0 ? ourPid : 0, weCreated, 5000, procNames); } catch { }
                    }
                }
            }
            return result;
        }

        private static dynamic FindShapeById(dynamic slide, int id)
        {
            try
            {
                foreach (dynamic sh in slide.Shapes)
                {
                    if ((int)sh.Id == id) return sh;
                }
            }
            catch { }
            return null;
        }

        private static Bitmap LoadArgb(string path)
        {
            using (Image src = Image.FromFile(path))
            {
                Bitmap bmp = new Bitmap(src.Width, src.Height, PixelFormat.Format32bppArgb);
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.CompositingMode = CompositingMode.SourceCopy;
                    g.DrawImage(src, new Rectangle(0, 0, src.Width, src.Height));
                }
                return bmp;
            }
        }

        /// <summary>找出 整页 − 背景 差异像素的包围盒（step 采样），并向外扩边。</summary>
        private static bool FindChangedBox(Bitmap full, Bitmap bg, int step, out Rectangle box)
        {
            box = Rectangle.Empty;
            int w = Math.Min(full.Width, bg.Width);
            int h = Math.Min(full.Height, bg.Height);
            if (w <= 0 || h <= 0) return false;
            BitmapData df = full.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            BitmapData db = bg.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                int minX = w, minY = h, maxX = -1, maxY = -1;
                int[] rowF = new int[w];
                int[] rowB = new int[w];
                for (int y = 0; y < h; y += step)
                {
                    Marshal.Copy(IntPtr.Add(df.Scan0, y * df.Stride), rowF, 0, w);
                    Marshal.Copy(IntPtr.Add(db.Scan0, y * db.Stride), rowB, 0, w);
                    for (int x = 0; x < w; x += step)
                    {
                        int cf = rowF[x], cb = rowB[x];
                        int d = Math.Max(Math.Abs(((cf >> 16) & 0xFF) - ((cb >> 16) & 0xFF)),
                                Math.Max(Math.Abs(((cf >> 8) & 0xFF) - ((cb >> 8) & 0xFF)),
                                         Math.Abs((cf & 0xFF) - (cb & 0xFF))));
                        if (d < 8) continue;
                        if (x < minX) minX = x;
                        if (x > maxX) maxX = x;
                        if (y < minY) minY = y;
                        if (y > maxY) maxY = y;
                    }
                }
                if (maxX < 0) return false;
                int pad = step + 4;
                int x0 = Math.Max(0, minX - pad), y0 = Math.Max(0, minY - pad);
                int x1 = Math.Min(w - 1, maxX + pad), y1 = Math.Min(h - 1, maxY + pad);
                box = new Rectangle(x0, y0, x1 - x0 + 1, y1 - y0 + 1);
                return box.Width > 1 && box.Height > 1;
            }
            finally
            {
                full.UnlockBits(df);
                bg.UnlockBits(db);
            }
        }

        /// <summary>裁剪差异区域：alpha = |整页 − 背景| 的最大通道差，颜色反解出图层本色，输出透明 PNG。</summary>
        private static LayerShot CutLayer(Bitmap full, Bitmap bg, int x, int y, int cw, int ch,
            double leftPt, double topPt, double widthPt, double heightPt, string pngPath)
        {
            try
            {
                Rectangle rect = new Rectangle(x, y, cw, ch);
                BitmapData df = full.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                BitmapData db = bg.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                int[] fbuf = new int[cw * ch];
                int[] bbuf = new int[cw * ch];
                try
                {
                    for (int row = 0; row < ch; row++)
                    {
                        Marshal.Copy(IntPtr.Add(df.Scan0, row * df.Stride), fbuf, row * cw, cw);
                        Marshal.Copy(IntPtr.Add(db.Scan0, row * db.Stride), bbuf, row * cw, cw);
                    }
                }
                finally
                {
                    full.UnlockBits(df);
                    bg.UnlockBits(db);
                }
                using (Bitmap outBmp = new Bitmap(cw, ch, PixelFormat.Format32bppArgb))
                {
                    bool any = false;
                    BitmapData dout = outBmp.LockBits(new Rectangle(0, 0, cw, ch), ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
                    try
                    {
                        int[] obuf = new int[cw * ch];
                        for (int i = 0; i < obuf.Length; i++)
                        {
                            int cf = fbuf[i], cb = bbuf[i];
                            int fr = (cf >> 16) & 0xFF, fg = (cf >> 8) & 0xFF, fb = cf & 0xFF;
                            int br = (cb >> 16) & 0xFF, bgc = (cb >> 8) & 0xFF, bb = cb & 0xFF;
                            int d = Math.Max(Math.Abs(fr - br), Math.Max(Math.Abs(fg - bgc), Math.Abs(fb - bb)));
                            if (d < 10) continue;
                            // 形状在整页里的像素就是“最终观感”，这里保持不透明并直接使用整页颜色：
                            // 叠加到背景上与原稿逐像素一致，也避免半透明反解在浅色底纹上放大噪声。
                            obuf[i] = unchecked((int)0xFF000000) | (cf & 0x00FFFFFF);
                            any = true;
                        }
                        if (any) Marshal.Copy(obuf, 0, dout.Scan0, obuf.Length);
                        if (!any) return null;
                    }
                    finally
                    {
                        outBmp.UnlockBits(dout);
                    }
                    outBmp.Save(pngPath, ImageFormat.Png);
                }
                return new LayerShot { Path = pngPath, LeftPt = leftPt, TopPt = topPt, WidthPt = widthPt, HeightPt = heightPt };
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// 用 PowerPoint 的“嵌入 TrueType 字体”另存演示文稿：字体写进 pptx，文字仍可编辑。
        /// SaveAs 的第三个参数是 msoTriState，-1 表示 EmbedTrueTypeFonts。
        /// </summary>
        public static FontEmbedResult EmbedFonts(string pptxPath, string outputPath,
                                                 Action<int> onProgress, Func<bool> isCancelled)
        {
            FontEmbedResult result = new FontEmbedResult();
            string progId = FindProgId();
            if (progId == null)
                throw new InvalidOperationException(
                    "未检测到 Microsoft PowerPoint，也没有找到可自动化调用的 WPS 演示。\n" +
                    "「字体嵌入」需要本机装有 PowerPoint，用它把字体写进 PPT。\n" +
                    "也可以改用「字体随行包」（导出字体 + 安装脚本）或「字体映射」（纯 XML 改写）。");

            string fullOut = Path.GetFullPath(outputPath);
            string outDir = Path.GetDirectoryName(fullOut);
            if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir)) Directory.CreateDirectory(outDir);
            if (File.Exists(fullOut)) { try { File.Delete(fullOut); } catch { } }

            string[] procNames = HostProcessNames(progId);
            HashSet<int> pidsBefore = HostPids(procNames);
            bool weCreated = pidsBefore.Count == 0;
            int ourPid = 0;
            object appObj = null;
            object presObj = null;
            try
            {
                appObj = CreateApplication(progId);
                ourPid = FindNewHostPid(pidsBefore, procNames);
                dynamic app = appObj;

                try { app.Visible = -1; } catch { }       // 必须显示，否则自动化不可用
                try { app.DisplayAlerts = 1; } catch { }
                try { result.Host = (IsWps(progId) ? "WPS 演示 " : "PowerPoint ") + app.Version; }
                catch { result.Host = DetectHost(); }
                try { app.WindowState = 2; } catch { }

                try { presObj = app.Presentations.Open(pptxPath, -1, 0, -1); }
                catch (COMException) { presObj = app.Presentations.Open(pptxPath, -1, 0, 0); }
                dynamic pres = presObj;
                if (onProgress != null) onProgress(35);
                pres.SaveAs(fullOut, 24, -1);   // 24 = pptx，-1 = 嵌入 TrueType 字体
                if (onProgress != null) onProgress(85);
                if (!File.Exists(fullOut) || new FileInfo(fullOut).Length == 0)
                    throw new IOException("另存后没有生成文件，字体嵌入可能失败。");
                result.Ok = true;
                result.OutputPath = fullOut;
            }
            finally
            {
                if (presObj != null)
                {
                    try { ((dynamic)presObj).Close(); } catch { }
                    try { Marshal.ReleaseComObject(presObj); } catch { }
                }
                if (appObj != null)
                {
                    if (weCreated || ourPid > 0)
                    {
                        try { ((dynamic)appObj).Quit(); } catch { }
                        try { Marshal.ReleaseComObject(appObj); } catch { }
                        WaitForPidExit(ourPid > 0 ? ourPid : 0, weCreated, 5000, procNames);
                    }
                    else
                    {
                        try { Marshal.ReleaseComObject(appObj); } catch { }
                    }
                }
                else
                {
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
            }
            return result;
        }

        private static object CreateApplication(string progId)
        {
            Type appType = Type.GetTypeFromProgID(progId, false);
            if (appType == null) throw new InvalidOperationException("无法创建 " + progId + " 自动化对象。");
            Exception last = null;
            for (int attempt = 0; attempt < 4; attempt++)
            {
                try
                {
                    return Activator.CreateInstance(appType);
                }
                catch (Exception ex)
                {
                    last = ex;
                    System.Threading.Thread.Sleep(500 + attempt * 500);
                }
            }
            throw new InvalidOperationException(
                "无法启动 " + progId + " 自动化实例（" + ShortEx(last) + "）。\n" +
                "请确认：①已安装 Microsoft PowerPoint；②能手动打开该文件；③PowerPoint 没有被“安全模式”限制。", last);
        }

        /// <summary>等待自己启动的渲染宿主进程退出；超时则结束它，避免残留实例导致后续自动化失败。</summary>
        private static void WaitForHostExit(int timeoutMs)
        {
            WaitForPidExit(0, true, timeoutMs, new string[] { "POWERPNT" });
        }

        /// <summary>
        /// 导出一页为图片：PowerPoint 支持 (路径, 格式, 宽, 高)。部分 WPS 版本不支持带像素尺寸的
        /// 四参调用，依次退化为三参（按幻灯片原始尺寸）和仅路径。返回是否用上了指定分辨率。
        /// </summary>
        private static bool TryExportSlide(dynamic slide, string imgPath, string filter, int pxWidth, int pxHeight)
        {
            Exception last = null;
            try { slide.Export(imgPath, filter, pxWidth, pxHeight); return true; }
            catch (Exception ex) { last = ex; }
            try { slide.Export(imgPath, filter); return false; }
            catch (Exception ex) { last = ex; }
            try { slide.Export(imgPath); return false; }
            catch (Exception ex) { last = ex; }
            throw last ?? new InvalidOperationException("导出幻灯片失败。");
        }

        /// <summary>导出 PDF：不同宿主支持的方法不同（PowerPoint 的 SaveAs 32 / ExportAsFixedFormat，WPS 则可能是字符串格式）。</summary>
        private static void ExportPdf(dynamic pres, string pdfPath)
        {
            Exception last = null;
            try { pres.SaveAs(pdfPath, 32); return; }                                  // ppSaveAsPDF
            catch (Exception ex) { last = ex; }
            try { pres.ExportAsFixedFormat(pdfPath, 32, 2); return; }                  // ppFixedFormatTypePDF
            catch (Exception ex) { last = ex; }
            try { pres.SaveAs(pdfPath, (object)"PDF"); return; }
            catch (Exception ex) { last = ex; }
            try { pres.ExportAsFixedFormat(pdfPath, (object)"PDF", 2); return; }
            catch (Exception ex) { last = ex; }
            throw last ?? new InvalidOperationException("导出 PDF 失败。");
        }

        /// <summary>记录当前宿主进程号集合。</summary>
        private static HashSet<int> HostPids(string[] names)
        {
            HashSet<int> set = new HashSet<int>();
            try
            {
                foreach (string name in names)
                {
                    foreach (Process p in Process.GetProcessesByName(name))
                    {
                        try { set.Add(p.Id); } catch { }
                    }
                }
            }
            catch { }
            return set;
        }

        /// <summary>找出本次自动化新启动的宿主进程号（多个时取第一个），失败返回 0。</summary>
        private static int FindNewHostPid(HashSet<int> before, string[] names)
        {
            try
            {
                foreach (string name in names)
                {
                    foreach (Process p in Process.GetProcessesByName(name))
                    {
                        int id;
                        try { id = p.Id; } catch { continue; }
                        if (!before.Contains(id)) return id;
                    }
                }
            }
            catch { }
            return 0;
        }

        /// <summary>
        /// 等待指定 PID（0 表示任意宿主进程）退出；若超时且 killIfStuck 为 true 则强制结束，
        /// 但只结束“自己启动的”实例，绝不碰用户手动打开且已有文档的演示软件。
        /// </summary>
        private static void WaitForPidExit(int pid, bool killIfStuck, int timeoutMs, string[] names)
        {
            try
            {
                Stopwatch sw = Stopwatch.StartNew();
                while (sw.ElapsedMilliseconds < timeoutMs)
                {
                    Process p = null;
                    try { p = pid > 0 ? Process.GetProcessById(pid) : null; } catch { }
                    if (pid > 0)
                    {
                        if (p == null || p.HasExited) return;
                    }
                    else if (HostPids(names).Count == 0)
                    {
                        return;
                    }
                    System.Threading.Thread.Sleep(250);
                }
                if (killIfStuck && pid > 0)
                {
                    // PowerPoint 的 Quit 有时不能立即结束进程（尤其是自动化实例），残留的无文档
                    // 实例会导致下一次自动化报 CO_E_SERVER_EXEC_FAILURE，因此确定是自己启动的
                    // 进程后直接结束它。此时演示文稿已关闭、只做过只读导出，不会丢数据。
                    try
                    {
                        Process p = Process.GetProcessById(pid);
                        if (!p.HasExited) p.Kill();
                    }
                    catch { }
                }
            }
            catch { }
        }

        private static string ShortEx(Exception ex)
        {
            string m = ex.Message ?? "";
            m = m.Replace("\r", " ").Replace("\n", " ");
            if (m.Length > 160) m = m.Substring(0, 160) + "…";
            return m;
        }
    }
}
