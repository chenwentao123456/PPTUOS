using System;
using System.Collections.Generic;
using System.Diagnostics;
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
