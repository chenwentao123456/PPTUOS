using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Xml.Linq;

namespace PPTUOS
{
    /// <summary>
    /// 真实引擎入口。负责把四种模式分派到 Core 下的实现，并统一异常处理，
    /// 保证任何失败都以 FileResult 返回而不是抛出。
    /// </summary>
    public static class Engine
    {
        public const string Version = "1.0.6";

        // ---------------------------------------------------------------- 环境

        public static string EnvironmentSummary()
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("PPTUOS " + Version + "（Windows → 统信 UOS 演示文稿兼容处理）");
            string host = OfficeCom.DetectHost();
            sb.AppendLine("渲染宿主：" + (string.IsNullOrEmpty(host)
                ? "未检测到 Microsoft PowerPoint 或 WPS 演示 ——「排版固化」不可用，其余模式正常"
                : host + "（可用：「排版固化」）"));
            sb.AppendLine("系统：" + Environment.OSVersion.VersionString + "  /  .NET " + Environment.Version);
            try
            {
                string fonts = Environment.GetFolderPath(Environment.SpecialFolder.Fonts);
                int n = 0;
                if (Directory.Exists(fonts))
                {
                    foreach (string f in Directory.GetFiles(fonts))
                    {
                        string e = Path.GetExtension(f).ToLowerInvariant();
                        if (e == ".ttf" || e == ".ttc" || e == ".otf") n++;
                    }
                }
                sb.AppendLine("本机字体文件：" + n + " 个（" + fonts + "）");
            }
            catch { }
            FontCatalog cat = FontCatalog.Builtin();
            sb.AppendLine("内置映射数据：" + cat.Source + "；UOS 字体清单：" + cat.UosFontsSource);
            sb.AppendLine("说明：排版固化需要本机有 Microsoft PowerPoint 2010+ 或 WPS 演示（2019 及以上较可靠）；");
            sb.AppendLine("      WPS 版本众多，导出能力略有差异；字体映射为纯 OOXML 改写，不需要任何演示软件。");
            return sb.ToString();
        }

        // ---------------------------------------------------------------- 诊断

        public static FileResult Diagnose(string filePath, FixOptions opt)
        {
            if (!string.IsNullOrEmpty(filePath)) filePath = Path.GetFullPath(filePath);
            Stopwatch sw = Stopwatch.StartNew();
            FileResult r = NewResult(filePath, FixMode.Diagnose);
            try
            {
                using (Package pkg = OpenChecked(filePath))
                {
                    FontCatalog cat = LoadCatalog(opt, r.Warnings);
                    ScanResult scan = FontScanner.Scan(pkg, cat);
                    FillReport(r, scan, cat);
                    r.Success = true;
                }
            }
            catch (Exception ex) { Fail(r, ex); }
            r.ElapsedMs = sw.ElapsedMilliseconds;
            return r;
        }

        // ---------------------------------------------------------------- 处理

        public static FileResult Fix(string filePath, FixOptions opt,
                                     Action<ProgressInfo> progress, Func<bool> isCancelled)
        {
            if (opt == null) opt = new FixOptions();
            if (!string.IsNullOrEmpty(filePath)) filePath = Path.GetFullPath(filePath);
            if (opt.Mode == FixMode.Diagnose) return Diagnose(filePath, opt);

            Stopwatch sw = Stopwatch.StartNew();
            FileResult r = NewResult(filePath, opt.Mode);
            string tempDir = null;
            try
            {
                // 统一转成绝对路径：PowerPoint 的 COM 导出按“进程当前目录”解析相对路径，
                // 而本程序可能与 PowerPoint 的工作目录不同，相对路径会导致图片“找不到”。
                string outDir = string.IsNullOrEmpty(opt.OutputDir)
                    ? Path.GetDirectoryName(Path.GetFullPath(filePath))
                    : Path.GetFullPath(opt.OutputDir);
                outDir = ChooseWritableDir(outDir, r.Warnings, "输出");
                string baseName = Path.GetFileNameWithoutExtension(filePath);
                string suffix = opt.OutputSuffix ?? "";
                string outPath = Path.Combine(outDir, baseName + suffix + ".pptx");
                if (string.Equals(Path.GetFullPath(outPath), Path.GetFullPath(filePath), StringComparison.OrdinalIgnoreCase))
                    outPath = Path.Combine(outDir, baseName + suffix + "_已处理.pptx");

                Report(progress, 1, "准备", "正在读取 " + Path.GetFileName(filePath) + " …");

                using (Package pkg = OpenChecked(filePath))
                {
                    FontCatalog cat = LoadCatalog(opt, r.Warnings);
                    ScanResult scan = FontScanner.Scan(pkg, cat);
                    FillReport(r, scan, cat);

                    switch (opt.Mode)
                    {
                        case FixMode.Flatten:
                            tempDir = CreateRenderTempDir(outDir, filePath);
                            RunFlatten(pkg, filePath, opt, outDir, outPath, baseName, tempDir, scan, cat, r, progress, isCancelled);
                            break;
                        case FixMode.Remap:
                            RunRemap(pkg, opt, outPath, scan, cat, r, progress, isCancelled);
                            break;
                        case FixMode.FontPack:
                            RunFontPack(pkg, opt, outDir, outPath, baseName, scan, r, progress, isCancelled);
                            break;
                        case FixMode.EmbedFonts:
                            RunEmbed(filePath, opt, outPath, scan, cat, r, progress, isCancelled);
                            break;
                        default:
                            throw new InvalidOperationException("未知模式：" + opt.Mode);
                    }
                }
            }
            catch (OperationCanceledException) { ThenCancel(r); }
            catch (Exception ex) { Fail(r, ex); }
            finally
            {
                if (tempDir != null)
                {
                    try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
                }
            }
            r.ElapsedMs = sw.ElapsedMilliseconds;
            return r;
        }

        private static void RunFlatten(Package pkg, string source, FixOptions opt, string outDir, string outPath,
                                       string baseName, string tempDir, ScanResult scan, FontCatalog cat, FileResult r,
                                       Action<ProgressInfo> progress, Func<bool> isCancelled)
        {
            int dpi = opt.Dpi < 72 ? 96 : (opt.Dpi > 400 ? 400 : opt.Dpi);
            int pxW = (int)Math.Round(scan.SlideWidthInches * dpi);
            int pxH = (int)Math.Round(scan.SlideHeightInches * dpi);
            if (pxW < 320) pxW = 1280;
            if (pxH < 240) pxH = 720;
            r.Report.Notes.Add("渲染分辨率：" + pxW + "×" + pxH + " 像素（" + dpi + " DPI）。");

            string pdfPath = opt.ExportPdf ? Path.Combine(outDir, baseName + (opt.OutputSuffix ?? "") + ".pdf") : null;
            Report(progress, 3, "渲染", "正在启动 PowerPoint / WPS 渲染（窗口会短暂出现，请勿关闭）…");
            ComExportResult com = OfficeCom.RenderSlides(source, tempDir, pxW, pxH,
                opt.JpegQualityMode, opt.ExportPdf, pdfPath,
                delegate (int cur, int total)
                {
                    Report(progress, 3 + cur * 57 / Math.Max(1, total), "渲染",
                        "正在渲染第 " + cur + "/" + total + " 页…");
                }, isCancelled);
            foreach (string w in com.Warnings) r.Warnings.Add(w);
            if (com.Host.Length > 0) r.Report.OfficeHost = com.Host;

            // ---- 含页内动画的页面：用差异层把文字形状换成 PowerPoint 渲染的透明图片，保留动画与出场顺序
            Dictionary<int, Dictionary<int, LayerShot>> animationLayers = null;
            if (opt.PreserveAnimations && scan.AnimatedSlides > 0)
            {
                Dictionary<int, List<int>> jobs = FlattenFixer.BuildShapeJobs(pkg, scan);
                if (jobs != null)
                {
                    Report(progress, 58, "渲染", "正在生成动画页的形状图片（保留页内动画，共 " + jobs.Count + " 页）…");
                    animationLayers = OfficeCom.RenderAnimationLayers(source, tempDir, pxW, pxH, jobs, com.Images,
                        delegate (int cur, int total)
                        {
                            Report(progress, 58 + cur * 4 / Math.Max(1, total), "渲染",
                                "正在处理动画形状 " + cur + "/" + total + " 页…");
                        }, isCancelled);
                }
            }

            if (isCancelled != null && isCancelled()) throw new OperationCanceledException();

            Report(progress, 62, "重建", "正在把每页替换为整页图片…");
            FlattenStats fs = FlattenFixer.Apply(pkg, scan, com.Images, opt.JpegQualityMode, progress, isCancelled,
                animationLayers, opt.KeepTransitions, opt.PreserveAnimations);
            foreach (string w in fs.Warnings) r.Warnings.Add(w);
            if (isCancelled != null && isCancelled()) throw new OperationCanceledException();

            // 页面已变成整页图片后，主题/母版/版式里仍可能残留 Windows 字体名。UOS 的 WPS/永中
            // 打开时会据此弹出“字体缺失/替换”提示（虽然不影响观看）。这里再做一次纯字体重映射，
            // 让产物中不再出现 UOS 缺失的字体名，彻底避免打开时的字体告警。
            Report(progress, 92, "清理", "正在清理主题与版式中的残留字体引用…");
            RemapStats rs = RemapFixer.Apply(pkg, cat, opt, scan, null, isCancelled);
            foreach (KeyValuePair<string, string> kv in rs.Applied)
                r.Report.AppliedMappings[kv.Key] = kv.Value;
            if (isCancelled != null && isCancelled()) throw new OperationCanceledException();

            Report(progress, 96, "保存", "正在写入 " + Path.GetFileName(outPath) + " …");
            pkg.Save(outPath);

            r.OutputPath = outPath;
            r.Report.SlidesFlattened = fs.SlidesReplaced;
            r.Report.SlidesFallback = fs.SlidesKept;
            r.Report.SlidesAnimKept = fs.ShapeSlides;
            r.Report.SlidesAnimFallback = fs.ShapeFallback;
            r.Report.ShapeFlattenedSlides = fs.ShapeSlides;
            r.Report.TransitionSlides = scan.TransitionSlides;
            r.Report.AnimatedSlides = scan.AnimatedSlides;
            r.Report.AnimationEffects = scan.AnimationEffects;
            r.Report.OutputBytes = new FileInfo(outPath).Length;
            r.Report.Notes.Add("排版固化版：每页是一张整页图片，UOS 上打开时字体、行距、位置与 Windows 完全一致；" +
                               "页面内容不可再编辑，如需修改请用备份的可编辑副本。");
            if (fs.ShapeSlides > 0)
                r.Report.Notes.Add("已保留 " + fs.ShapeSlides + " 页的页内动画：这些页按“逐形状转图片”处理，"
                                   + "每个形状保留原来的进入顺序、方向与延时（放映时与 Windows 一致），文字本身也已变成图片。");
            if (fs.ShapeFallback > 0)
                r.Report.Notes.Add("有 " + fs.ShapeFallback + " 页的动画引用了文本段落或图表内部元素，无法逐形状保留，已退回整页图片（动画不保留）。");
            if (fs.TransitionsKept > 0)
                r.Report.Notes.Add("已保留 " + fs.TransitionsKept + " 页的切换效果（页面级切换不依赖页面形状）。");
            if (fs.MediaKept > 0)
                r.Report.Notes.Add("已保留 " + fs.MediaKept + " 个音频/视频对象：在页面上保留原图标，放映时点击即可播放；" +
                                   "原来的“自动播放/动画”不会保留（那部分依赖已删掉的动画时间轴）。");
            if (fs.LinksKept > 0)
                r.Report.Notes.Add("已保留 " + fs.LinksKept + " 个超链接：在原来的位置放了透明点击热区，放映时点击即可跳转（文字本身已是图片）。");
            if (fs.MediaKept + fs.LinksKept > 0)
                r.Report.Notes.Add("如需要完全可编辑的文字与动画，请改用「字体映射」模式并保留原始可编辑副本。");
            if (rs.Applied.Count > 0)
                r.Report.Notes.Add("已把主题/版式中残留的 Windows 字体名替换为 UOS 可用字体（" + rs.Applied.Count +
                                   " 种），避免 UOS 打开时弹出字体缺失提示。");

            if (opt.BackupEditable)
            {
                string backup = Path.Combine(outDir, baseName + "_原始可编辑.pptx");
                if (!string.Equals(Path.GetFullPath(backup), Path.GetFullPath(source), StringComparison.OrdinalIgnoreCase))
                {
                    try
                    {
                        File.Copy(source, backup, true);
                        r.ExtraOutputs.Add(backup);
                        r.Report.Notes.Add("已保留原始可编辑副本：" + Path.GetFileName(backup));
                    }
                    catch (Exception ex) { r.Warnings.Add("备份原始文件失败：" + ex.Message); }
                }
            }
            if (!string.IsNullOrEmpty(com.PdfPath) && File.Exists(com.PdfPath))
            {
                r.ExtraOutputs.Add(com.PdfPath);
                r.Report.Notes.Add("已同时导出 PDF：" + Path.GetFileName(com.PdfPath));
            }
            if (opt.ExportVideo)
            {
                string mp4 = Path.Combine(outDir, baseName + (opt.OutputSuffix ?? "") + ".mp4");
                if (File.Exists(mp4)) mp4 = Path.Combine(outDir, baseName + (opt.OutputSuffix ?? "") + "_视频.mp4");
                Report(progress, 96, "视频", "正在导出视频（保留切换、动画与音频，可能需要几十秒）…");
                string video = OfficeCom.ExportVideo(outPath, mp4, 5, pxH, r.Warnings);
                if (!string.IsNullOrEmpty(video) && File.Exists(video))
                {
                    r.ExtraOutputs.Add(video);
                    r.Report.Notes.Add("已同时导出视频：" + Path.GetFileName(video) + "（完整保留切换、动画与音频）。");
                }
            }
            r.Success = true;
        }

        private static void RunRemap(Package pkg, FixOptions opt, string outPath, ScanResult scan,
                                     FontCatalog cat, FileResult r,
                                     Action<ProgressInfo> progress, Func<bool> isCancelled)
        {
            Report(progress, 5, "映射", "正在替换字体引用…");
            RemapStats st = RemapFixer.Apply(pkg, cat, opt, scan, progress, isCancelled);
            if (isCancelled != null && isCancelled()) throw new OperationCanceledException();

            foreach (KeyValuePair<string, string> kv in st.Applied)
                r.Report.AppliedMappings[kv.Key] = kv.Value;
            foreach (KeyValuePair<string, int> kv in st.MissingWithoutMapping)
                r.Warnings.Add("字体「" + kv.Key + "」在 UOS 上没有对应映射，已保持原样（UOS 上会被系统替换，可能仍串行/错位）。");

            if (st.Applied.Count == 0 && st.FontAttrsReplaced == 0)
                r.Warnings.Add("没有需要替换的字体（可能全部字体在 UOS 上可用，或该文件没有显式字体声明）。输出文件为原样副本。");

            Report(progress, 92, "保存", "正在写入 " + Path.GetFileName(outPath) + " …");
            pkg.Save(outPath);
            r.OutputPath = outPath;
            r.Report.OutputBytes = new FileInfo(outPath).Length;
            r.Report.Notes.Add("字体映射版：保持可编辑；共改写 " + st.FontAttrsReplaced + " 处字体引用" +
                               (st.FixedLineSpacing > 0 ? "，把 " + st.FixedLineSpacing + " 处固定磅值行距改为倍数行距" : "") +
                               (st.AutoFitFixed > 0 ? "，把 " + st.AutoFitFixed + " 处自动调整文本框改为固定尺寸" : "") + "。");
            r.Report.Notes.Add("不同字体字形宽度仍有细微差异，建议在 UOS 的 WPS/LibreOffice 上抽页检查；" +
                               "要求像素级一致请用「排版固化」。");
            r.Success = true;
        }

        // ---------------------------------------------------------------- 字体嵌入

        private static void RunEmbed(string source, FixOptions opt, string outPath, ScanResult scan, FontCatalog cat,
                                     FileResult r, Action<ProgressInfo> progress, Func<bool> isCancelled)
        {
            Report(progress, 3, "嵌入", "正在让 PowerPoint 把字体写进 PPT（窗口会短暂出现，请勿关闭）…");
            FontEmbedResult fe = OfficeCom.EmbedFonts(source, outPath, delegate (int pct)
            {
                Report(progress, pct, "嵌入", "正在写入嵌入字体…");
            }, isCancelled);
            foreach (string w in fe.Warnings) r.Warnings.Add(w);
            if (!string.IsNullOrEmpty(fe.Host)) r.Report.OfficeHost = fe.Host;
            if (isCancelled != null && isCancelled()) throw new OperationCanceledException();

            List<string> embedded = ReadEmbeddedFontTypes(outPath);
            r.Report.EmbeddedFonts.AddRange(embedded);
            r.OutputPath = outPath;

            List<string> notEmbedded = new List<string>();
            foreach (FontUsage f in scan.Fonts)
            {
                string name = (f.Typeface ?? "").Trim();
                if (name.Length == 0) continue;
                if (name.StartsWith("+", StringComparison.Ordinal)) continue;
                if (ContainsFace(embedded, name)) continue;
                if (ContainsFace(notEmbedded, name)) continue;
                notEmbedded.Add(name);
            }

            if (notEmbedded.Count > 0 && opt.EmbedFallbackRemap)
            {
                Report(progress, 62, "映射", "正在把 PowerPoint 不允许嵌入的 " + notEmbedded.Count + " 种字体映射为 UOS 可用字体…");
                Package outpkg = Package.Open(outPath);
                try
                {
                    RemapStats rs = RemapFixer.Apply(outpkg, cat, opt, scan, null, isCancelled, notEmbedded);
                    foreach (KeyValuePair<string, string> kv in rs.Applied)
                        r.Report.AppliedMappings[kv.Key] = kv.Value;
                    outpkg.Save(outPath);
                }
                finally { outpkg.Dispose(); }
                r.Report.Notes.Add("已把 PowerPoint 不允许嵌入的 " + notEmbedded.Count +
                                   " 种字体替换为 UOS 可用字体（" + string.Join("、", notEmbedded.ToArray()) + "）。");
            }
            else if (notEmbedded.Count > 0)
            {
                r.Report.NotEmbeddedFonts.AddRange(notEmbedded);
                r.Warnings.Add("以下字体 PowerPoint 不允许嵌入（字体授权名单限制），UOS 上仍可能缺字或变形：" +
                               string.Join("、", notEmbedded.ToArray()) +
                               "。可勾选「无法嵌入的字体自动映射为 UOS 字体」或改用「字体随行包」。");
            }

            if (embedded.Count == 0)
                r.Warnings.Add("PowerPoint 没有嵌入任何字体（可能该文件只用了不允许嵌入的字体，或文件是 WPS 另存的）。");

            Report(progress, 92, "完成", "正在校验产物…");
            long bytes = File.Exists(outPath) ? new FileInfo(outPath).Length : 0;
            r.Report.OutputBytes = bytes;
            r.Success = true;
            r.Report.Notes.Add("字体嵌入版：字体已写进 PPT 内部（标准 OOXML p:embeddedFontLst），文字保持可编辑；" +
                               "对应电脑无需安装这些字体即可显示。");
            r.Report.Notes.Add("注意：PowerPoint 只允许嵌入部分字体（实测 微软雅黑/等线/黑体/楷体/仿宋/Cambria/Consolas 等可嵌入，" +
                               "宋体/Calibri/Arial/Times New Roman 不允许）。");
            r.Report.Notes.Add("嵌入字体是标准 OOXML 特性，但 UOS 上 WPS / LibreOffice 对它的支持并不完全；" +
                               "若打开后仍缺字，请用「字体随行包」安装字体，或用「排版固化」输出图片版。");
        }

        private static List<string> ReadEmbeddedFontTypes(string pptxPath)
        {
            List<string> list = new List<string>();
            try
            {
                using (Package pkg = Package.Open(pptxPath))
                {
                    string xml = pkg.GetText("ppt/presentation.xml");
                    if (string.IsNullOrEmpty(xml)) return list;
                    XDocument doc = Ox.LoadXml(xml);
                    foreach (XElement el in doc.Descendants())
                    {
                        if (el.Name.LocalName != "embeddedFont" && el.Name.LocalName != "embeddedFontLst") continue;
                        if (el.Name.LocalName != "embeddedFont") continue;
                        XElement font = null;
                        foreach (XElement c in el.Elements())
                            if (c.Name.LocalName == "font") { font = c; break; }
                        if (font == null) continue;
                        XAttribute a = font.Attribute("typeface");
                        string name = a == null ? null : a.Value;
                        if (!string.IsNullOrEmpty(name) && !ContainsFace(list, name)) list.Add(name);
                    }
                }
            }
            catch { }
            return list;
        }

        private static bool ContainsFace(List<string> faces, string name)
        {
            if (faces == null) return false;
            for (int i = 0; i < faces.Count; i++)
                if (string.Equals(faces[i], name, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private static void RunFontPack(Package pkg, FixOptions opt, string outDir, string outPath,
                                        string baseName, ScanResult scan, FileResult r,
                                        Action<ProgressInfo> progress, Func<bool> isCancelled)
        {
            Report(progress, 5, "收集字体", "正在定位本机字体文件…");
            FontPackResult fp = FontPack.Build(scan.Fonts, opt.FontPackAll, outDir,
                baseName + (opt.OutputSuffix ?? "") + "字体包", progress, r.Warnings);
            if (isCancelled != null && isCancelled()) throw new OperationCanceledException();

            r.OutputPath = fp.Directory;
            r.Report.OutputBytes = 0;
            foreach (string f in fp.FontFiles)
                if (File.Exists(f)) r.Report.OutputBytes += new FileInfo(f).Length;
            r.Report.Notes.Add("字体随行包已生成：" + fp.Directory);
            r.Report.Notes.Add("用法：把整个文件夹拷到 UOS，双击或在终端执行 install-fonts.sh（不需要 root 以外的特殊权限，" +
                               "会装到 ~/.local/share/fonts），装完重开 WPS 打开原 PPT，字体与 Windows 一致。");
            if (fp.MissingFiles.Count > 0)
                r.Warnings.Add("以下字体在本机找不到字体文件，未能打包：" + string.Join("、", fp.MissingFiles.ToArray()));
            if (fp.Skipped.Count > 0)
                r.Report.Notes.Add("跳过 " + fp.Skipped.Count + " 个 UOS 已自带/无需打包的字体。");
            r.Success = true;
        }

        // ---------------------------------------------------------------- 自检

        public static int SelfTest(string rootDir, string samplePath, Action<string> log)
        {
            if (log == null) log = delegate (string s) { };
            int failures = 0;
            string dir;
            if (!string.IsNullOrEmpty(samplePath))
                dir = Directory.Exists(samplePath) ? samplePath : Path.GetDirectoryName(samplePath);
            else
                dir = Path.Combine(rootDir ?? ".", "test", "samples");
            if (!Directory.Exists(dir))
            {
                log("找不到样本目录：" + dir);
                return 1;
            }
            dir = Path.GetFullPath(dir);
            string[] files = Directory.GetFiles(dir, "*.pptx");
            Array.Sort(files);
            log("样本目录：" + dir + "（" + files.Length + " 个文件）");
            log("渲染宿主：" + (string.IsNullOrEmpty(OfficeCom.DetectHost()) ? "未检测到 PowerPoint" : OfficeCom.DetectHost()));
            // 自检的临时输出目录同样不能假定 %TEMP% 可写（受限环境里子进程常被拒绝），
            // 因此按「EXE 所在目录\out → 样本目录 → %TEMP%」的顺序回退。
            string tmp = CreateRenderTempDir(rootDir, files.Length > 0 ? files[0] : null);
            log("自检临时目录：" + tmp);

            foreach (string file in files)
            {
                log("");
                log("== " + Path.GetFileName(file));
                FileResult d = Diagnose(file, null);
                if (!d.Success) { failures++; log("  诊断失败：" + d.ErrorMessage); }
                else
                {
                    log("  诊断 OK：" + d.Report.SlidesTotal + " 页，" + d.Report.Fonts.Count + " 种字体，" +
                        d.Report.MissingOnUos.Count + " 种 UOS 缺失，" + d.Report.HighRiskCount + " 高风险" +
                        (d.Report.FixedLineSpacing > 0 ? "，固定行距 " + d.Report.FixedLineSpacing : "") +
                        (d.Report.AutoFitCount > 0 ? "，自动调整 " + d.Report.AutoFitCount : ""));
                }

                FixOptions ro = new FixOptions();
                ro.Mode = FixMode.Remap;
                ro.OutputDir = tmp;
                ro.OutputSuffix = "_selftest";
                FileResult remap = Fix(file, ro, null, null);
                if (!remap.Success) { failures++; log("  映射失败：" + remap.ErrorMessage); }
                else log("  映射 OK：" + Path.GetFileName(remap.OutputPath) + " " + FixReport.FormatBytes(remap.Report.OutputBytes) +
                         "，替换 " + remap.Report.AppliedMappings.Count + " 种字体");
                if (remap.Success) CheckReopen(remap.OutputPath, log, ref failures);

                if (Path.GetFileName(file).IndexOf("basic", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    if (string.IsNullOrEmpty(OfficeCom.DetectHost())) { log("  固化跳过（未检测到 PowerPoint）"); }
                    else
                    {
                        FixOptions fo = new FixOptions();
                        fo.Mode = FixMode.Flatten;
                        fo.OutputDir = tmp;
                        fo.OutputSuffix = "_selftest_flat";
                        fo.Dpi = 150;
                        fo.BackupEditable = false;
                        FileResult flat = Fix(file, fo, null, null);
                        if (!flat.Success) { failures++; log("  固化失败：" + flat.ErrorMessage); }
                        else log("  固化 OK：" + Path.GetFileName(flat.OutputPath) + " " +
                                 FixReport.FormatBytes(flat.Report.OutputBytes) + "，页数 " +
                                 flat.Report.SlidesFlattened + "/" + flat.Report.SlidesTotal);
                        if (flat.Success) CheckReopen(flat.OutputPath, log, ref failures);
                    }
                }
            }
            try { if (Directory.Exists(tmp)) Directory.Delete(tmp, true); } catch { }
            log("");
            log(failures == 0 ? "自检通过：全部成功。" : ("自检失败 " + failures + " 项。"));
            return failures == 0 ? 0 : 1;
        }

        private static void CheckReopen(string path, Action<string> log, ref int failures)
        {
            try
            {
                using (Package p = Package.Open(path))
                {
                    if (!p.Contains("[Content_Types].xml") || !p.Contains("ppt/presentation.xml"))
                        throw new InvalidDataException("缺少关键部件");
                }
                log("  产物结构 OK（zip/OOXML 可重新打开）");
            }
            catch (Exception ex)
            {
                failures++;
                log("  产物结构损坏：" + ex.Message);
            }
        }

        // ---------------------------------------------------------------- 公共辅助

        /// <summary>
        /// 把“写入被拒绝”翻译成能指导用户处理的中文说明。
        /// 常见原因：目录只读/无权限；程序被聊天工具、预览器、安全软件以受限令牌启动（沙箱化）；
        /// 目标文件被其它程序占用；磁盘满或路径过长。
        /// </summary>
        public static string DescribeWriteDenied(string path, Exception ex)
        {
            return "无法写入“" + path + "”：" + (ex != null ? ex.Message : "访问被拒绝") +
                   "\n可能原因：①该目录只读或当前用户没有写权限；②程序是被聊天/预览/安全软件" +
                   "以受限方式直接启动的（写入范围被限制）；③目标文件正被其它程序占着；④磁盘已满。\n" +
                   "建议：把 PPTUOS.exe 复制到桌面或“文档”这类普通文件夹，用资源管理器双击运行；" +
                   "处理前把要转换的 PPT 也复制到同一可写目录；或在界面上把「输出目录」改成一个有写权限的文件夹后重试。";
        }

        /// <summary>目录是否真的可写（创建 + 写入 + 删除一个探针文件，避免只看 ACL 的误判）。</summary>
        public static bool IsDirWritable(string dir)
        {
            if (string.IsNullOrEmpty(dir)) return false;
            try
            {
                Directory.CreateDirectory(dir);
                string probe = Path.Combine(dir, "pptuos_w_" + Guid.NewGuid().ToString("N").Substring(0, 6) + ".tmp");
                File.WriteAllBytes(probe, new byte[] { 1 });
                File.Delete(probe);
                return true;
            }
            catch { return false; }
        }

        /// <summary>
        /// 选一个可写目录：首选目录可写就直接用；否则退到程序所在目录（免安装绿色程序通常可写，
        /// 被杀毒/聊天软件以受限令牌启动时也往往是唯一可写处），再退到 %LOCALAPPDATA%\PPTUOS\输出。
        /// 自动换目录时会向 warnings 里写一条说明，界面和报告里都能看到。
        /// </summary>
        public static string ChooseWritableDir(string preferred, List<string> warnings, string what)
        {
            if (IsDirWritable(preferred)) return preferred;
            string exeDir = AppDomain.CurrentDomain.BaseDirectory;
            if (IsDirWritable(exeDir))
            {
                if (warnings != null)
                    warnings.Add(what + "目录“" + preferred + "”不可写，已自动改用程序所在目录：" + exeDir);
                return exeDir;
            }
            try
            {
                string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                if (!string.IsNullOrEmpty(local))
                {
                    string sub = Path.Combine(local, "PPTUOS", "输出");
                    if (IsDirWritable(sub))
                    {
                        if (warnings != null)
                            warnings.Add(what + "目录“" + preferred + "”不可写，已自动改用：" + sub);
                        return sub;
                    }
                }
            }
            catch { }
            throw new IOException(DescribeWriteDenied(preferred, null));
        }

        /// <summary>选一个确实可写的临时目录用于存放渲染出的图片。</summary>
        private static string CreateRenderTempDir(string outDir, string sourceFile)
        {
            string id = "pptuos_tmp_" + Guid.NewGuid().ToString("N").Substring(0, 6);
            List<string> candidates = new List<string>();
            if (!string.IsNullOrEmpty(outDir)) candidates.Add(Path.Combine(outDir, id));
            try
            {
                string srcDir = Path.GetDirectoryName(Path.GetFullPath(sourceFile));
                if (!string.IsNullOrEmpty(srcDir)) candidates.Add(Path.Combine(srcDir, id));
            }
            catch { }
            candidates.Add(Path.Combine(Path.GetTempPath(), id));
            // 程序所在目录通常可写（免安装绿色程序），作为 %TEMP% 被限制时的兜底。
            try { candidates.Add(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, id)); } catch { }
            try
            {
                string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                if (!string.IsNullOrEmpty(local)) candidates.Add(Path.Combine(local, "PPTUOS", "temp", id));
            }
            catch { }

            Exception last = null;
            foreach (string dir in candidates)
            {
                try
                {
                    Directory.CreateDirectory(dir);
                    string probe = Path.Combine(dir, "w.tmp");
                    File.WriteAllBytes(probe, new byte[] { 1 });
                    File.Delete(probe);
                    return dir;
                }
                catch (Exception ex) { last = ex; }
            }
            throw new IOException("无法创建用于渲染的临时目录（已经尝试输出目录、源文件目录、系统临时目录、程序目录）。\n" +
                                  (last != null ? "最后一次失败：" + last.Message + "\n" : "") +
                                  "建议：把 PPTUOS.exe 复制到桌面后用资源管理器双击运行，或把「输出目录」改成一个可写文件夹。", last);
        }

        private static Package OpenChecked(string filePath)
        {
            if (string.IsNullOrEmpty(filePath)) throw new ArgumentNullException("filePath", "没有指定文件");
            if (!File.Exists(filePath)) throw new FileNotFoundException("文件不存在：" + filePath);
            string ext = Path.GetExtension(filePath).ToLowerInvariant();
            if (ext == ".ppt" || ext == ".pps")
                throw new NotSupportedException("不支持旧版二进制格式 " + ext + "。请先用 Windows PowerPoint 打开并「另存为」.pptx，再处理。");
            if (!Package.LooksLikeOpenXml(filePath))
                throw new InvalidDataException("这不是有效的 OOXML 演示文稿（文件可能已损坏、加密或扩展名不对）。");
            return Package.Open(filePath);
        }

        private static FontCatalog LoadCatalog(FixOptions opt, List<string> warnings)
        {
            return FontCatalog.Load(opt != null ? opt.MappingPath : null,
                                    opt != null ? opt.UosFontListPath : null, warnings);
        }

        private static void FillReport(FileResult r, ScanResult scan, FontCatalog cat)
        {
            FixReport rep = r.Report;
            rep.Fonts.Clear();
            rep.Fonts.AddRange(scan.Fonts);
            rep.MissingOnUos.Clear();
            rep.MissingOnUos.AddRange(scan.MissingFonts());
            rep.SlidesTotal = scan.Slides;
            rep.SlideSize = scan.SlideSize;
            rep.FixedLineSpacing = scan.FixedLineSpacing;
            rep.AutoFitCount = scan.AutoFitCount;
            rep.MediaObjects = scan.MediaObjects;
            rep.TransitionSlides = scan.TransitionSlides;
            rep.AnimatedSlides = scan.AnimatedSlides;
            rep.AnimationEffects = scan.AnimationEffects;
            rep.Hyperlinks = scan.Hyperlinks;
            rep.UosFontListSource = cat.UosFontsSource;
            rep.Notes.Clear();
            foreach (string n in scan.Notes) rep.Notes.Add(n);
        }

        private static void Report(Action<ProgressInfo> progress, int percent, string stage, string message)
        {
            if (progress != null) progress(new ProgressInfo(percent, stage, message));
        }

        private static FileResult NewResult(string path, FixMode mode)
        {
            FileResult r = new FileResult();
            r.SourcePath = path ?? "";
            r.Mode = mode;
            r.Report.FileName = path ?? "";
            return r;
        }

        private static void ThenCancel(FileResult r)
        {
            r.Success = false;
            r.ErrorMessage = "已取消";
        }

        private static void Fail(FileResult r, Exception ex)
        {
            r.Success = false;
            string msg = ex.Message;
            if (ex is COMException)
                msg = "演示软件自动化调用失败：" + ex.Message +
                      "\n请确认：①本机已安装 Microsoft PowerPoint 或 WPS 演示；②能手动打开该文件；" +
                      "③软件没有被“安全模式”限制，也没有残留的无窗口进程；④仍失败可改用「字体映射」模式（不需要演示软件）。";
            else if (ex is UnauthorizedAccessException)
                msg = DescribeWriteDenied("（处理过程）", ex);
            else if (ex is NotSupportedException || ex is InvalidDataException)
                msg = ex.Message;
            if (ex.InnerException != null) msg += "\n（" + ex.InnerException.Message + "）";
            r.ErrorMessage = msg;
        }
    }
}
