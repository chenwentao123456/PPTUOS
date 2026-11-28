using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace PPTUOS
{
    /// <summary>
    /// 命令行界面。控制台版 PPTUOS-cli.exe 与图形版 exe 的 --cli 共用同一份实现，
    /// 这样图形界面和控制台的参数、输出格式和退出码完全一致。
    /// </summary>
    public static class Cli
    {
        [System.Runtime.InteropServices.DllImport("kernel32.dll")]
        private static extern bool AttachConsole(int dwProcessId);

        /// <summary>
        /// 中文 Windows 控制台默认代码页是 936（GBK），若直接输出 UTF-8 字节会乱码。
        /// 显式把控制台输出编码设为 UTF-8 后，.NET 会改用 WriteConsoleW 写入，
        /// 中文在任何代码页的窗口里都能正常显示（重定向到文件时则输出 UTF-8）。
        /// GUI 子系统（winexe）进程默认不连接父窗口的控制台，先 AttachConsole(-1) 再接上，
        /// 这样 `PPTUOS.exe --cli` 在命令行里的中文输出同样正常。
        /// </summary>
        public static void SetupConsoleEncoding()
        {
            try { AttachConsole(-1); } catch { }
            try { Console.OutputEncoding = new UTF8Encoding(false); }
            catch { }
            try { Console.InputEncoding = new UTF8Encoding(false); }
            catch { }
            // 极端情况下（无控制台且输出被重定向）编码设置可能失败，直接强制 stdout/stderr 用 UTF-8。
            try
            {
                if (Console.IsOutputRedirected)
                {
                    Console.SetOut(new StreamWriter(Console.OpenStandardOutput(), new UTF8Encoding(false)) { AutoFlush = true });
                    Console.SetError(new StreamWriter(Console.OpenStandardError(), new UTF8Encoding(false)) { AutoFlush = true });
                }
            }
            catch { }
        }

        /// <summary>控制台版入口：处理 --help / --selftest / --cli，返回进程退出码。</summary>
        public static int RunMain(string[] args)
        {
            SetupConsoleEncoding();
            try
            {
                if (HasFlag(args, "--help") || HasFlag(args, "-h") || HasFlag(args, "/?")) { PrintHelp(); return 0; }
                if (HasFlag(args, "--check-office")) return RunCheckOffice();
                if (HasFlag(args, "--selftest")) return RunSelfTest(args);
                if (!HasFlag(args, "--cli") && CollectFiles(args).Count == 0) { PrintHelp(); return 3; }
                return RunCli(args);
            }
            catch (Exception ex)
            {
                try { Console.Error.WriteLine("错误：" + ex.Message); } catch { }
                return 1;
            }
        }

        // ---------------------------------------------------------------- 环境检测
        /// <summary>
        /// --check-office：检查本机可用于「排版固化」的演示软件。
        /// 有 PowerPoint 或 WPS 演示的自动化接口即可尝试；实际导出能力因 WPS 版本而异，
        /// 建议再用一个样例跑一次 flatten 确认。
        /// </summary>
        public static int RunCheckOffice()
        {
            Console.WriteLine("PPTUOS " + Engine.Version + " 环境检测");
            Console.WriteLine();
            Console.WriteLine(OfficeCom.DescribeHostDetail().TrimEnd());
            Console.WriteLine();
            if (!OfficeCom.IsAvailable())
            {
                Console.WriteLine("结论：「排版固化」不可用（本机没有 PowerPoint / WPS 演示的自动化接口）。");
                Console.WriteLine("      仍可使用「字体映射」「字体随行包」「诊断」三种模式，它们不依赖演示软件。");
                return 2;
            }
            Console.WriteLine("结论：「排版固化」可以尝试。建议先拿一个样例验证导出是否正常：");
            Console.WriteLine("      PPTUOS-cli.exe --cli --mode flatten --out test_out 样例.pptx");
            Console.WriteLine("      命令成功（RESULT ok）即表示本机导出可用；失败时看错误提示，改用「字体映射」模式。");
            return 0;
        }

        // ---------------------------------------------------------------- 自检
        public static int RunSelfTest(string[] args)
        {
            string root = AppDomain.CurrentDomain.BaseDirectory;
            string sample = GetOption(args, "--sample");
            string logPath = GetOption(args, "--log");
            StringBuilder logBuf = new StringBuilder();
            Action<string> log = delegate (string s)
            {
                logBuf.AppendLine(s);
                try { Console.WriteLine(s); } catch { }
            };
            int code;
            try { code = Engine.SelfTest(root, sample, log); }
            catch (Exception ex) { log("自检异常：" + ex); code = 2; }
            if (!string.IsNullOrEmpty(logPath))
            {
                try { File.WriteAllText(logPath, logBuf.ToString(), new UTF8Encoding(true)); } catch { }
            }
            log(code == 0 ? "SELFTEST: PASS" : "SELFTEST: FAIL (" + code + ")");
            return code;
        }

        // ---------------------------------------------------------------- 批处理
        public static int RunCli(string[] args)
        {
            FixOptions opt = new FixOptions();
            string mode = GetOption(args, "--mode");
            if (mode == null) mode = "diagnose";
            switch (mode.ToLowerInvariant())
            {
                case "flatten": opt.Mode = FixMode.Flatten; break;
                case "remap": opt.Mode = FixMode.Remap; break;
                case "fontpack": opt.Mode = FixMode.FontPack; break;
                case "embed": case "embedfonts": case "embed-fonts": opt.Mode = FixMode.EmbedFonts; break;
                case "diagnose": opt.Mode = FixMode.Diagnose; break;
                default:
                    Console.Error.WriteLine("未知模式：" + mode + "（可选 flatten|remap|fontpack|embed|diagnose）");
                    return 3;
            }
            opt.OutputDir = GetOption(args, "--out");
            string dpi = GetOption(args, "--dpi");
            if (dpi != null) { int v; if (int.TryParse(dpi, out v)) opt.Dpi = Math.Max(72, Math.Min(600, v)); }
            opt.JpegQualityMode = HasFlag(args, "--jpg");
            opt.ExportPdf = HasFlag(args, "--pdf");
            if (HasFlag(args, "--no-backup")) opt.BackupEditable = false;
            if (HasFlag(args, "--all-fonts")) opt.FontPackAll = true;
            if (HasFlag(args, "--no-line-fix")) opt.FixLineSpacing = false;
            if (HasFlag(args, "--no-lock-autofit")) opt.LockAutoFit = false;
            if (HasFlag(args, "--no-transitions")) opt.KeepTransitions = false;
            if (HasFlag(args, "--no-animations")) opt.PreserveAnimations = false;
            if (HasFlag(args, "--video")) opt.ExportVideo = true;
            if (HasFlag(args, "--embed-remap")) opt.EmbedFallbackRemap = true;
            opt.SingleFamily = GetOption(args, "--single-family");
            opt.MappingPath = GetOption(args, "--mapping");
            opt.UosFontListPath = GetOption(args, "--uos-fonts");
            string suffix = GetOption(args, "--suffix");
            if (!string.IsNullOrEmpty(suffix)) opt.OutputSuffix = suffix;

            List<string> files = CollectFiles(args);
            if (files.Count == 0)
            {
                Console.Error.WriteLine("用法：PPTUOS-cli.exe --cli --mode flatten --out 输出目录 文件1.pptx [文件2.pptx ...]");
                return 3;
            }

            int failed = 0;
            for (int i = 0; i < files.Count; i++)
            {
                string f = files[i];
                Action<ProgressInfo> progress = delegate (ProgressInfo p)
                {
                    try
                    {
                        Console.Error.WriteLine("PROGRESS\t" + i + "\t" + (p.Percent >= 0 ? p.Percent.ToString() : "-1") + "\t" + p.Message);
                    }
                    catch { }
                };
                FileResult res;
                if (opt.Mode == FixMode.Diagnose)
                {
                    res = Engine.Diagnose(f, opt);
                    if (res.Success)
                    {
                        string dir = string.IsNullOrEmpty(opt.OutputDir) ? Path.GetDirectoryName(Path.GetFullPath(f)) : opt.OutputDir;
                        dir = Engine.ChooseWritableDir(dir, res.Warnings, "报告");
                        string html = Path.Combine(dir, Path.GetFileNameWithoutExtension(f) + "_诊断报告.html");
                        try { File.WriteAllText(html, res.Report.ToHtml(), new UTF8Encoding(false)); res.OutputPath = html; }
                        catch (Exception ex)
                        {
                            res.Success = false;
                            res.ErrorMessage = Engine.DescribeWriteDenied(html, ex);
                        }
                    }
                }
                else
                {
                    res = Engine.Fix(f, opt, progress, null);
                }

                if (res.Success)
                {
                    Console.WriteLine("RESULT\tok\t" + res.OutputPath + "\t" + Path.GetFileName(f) + "\t" + res.ElapsedMs + "ms");
                    foreach (string extra in res.ExtraOutputs) Console.WriteLine("EXTRA\t" + extra);
                    foreach (string w in res.Warnings) Console.WriteLine("WARN\t" + w);
                }
                else
                {
                    if (res.ErrorMessage != "已取消") failed++;
                    Console.WriteLine("RESULT\tfail\t" + res.OutputPath + "\t" + Path.GetFileName(f) + "\t" + res.ErrorMessage);
                }
            }
            return failed > 0 ? 2 : 0;
        }

        public static List<string> CollectFiles(string[] args)
        {
            List<string> files = new List<string>();
            foreach (string a in args)
            {
                if (a == null || a.Length == 0 || a.StartsWith("--")) continue;
                string ext = Path.GetExtension(a).ToLowerInvariant();
                if (ext == ".pptx" || ext == ".ppt" || ext == ".ppsx" || ext == ".pptm" || ext == ".pps")
                {
                    if (File.Exists(a)) files.Add(Path.GetFullPath(a));
                }
            }
            return files;
        }

        // ---------------------------------------------------------------- 工具
        public static bool HasFlag(string[] args, string name)
        {
            foreach (string a in args)
                if (string.Equals(a, name, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        public static string GetOption(string[] args, string name)
        {
            for (int i = 0; i < args.Length; i++)
            {
                string a = args[i];
                if (string.Equals(a, name, StringComparison.OrdinalIgnoreCase))
                    return (i + 1 < args.Length) ? args[i + 1] : "";
                if (a.StartsWith(name + "=", StringComparison.OrdinalIgnoreCase))
                    return a.Substring(name.Length + 1);
            }
            return null;
        }

        public static void PrintHelp()
        {
            Console.WriteLine();
            Console.WriteLine("PPT 跨平台排版修复器（Windows -> 统信 UOS）");
            Console.WriteLine();
            Console.WriteLine("用法：");
            Console.WriteLine("  PPTUOS.exe                       启动图形界面");
            Console.WriteLine("  PPTUOS-cli.exe --cli [选项] 文件...");
            Console.WriteLine();
            Console.WriteLine("模式：");
            Console.WriteLine("  flatten   排版固化：每页渲染成整页图片，UOS 上 100% 不跑版（不可再编辑）");
            Console.WriteLine("  remap     字体映射：把缺失字体换成 UOS 自带字体，保留可编辑（推荐）");
            Console.WriteLine("  fontpack  字体随行包：打包缺失字体 + UOS 一键安装脚本");
            Console.WriteLine("  diagnose  只诊断出报告，不改文件");
            Console.WriteLine();
            Console.WriteLine("命令行选项：");
            Console.WriteLine("  --mode flatten|remap|fontpack|embed|diagnose   处理模式（默认 diagnose）");
            Console.WriteLine("  --out DIR        输出目录（默认与源文件相同）");
            Console.WriteLine("  --dpi N          固化渲染 DPI（默认 220，可选 150/220/300/600）");
            Console.WriteLine("  --jpg            固化为 JPG（体积更小，默认 PNG 无损）");
            Console.WriteLine("  --pdf            固化时同时导出 PDF");
            Console.WriteLine("  --no-backup      不保留原始可编辑副本");
            Console.WriteLine("  --all-fonts      字体随行包包含源文件用到的全部字体（默认只含缺失字体）");
            Console.WriteLine("  --single-family  NAME  字体映射时全文统一为某一字体");
            Console.WriteLine("  --mapping FILE   自定义字体映射 JSON");
            Console.WriteLine("  --uos-fonts FILE 自定义 UOS 字体清单（check-fonts.sh 的输出）");
            Console.WriteLine("  --no-line-fix    不修正固定磅值行距");
            Console.WriteLine("  --no-lock-autofit 不锁定“根据文字调整形状大小”");
            Console.WriteLine("  --no-transitions 固化时不保留每页切换效果");
            Console.WriteLine("  --no-animations  固化时不保留页内动画（默认逐形状转图片保留出场顺序）");
            Console.WriteLine("  --video          固化时同时导出 MP4（完整保留切换、动画与音频，需要 PowerPoint）");
            Console.WriteLine("  --embed-remap    字体嵌入时，把 PowerPoint 不允许嵌入的字体自动映射为 UOS 字体");
            Console.WriteLine("  --suffix TEXT    输出文件名后缀（默认 _UOS）");
            Console.WriteLine();
            Console.WriteLine("其他：");
            Console.WriteLine("  --check-office   检测本机可用于「排版固化」的演示软件（PowerPoint / WPS 演示）");
            Console.WriteLine("  --selftest       自检（诊断 + 字体映射 + 固化结构校验）");
            Console.WriteLine();
            Console.WriteLine("示例：");
            Console.WriteLine("  PPTUOS-cli.exe --cli --mode flatten --out D:\\out --dpi 300 汇报.pptx");
            Console.WriteLine("  PPTUOS-cli.exe --cli --mode remap --single-family \"Noto Sans CJK SC\" 汇报.pptx");
            Console.WriteLine("  PPTUOS-cli.exe --cli --mode embed --embed-remap 汇报.pptx");
            Console.WriteLine("  PPTUOS-cli.exe --selftest --sample test\\samples\\sample_basic.pptx");
            Console.WriteLine();
        }
    }
}
