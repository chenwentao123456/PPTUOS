using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;

// 注意：本文件只在 build.ps1 -Gui（GUI 开发构建）时参与编译，
// 用假数据顶替真实 Engine，使界面开发不被引擎实现阻塞。
// 真实实现在 src/Engine.cs。两者公开签名必须完全一致。

namespace PPTUOS
{
    public static class Engine
    {
        public const string Version = "1.0.4-dev（模拟引擎）";

        public static string EnvironmentSummary()
        {
            return "【GUI 开发构建】使用模拟引擎，真实引擎请运行 build.ps1 完整构建";
        }

        public static FileResult Diagnose(string pptxPath, FixOptions opt)
        {
            return BuildFake(pptxPath, opt, FixMode.Diagnose, null, null);
        }

        public static FileResult Fix(string pptxPath, FixOptions opt,
                                     Action<ProgressInfo> progress, Func<bool> isCancelled)
        {
            return BuildFake(pptxPath, opt, opt.Mode, progress, isCancelled);
        }

        public static int SelfTest(string rootDir, string samplePath, Action<string> log)
        {
            if (log != null) log("模拟引擎：自检跳过（-Gui 构建）");
            return 0;
        }

        // GUI 会用到的写入辅助（真实实现见 Engine.cs；这里提供同签名的最小实现）。
        public static bool IsDirWritable(string dir)
        {
            try
            {
                Directory.CreateDirectory(dir);
                string probe = Path.Combine(dir, "_w.tmp");
                File.WriteAllText(probe, "x");
                File.Delete(probe);
                return true;
            }
            catch { return false; }
        }

        public static string DescribeWriteDenied(string path, Exception ex)
        {
            return "无法写入 " + path + "（" + ex.Message + "）。请换一个可写目录，或把程序复制到桌面后重试。";
        }

        public static string ChooseWritableDir(string preferred, List<string> warnings, string what)
        {
            if (!string.IsNullOrEmpty(preferred) && IsDirWritable(preferred)) return preferred;
            string fallback = Path.Combine(Path.GetTempPath(), "PPTUOS");
            if (warnings != null) warnings.Add((what ?? "输出") + "目录不可写，已改用 " + fallback);
            return fallback;
        }

        private static FileResult BuildFake(string path, FixOptions opt, FixMode mode,
                                            Action<ProgressInfo> progress, Func<bool> isCancelled)
        {
            FileResult r = new FileResult();
            r.SourcePath = path;
            r.Mode = mode;
            r.Report.FileName = path;
            r.Report.OfficeHost = "PowerPoint 16.0（模拟）";
            r.Report.SlideSize = "16:9 (13.333in x 7.5in)";
            r.Report.SlidesTotal = 12;
            long t0 = Environment.TickCount;

            FontUsage f1 = new FontUsage(); f1.Typeface = "微软雅黑"; f1.Count = 128; f1.InTheme = true;
            f1.Categories.Add("ea"); f1.Parts.Add("slide1.xml"); f1.Risk = "high"; f1.ReplaceWith = "Noto Sans CJK SC";
            f1.Note = "Windows 专有字体，UOS 默认不带。";
            FontUsage f2 = new FontUsage(); f2.Typeface = "宋体"; f2.Count = 64; f2.InTheme = true;
            f2.Categories.Add("ea"); f2.Risk = "high"; f2.ReplaceWith = "Noto Serif CJK SC";
            FontUsage f3 = new FontUsage(); f3.Typeface = "Calibri"; f3.Count = 40;
            f3.Categories.Add("latin"); f3.Risk = "medium"; f3.ReplaceWith = "Liberation Sans";
            FontUsage f4 = new FontUsage(); f4.Typeface = "思源黑体"; f4.Count = 8;
            f4.Categories.Add("ea"); f4.AvailableOnUos = true; f4.Risk = "low";
            r.Report.Fonts.Add(f1); r.Report.Fonts.Add(f2); r.Report.Fonts.Add(f3); r.Report.Fonts.Add(f4);
            r.Report.MissingOnUos.AddRange(new string[] { "微软雅黑", "宋体", "Calibri" });

            if (mode == FixMode.Diagnose)
            {
                r.Success = true;
                if (progress != null) progress(new ProgressInfo(100, "诊断", "诊断完成（模拟）"));
                r.ElapsedMs = Environment.TickCount - t0;
                return r;
            }

            int total = mode == FixMode.Flatten ? 12 : 4;
            for (int i = 1; i <= total; i++)
            {
                if (isCancelled != null && isCancelled())
                {
                    r.Success = false; r.ErrorMessage = "已取消";
                    r.ElapsedMs = Environment.TickCount - t0;
                    return r;
                }
                Thread.Sleep(120);
                if (progress != null)
                    progress(new ProgressInfo(i * 100 / total, FixOptions.ModeName(mode),
                        "（模拟）处理第 " + i + "/" + total + " 步"));
            }

            string outDir = string.IsNullOrEmpty(opt.OutputDir) ? Path.GetDirectoryName(path) : opt.OutputDir;
            string baseName = Path.GetFileNameWithoutExtension(path);
            if (mode == FixMode.Flatten)
            {
                r.OutputPath = Path.Combine(outDir, baseName + opt.OutputSuffix + ".pptx");
                r.Report.AppliedMappings["微软雅黑"] = "（图片化，无字体依赖）";
                r.Report.SlidesFlattened = 12;
                r.Report.Notes.Add("图片版不可编辑；已保留 *_原始可编辑.pptx 备份。");
            }
            else if (mode == FixMode.Remap)
            {
                r.OutputPath = Path.Combine(outDir, baseName + opt.OutputSuffix + ".pptx");
                r.Report.AppliedMappings["微软雅黑"] = "Noto Sans CJK SC";
                r.Report.AppliedMappings["宋体"] = "Noto Serif CJK SC";
                r.Report.AppliedMappings["Calibri"] = "Liberation Sans";
            }
            else
            {
                r.OutputPath = Path.Combine(outDir, baseName + opt.OutputSuffix + "字体包");
            }
            r.Success = true;
            r.Report.OutputBytes = 1024 * 1024 * 3;
            r.ElapsedMs = Environment.TickCount - t0;
            if (progress != null) progress(new ProgressInfo(100, "完成", "处理完成（模拟）"));
            return r;
        }
    }
}
