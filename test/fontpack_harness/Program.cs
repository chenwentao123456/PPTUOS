using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Xml;
using PPTUOS;

namespace FontPackHarness
{
    /// <summary>
    /// FontPack 独立验收 harness：编译单元 = CoreApi.cs + FontPack.cs + Program.cs。
    /// 运行：build.ps1（csc 编译 fp.exe 后执行），全部通过输出 ALL PASS。
    /// </summary>
    internal static class Program
    {
        private static int passed;
        private static int failed;

        private static int Main(string[] args)
        {
            try { Console.OutputEncoding = new UTF8Encoding(false); }
            catch { }

            bool fallbackOnly = false;
            if (args != null)
            {
                for (int i = 0; i < args.Length; i++)
                    if (string.Equals(args[i], "--fallback-only", StringComparison.OrdinalIgnoreCase))
                        fallbackOnly = true;
            }

            Console.WriteLine("=== PPTUOS FontPack harness ===");
            Console.WriteLine("本机：" + Environment.MachineName + " / " + Environment.OSVersion);
            Console.WriteLine("基目录：" + AppDomain.CurrentDomain.BaseDirectory);

            if (fallbackOnly)
            {
                Console.WriteLine("模式：仅测试「脚本模板缺失 → 内置 fallback 脚本」路径");
                string fbRoot = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "out_fb");
                try
                {
                    if (Directory.Exists(fbRoot)) Directory.Delete(fbRoot, true);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("清理旧 out_fb/ 失败：" + ex.Message);
                }
                RunFallbackCase(fbRoot);
                return Finish();
            }

            string outRoot = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "out");
            try
            {
                if (Directory.Exists(outRoot)) Directory.Delete(outRoot, true);
            }
            catch (Exception ex)
            {
                Console.WriteLine("清理旧 out/ 失败：" + ex.Message);
            }

            RunMainCase(outRoot);
            RunIncludeAllCase(Path.Combine(outRoot, "include_all"));
            RunEmptyCase(Path.Combine(outRoot, "empty_fonts"));
            return Finish();
        }

        private static int Finish()
        {
            Console.WriteLine();
            Console.WriteLine("---------- 汇总 ----------");
            Console.WriteLine("PASS: " + passed + "  FAIL: " + failed);
            if (failed == 0)
            {
                Console.WriteLine("ALL PASS");
                return 0;
            }
            Console.WriteLine("FAILED");
            return 1;
        }

        // ------------------------------------------------------------------
        //  case 1：仅缺失字体模式（主用例，断言最全）
        // ------------------------------------------------------------------

        private static void RunMainCase(string outRoot)
        {
            Console.WriteLine();
            Console.WriteLine("--- case 1：仅缺失字体模式（微软雅黑 / 宋体 / Calibri / 不存在的字体XYZ / Arial 已可用）---");

            List<FontUsage> fonts = new List<FontUsage>();
            fonts.Add(MakeFont("Microsoft YaHei", 12, false));
            fonts.Add(MakeFont("宋体", 3, false));
            fonts.Add(MakeFont("Calibri", 8, false));
            fonts.Add(MakeFont("不存在的字体XYZ", 1, false));
            fonts.Add(MakeFont("Arial", 5, true)); // UOS 已可用 → 仅缺失模式应跳过

            List<string> warnings = new List<string>();
            List<ProgressInfo> progress = new List<ProgressInfo>();
            FontPackResult result = null;
            bool threw = false;
            try
            {
                result = FontPack.Build(fonts, false, outRoot, "sample_basic", progress.Add, warnings);
            }
            catch (Exception ex)
            {
                threw = true;
                Console.WriteLine("Build 抛出异常：" + ex);
            }
            Check(!threw, "Build 不抛异常");
            if (result == null) return;

            string pkg = result.Directory;
            Check(pkg != null && Directory.Exists(pkg), "字体包目录存在");
            if (pkg == null) return;
            Console.WriteLine("    输出目录：" + pkg);
            Check(pkg.EndsWith("sample_basic字体包", StringComparison.Ordinal), "目录名 = <源文件名>字体包");

            string fontsDir = Path.Combine(pkg, "fonts");
            Check(Directory.Exists(fontsDir), "fonts/ 子目录存在");
            Check(File.Exists(Path.Combine(pkg, "install-fonts.sh")), "install-fonts.sh 存在");
            Check(File.Exists(Path.Combine(pkg, "check-fonts.sh")), "check-fonts.sh 存在");
            Check(File.Exists(Path.Combine(pkg, "fonts.conf")), "fonts.conf 存在");
            Check(File.Exists(Path.Combine(pkg, "readme.txt")), "readme.txt 存在");
            Check(File.Exists(Path.Combine(pkg, "fontpack.manifest.json")), "fontpack.manifest.json 存在");

            string[] fontFiles = Directory.GetFiles(fontsDir);
            Console.WriteLine("    fonts/ 文件：" + JoinNames(fontFiles));
            Check(fontFiles.Length >= 2, "fonts/ 中至少有 2 个字体文件（实际 " + fontFiles.Length + "）");
            Check(result.FontFiles.Count == fontFiles.Length,
                  "FontFiles 数量与 fonts/ 文件数一致（" + result.FontFiles.Count + " vs " + fontFiles.Length + "）");
            bool allExist = true;
            for (int i = 0; i < result.FontFiles.Count; i++)
                if (!File.Exists(result.FontFiles[i])) allExist = false;
            Check(allExist, "FontFiles 中每个文件都存在");
            Check(CountFileName(fontFiles, "msyh.ttc") == 1, "已打包微软雅黑 msyh.ttc 且只导出一次（.ttc 不拆分）");
            Check(CountFileName(fontFiles, "simsun.ttc") == 1, "已打包宋体 simsun.ttc 且只导出一次");
            Check(CountFileName(fontFiles, "calibri.ttf") == 1, "已打包 Calibri（calibri.ttf）");
            Check(CountFileName(fontFiles, "arial.ttf") == 0, "UOS 已可用的 Arial 未被复制");

            Check(result.MissingFiles.Count == 1, "MissingFiles 数量 = 1（实际 " + result.MissingFiles.Count + "）");
            Check(result.MissingFiles.Count == 1 &&
                  string.Equals(result.MissingFiles[0], "不存在的字体XYZ", StringComparison.Ordinal),
                  "MissingFiles = [不存在的字体XYZ]");
            Check(warnings.Count > 0, "warnings 非空（实际 " + warnings.Count + " 条）");
            Check(HasContaining(warnings, "不存在的字体XYZ"), "warnings 提到缺失字体“不存在的字体XYZ”");
            Check(result.Skipped.Contains("Arial"), "Skipped 包含 Arial（UOS 已可用被跳过）");
            Check(!HasContaining(warnings, "未找到脚本模板"), "内嵌脚本模板已命中（无“模板缺失”警告）");
            Console.WriteLine("    warnings 摘要：" + warnings[0]);

            // ---- install-fonts.sh ----
            string installPath = Path.Combine(pkg, "install-fonts.sh");
            string installText = File.ReadAllText(installPath, Encoding.UTF8);
            Check(installText.StartsWith("#!/bin/bash", StringComparison.Ordinal), "install-fonts.sh 以 #!/bin/bash 开头");
            Check(installText.IndexOf("@@", StringComparison.Ordinal) < 0, "install-fonts.sh 无未替换的 @@ 占位符");
            Check(!HasCrByte(installPath), "install-fonts.sh 不含 CR（无 CRLF）");
            Check(installText.Contains("msyh.ttc") && installText.Contains("simsun.ttc"),
                  "install-fonts.sh 的 FONT_FILES 引用实际字体文件名");
            Check(installText.Contains("pptuos"), "install-fonts.sh 安装到 pptuos 子目录");
            Check(installText.Contains("fc-cache"), "install-fonts.sh 调用 fc-cache");
            Check(installText.Contains("--uninstall"), "install-fonts.sh 支持 --uninstall");
            Check(installText.Contains("XDG_DATA_HOME"), "install-fonts.sh 尊重 XDG_DATA_HOME");

            // ---- check-fonts.sh ----
            string checkPath = Path.Combine(pkg, "check-fonts.sh");
            string checkText = File.ReadAllText(checkPath, Encoding.UTF8);
            Check(checkText.StartsWith("#!/bin/bash", StringComparison.Ordinal), "check-fonts.sh 以 #!/bin/bash 开头");
            Check(checkText.IndexOf("@@", StringComparison.Ordinal) < 0, "check-fonts.sh 无未替换的 @@ 占位符");
            Check(!HasCrByte(checkPath), "check-fonts.sh 不含 CR（无 CRLF）");
            Check(checkText.Contains("fc-list"), "check-fonts.sh 使用 fc-list 列出本机字体");

            // ---- bash -n 语法检查 ----
            string bashOutput;
            bool installSyntax = BashSyntaxCheck(installPath, out bashOutput);
            if (!installSyntax) Console.WriteLine("    bash -n install 输出：" + bashOutput);
            Check(installSyntax, "install-fonts.sh 通过 bash -n 语法检查");
            bool checkSyntax = BashSyntaxCheck(checkPath, out bashOutput);
            if (!checkSyntax) Console.WriteLine("    bash -n check 输出：" + bashOutput);
            Check(checkSyntax, "check-fonts.sh 通过 bash -n 语法检查");

            // ---- fonts.conf ----
            string confPath = Path.Combine(pkg, "fonts.conf");
            bool xmlOk = true;
            string xmlError = "";
            try
            {
                XmlReaderSettings settings = new XmlReaderSettings();
                settings.DtdProcessing = DtdProcessing.Ignore;
                settings.XmlResolver = null;
                using (XmlReader reader = XmlReader.Create(confPath, settings))
                {
                    XmlDocument doc = new XmlDocument();
                    doc.Load(reader);
                }
            }
            catch (Exception ex)
            {
                xmlOk = false;
                xmlError = ex.Message;
            }
            if (!xmlOk) Console.WriteLine("    fonts.conf XML 解析失败：" + xmlError);
            Check(xmlOk, "fonts.conf 是合法 XML（转义正确）");
            string confText = File.ReadAllText(confPath, Encoding.UTF8);
            Check(confText.Contains("<fontconfig>") && confText.Contains("</fontconfig>"), "fonts.conf 含 fontconfig 根节点");
            Check(confText.Contains("<alias>") && confText.Contains("<prefer>"), "fonts.conf 含 alias/prefer 段");
            Check(confText.Contains("微软雅黑") || confText.Contains("Microsoft YaHei"),
                  "fonts.conf 覆盖常见 Windows 字体名（微软雅黑）");
            Check(confText.Contains(".local/share/fonts/pptuos"), "fonts.conf 指向用户字体安装目录");

            // ---- manifest ----
            string manifest = File.ReadAllText(Path.Combine(pkg, "fontpack.manifest.json"), Encoding.UTF8);
            Check(manifest.Contains("\"generatedAt\""), "manifest 含 generatedAt");
            Check(manifest.Contains("\"includeAll\": false"), "manifest includeAll=false");
            Check(manifest.Contains("\"generator\": \"PPTUOS\""), "manifest generator=PPTUOS");
            Check(manifest.Contains("\"name\"") && manifest.Contains("\"file\"") &&
                  manifest.Contains("\"size\"") && manifest.Contains("\"source\""),
                  "manifest fonts 条目字段完整（name/file/size/source）");
            Check(manifest.Contains("不存在的字体XYZ"), "manifest missing 含“不存在的字体XYZ”");
            Check(manifest.Contains("Arial"), "manifest skipped 含 Arial");
            Check(manifest.Contains("\"missing\""), "manifest 含 missing 数组");
            Check(manifest.Contains("\"skipped\""), "manifest 含 skipped 数组");
            Check(!HasCrByte(Path.Combine(pkg, "fontpack.manifest.json")), "manifest 使用 LF 换行");

            // ---- readme ----
            string readme = File.ReadAllText(Path.Combine(pkg, "readme.txt"), Encoding.UTF8);
            Check(readme.Contains("install-fonts.sh"), "readme 含安装方法");
            Check(readme.Contains("check-fonts.sh"), "readme 含校验方法");
            Check(readme.Contains("--uninstall"), "readme 含卸载方法");
            Check(readme.Contains("版权"), "readme 含字体版权提示");
            Check(readme.Contains("不存在的字体XYZ"), "readme 列出未找到的字体");

            // ---- progress ----
            Check(progress.Count >= 8, "progress 回调次数 >= 8（实际 " + progress.Count + "）");
            Check(progress.Count > 0 && progress[0].Percent == 0, "首次进度 = 0%");
            Check(progress.Count > 0 && progress[progress.Count - 1].Percent == 100, "最后进度 = 100%");
            bool monotonic = true;
            int last = -1;
            for (int i = 0; i < progress.Count; i++)
            {
                if (progress[i].Percent < last) monotonic = false;
                last = progress[i].Percent;
                if (progress[i].Percent < 0 || progress[i].Percent > 100) monotonic = false;
            }
            Check(monotonic, "progress 百分比在 0~100 且单调不减");
            Check(HasStage(progress, "完成"), "progress 含「完成」阶段");
            Check(AllMessagesNonEmpty(progress), "progress 每步都有中文 Message");

            // ---- 重复生成（覆盖旧包）----
            bool rerunOk = true;
            try
            {
                FontPackResult again = FontPack.Build(fonts, false, outRoot, "sample_basic", null, new List<string>());
                rerunOk = again.Directory == pkg && Directory.Exists(pkg);
            }
            catch (Exception ex)
            {
                rerunOk = false;
                Console.WriteLine("    重复生成异常：" + ex.Message);
            }
            Check(rerunOk, "重复生成到同一目录不抛异常（覆盖旧包）");
        }

        // ------------------------------------------------------------------
        //  case 2：包含全部字体模式
        // ------------------------------------------------------------------

        private static void RunIncludeAllCase(string outRoot)
        {
            Console.WriteLine();
            Console.WriteLine("--- case 2：包含全部字体模式（includeAll=true）---");

            List<FontUsage> fonts = new List<FontUsage>();
            fonts.Add(MakeFont("Microsoft YaHei", 12, false));
            fonts.Add(MakeFont("宋体", 3, false));
            fonts.Add(MakeFont("Calibri", 8, false));
            fonts.Add(MakeFont("Arial", 5, true)); // includeAll 下也应导出

            List<string> warnings = new List<string>();
            FontPackResult result = null;
            bool threw = false;
            try
            {
                result = FontPack.Build(fonts, true, outRoot, "all_fonts", null, warnings);
            }
            catch (Exception ex)
            {
                threw = true;
                Console.WriteLine("Build 抛出异常：" + ex);
            }
            Check(!threw, "includeAll 模式不抛异常");
            if (result == null) return;

            string[] fontFiles = Directory.GetFiles(Path.Combine(result.Directory, "fonts"));
            Console.WriteLine("    fonts/ 文件：" + JoinNames(fontFiles));
            Check(fontFiles.Length >= 4, "fonts/ 中字体文件 >= 4（实际 " + fontFiles.Length + "）");
            Check(CountFileName(fontFiles, "msyh.ttc") == 1 && CountFileName(fontFiles, "simsun.ttc") == 1 &&
                  CountFileName(fontFiles, "calibri.ttf") == 1, "包含全部字体：微软雅黑/宋体/Calibri 均已导出");
            Check(result.Skipped.Count == 0, "includeAll 模式下 Skipped 为空（实际 " + result.Skipped.Count + "）");

            string arialFile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Fonts), "arial.ttf");
            if (File.Exists(arialFile))
                Check(CountFileName(fontFiles, "arial.ttf") == 1, "包含全部字体：Arial（arial.ttf）已导出");
            else
                Console.WriteLine("[SKIP] 本机无 arial.ttf，跳过 Arial 断言");

            string manifest = File.ReadAllText(Path.Combine(result.Directory, "fontpack.manifest.json"), Encoding.UTF8);
            Check(manifest.Contains("\"includeAll\": true"), "manifest includeAll=true");
        }

        // ------------------------------------------------------------------
        //  case 3：空字体列表（PPT 无字体 / 扫描失败）
        // ------------------------------------------------------------------

        private static void RunEmptyCase(string outRoot)
        {
            Console.WriteLine();
            Console.WriteLine("--- case 3：空字体列表（fonts=null）---");

            List<string> warnings = new List<string>();
            FontPackResult result = null;
            bool threw = false;
            try
            {
                result = FontPack.Build(null, false, outRoot, "empty_ppt", null, warnings);
            }
            catch (Exception ex)
            {
                threw = true;
                Console.WriteLine("Build 抛出异常：" + ex);
            }
            Check(!threw, "空字体列表不抛异常");
            if (result == null) return;

            Check(Directory.Exists(result.Directory), "空字体列表也生成字体包目录");
            Check(result.FontFiles.Count == 0, "空包 FontFiles 为空");
            Check(warnings.Count > 0, "空字体列表产生中文警告（实际 " + warnings.Count + " 条）");
            Check(File.Exists(Path.Combine(result.Directory, "install-fonts.sh")), "空包 install-fonts.sh 存在");

            string installPath = Path.Combine(result.Directory, "install-fonts.sh");
            string installText = File.ReadAllText(installPath, Encoding.UTF8);
            Check(installText.IndexOf("@@", StringComparison.Ordinal) < 0, "空包 install-fonts.sh 无 @@ 占位符");
            Check(installText.Contains("FONT_COUNT=0"), "空包 FONT_COUNT=0");
            string bashOutput;
            bool syntax = BashSyntaxCheck(installPath, out bashOutput);
            if (!syntax) Console.WriteLine("    bash -n 输出：" + bashOutput);
            Check(syntax, "空包 install-fonts.sh 通过 bash -n 语法检查");

            // 调用方若已自带「字体包」后缀，不应出现「xx字体包字体包」
            FontPackResult named = FontPack.Build(null, false, outRoot, "已经命名字体包", null, new List<string>());
            Check(named.Directory != null && Path.GetFileName(named.Directory) == "已经命名字体包",
                  "baseName 已含「字体包」后缀时不重复拼接");
        }

        // ------------------------------------------------------------------
        //  case 4：脚本模板全部缺失 → 内置 fallback 脚本（单独 exe，位于无 assets 目录）
        // ------------------------------------------------------------------

        private static void RunFallbackCase(string outRoot)
        {
            Console.WriteLine();
            Console.WriteLine("--- case 4：脚本模板缺失 → fallback 脚本（不崩溃）---");

            List<FontUsage> fonts = new List<FontUsage>();
            fonts.Add(MakeFont("Calibri", 6, false));
            List<string> warnings = new List<string>();
            FontPackResult result = null;
            bool threw = false;
            try
            {
                result = FontPack.Build(fonts, false, outRoot, "fallback_ppt", null, warnings);
            }
            catch (Exception ex)
            {
                threw = true;
                Console.WriteLine("Build 抛出异常：" + ex);
            }
            Check(!threw, "模板缺失时不抛异常");
            if (result == null) return;

            Check(HasContaining(warnings, "未找到脚本模板"), "warnings 含清晰的模板缺失中文警告");
            Check(Directory.Exists(result.Directory), "模板缺失时仍生成字体包目录");

            string installPath = Path.Combine(result.Directory, "install-fonts.sh");
            Check(File.Exists(installPath), "fallback install-fonts.sh 存在");
            string installText = File.ReadAllText(installPath, Encoding.UTF8);
            Check(installText.StartsWith("#!/bin/bash", StringComparison.Ordinal), "fallback 脚本以 #!/bin/bash 开头");
            Check(installText.IndexOf("@@", StringComparison.Ordinal) < 0, "fallback 脚本无 @@ 占位符");
            Check(!HasCrByte(installPath), "fallback 脚本无 CRLF");
            Check(installText.Contains("calibri.ttf"), "fallback 脚本引用实际字体文件");
            string bashOutput;
            bool syntax = BashSyntaxCheck(installPath, out bashOutput);
            if (!syntax) Console.WriteLine("    bash -n 输出：" + bashOutput);
            Check(syntax, "fallback install-fonts.sh 通过 bash -n 语法检查");

            string checkPath = Path.Combine(result.Directory, "check-fonts.sh");
            Check(File.Exists(checkPath), "fallback check-fonts.sh 存在");
            bool checkSyntax = BashSyntaxCheck(checkPath, out bashOutput);
            if (!checkSyntax) Console.WriteLine("    bash -n 输出：" + bashOutput);
            Check(checkSyntax, "fallback check-fonts.sh 通过 bash -n 语法检查");
            Check(File.Exists(Path.Combine(result.Directory, "fonts.conf")) &&
                  File.Exists(Path.Combine(result.Directory, "readme.txt")) &&
                  File.Exists(Path.Combine(result.Directory, "fontpack.manifest.json")),
                  "模板缺失时其余 3 个文件仍完整生成");
        }

        // ------------------------------------------------------------------
        //  断言 / 工具
        // ------------------------------------------------------------------

        private static FontUsage MakeFont(string typeface, int count, bool availableOnUos)
        {
            FontUsage f = new FontUsage();
            f.Typeface = typeface;
            f.Count = count;
            f.AvailableOnUos = availableOnUos;
            f.InTheme = false;
            f.InDefaultTextStyle = false;
            f.Risk = availableOnUos ? "low" : "high";
            f.Categories.Add("ea");
            f.Parts.Add("slide1.xml");
            return f;
        }

        private static void Check(bool condition, string name)
        {
            if (condition)
            {
                passed++;
                Console.WriteLine("[PASS] " + name);
            }
            else
            {
                failed++;
                Console.WriteLine("[FAIL] " + name);
            }
        }

        private static string JoinNames(string[] paths)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < paths.Length; i++)
            {
                if (i > 0) sb.Append(", ");
                sb.Append(Path.GetFileName(paths[i]));
            }
            return sb.ToString();
        }

        private static int CountFileName(string[] paths, string fileName)
        {
            int n = 0;
            for (int i = 0; i < paths.Length; i++)
                if (string.Equals(Path.GetFileName(paths[i]), fileName, StringComparison.OrdinalIgnoreCase)) n++;
            return n;
        }

        private static bool HasContaining(List<string> values, string text)
        {
            for (int i = 0; i < values.Count; i++)
                if (values[i] != null && values[i].IndexOf(text, StringComparison.Ordinal) >= 0) return true;
            return false;
        }

        private static bool HasStage(List<ProgressInfo> values, string stage)
        {
            for (int i = 0; i < values.Count; i++)
                if (values[i] != null && string.Equals(values[i].Stage, stage, StringComparison.Ordinal)) return true;
            return false;
        }

        private static bool AllMessagesNonEmpty(List<ProgressInfo> values)
        {
            for (int i = 0; i < values.Count; i++)
                if (values[i] == null || string.IsNullOrEmpty(values[i].Message)) return false;
            return true;
        }

        private static bool HasCrByte(string path)
        {
            if (!File.Exists(path)) return false;
            byte[] bytes = File.ReadAllBytes(path);
            for (int i = 0; i < bytes.Length; i++)
                if (bytes[i] == 13) return true;
            return false;
        }

        /// <summary>
        /// 用 msys2 的 bash -n 做脚本语法检查。
        /// 先把 Windows 路径转成 /c/... 形式；若因路径编码失败，则退回 stdin 方式。
        /// </summary>
        private static bool BashSyntaxCheck(string shPath, out string output)
        {
            output = "";
            string bash = @"C:\msys64\usr\bin\bash.exe";
            if (!File.Exists(bash))
            {
                output = "未找到 msys2 bash：" + bash;
                return false;
            }

            string msysPath = ToMsysPath(shPath);
            bool ok;
            output = RunBash(bash, "-n \"" + msysPath + "\"", null, out ok);
            if (ok) return true;
            if (output.IndexOf("No such file or directory", StringComparison.OrdinalIgnoreCase) < 0) return false;

            // 路径编码问题：改用 stdin 传入脚本内容做语法检查
            string script = File.ReadAllText(shPath, Encoding.UTF8);
            string stdinOutput = RunBash(bash, "-n", script, out ok);
            output = "路径方式失败（" + output + "），stdin 方式：" + stdinOutput;
            return ok;
        }

        private static string ToMsysPath(string windowsPath)
        {
            string p = Path.GetFullPath(windowsPath).Replace('\\', '/');
            if (p.Length >= 2 && p[1] == ':')
            {
                char drive = char.ToLowerInvariant(p[0]);
                string rest = p.Substring(2);
                if (!rest.StartsWith("/", StringComparison.Ordinal)) rest = "/" + rest;
                return "/" + drive + rest;
            }
            return p;
        }

        private static string RunBash(string bash, string arguments, string stdinText, out bool success)
        {
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = bash;
            psi.Arguments = arguments;
            psi.UseShellExecute = false;
            psi.RedirectStandardInput = stdinText != null;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            psi.CreateNoWindow = true;
            psi.StandardOutputEncoding = new UTF8Encoding(false);
            psi.StandardErrorEncoding = new UTF8Encoding(false);
            try
            {
                using (Process p = Process.Start(psi))
                {
                    if (stdinText != null)
                    {
                        p.StandardInput.Write(stdinText);
                        p.StandardInput.Close();
                    }
                    string err = p.StandardError.ReadToEnd();
                    string std = p.StandardOutput.ReadToEnd();
                    p.WaitForExit();
                    success = p.ExitCode == 0;
                    return (std + err).Trim();
                }
            }
            catch (Exception ex)
            {
                success = false;
                return ex.Message;
            }
        }
    }
}
