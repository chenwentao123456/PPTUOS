using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using Microsoft.Win32;

namespace PPTUOS
{
    /// <summary>
    /// 字体随行包生成结果（Engine 用它填充 FileResult）。
    /// </summary>
    public sealed class FontPackResult
    {
        /// <summary>字体包目录（绝对路径）。</summary>
        public string Directory;
        /// <summary>已复制到 fonts/ 下的字体文件绝对路径。</summary>
        public List<string> FontFiles;
        /// <summary>未能在本机定位到文件的字体名（需要用户自行补齐）。</summary>
        public List<string> MissingFiles;
        /// <summary>按要求主动跳过的字体名（UOS 已具备 / 主题引用等）。</summary>
        public List<string> Skipped;

        public FontPackResult()
        {
            FontFiles = new List<string>();
            MissingFiles = new List<string>();
            Skipped = new List<string>();
        }
    }

    /// <summary>
    /// 字体随行包：扫描 PPT 用到的字体 → 从 Windows 注册表/字体目录定位字体文件 →
    /// 输出「fonts/ + 安装脚本 + 校验脚本 + fonts.conf + readme + manifest」目录。
    /// 只依赖 CoreApi.cs 与 .NET Framework 内置库。
    /// </summary>
    public static class FontPack
    {
        // ------------------------------------------------------------------
        //  常量 / 表
        // ------------------------------------------------------------------

        private const string PackageSuffix = "字体包";

        private static readonly string[] SupportedExtensions = new string[] { ".ttf", ".ttc", ".otf", ".otc" };

        /// <summary>中文名 ↔ 英文名对照表（用于注册表索引、别名匹配与 fonts.conf）。</summary>
        private static readonly string[,] AliasPairs = new string[,]
        {
            { "Microsoft YaHei UI", "微软雅黑 UI" },
            { "Microsoft YaHei", "微软雅黑" },
            { "SimSun", "宋体" },
            { "NSimSun", "新宋体" },
            { "SimHei", "黑体" },
            { "KaiTi", "楷体" },
            { "FangSong", "仿宋" },
            { "DengXian", "等线" },
            { "LiSu", "隶书" },
            { "YouYuan", "幼圆" },
            { "STXihei", "华文细黑" },
            { "STZhongsong", "华文中宋" },
            { "STKaiti", "华文楷体" },
            { "STFangsong", "华文仿宋" },
            { "FZShuTi", "方正舒体" },
            { "FZYaoTi", "方正姚体" }
        };

        /// <summary>fonts.conf 里需要兜底 alias 的常见 Windows 字体名。</summary>
        private static readonly string[] CommonWindowsFonts = new string[]
        {
            "微软雅黑", "Microsoft YaHei", "Microsoft YaHei UI",
            "宋体", "SimSun", "新宋体", "NSimSun", "黑体", "SimHei", "楷体", "KaiTi",
            "仿宋", "FangSong", "等线", "DengXian", "隶书", "LiSu", "幼圆", "YouYuan",
            "华文细黑", "STXihei", "华文中宋", "STZhongsong", "华文楷体", "STKaiti",
            "华文仿宋", "STFangsong", "方正舒体", "FZShuTi", "方正姚体", "FZYaoTi",
            "Calibri", "Cambria", "Arial", "Times New Roman", "Tahoma", "Verdana",
            "Segoe UI", "Consolas", "Courier New"
        };

        /// <summary>字体风格后缀（归一化后无空格；长的在前，用于去后缀匹配）。</summary>
        private static readonly string[] StyleSuffixes = new string[]
        {
            "semilightitalic", "semibolditalic", "extralightitalic", "extrabolditalic",
            "semilight", "semibold", "extralight", "extrabold",
            "bolditalic", "lightitalic", "blackitalic", "mediumitalic",
            "regular", "italic", "medium", "black", "light", "bold", "thin", "heavy", "book"
        };

        // ------------------------------------------------------------------
        //  对外主入口
        // ------------------------------------------------------------------

        /// <summary>
        /// 生成字体随行包。
        /// </summary>
        /// <param name="fonts">PPT 扫描出的字体使用列表（可为 null / 空）。</param>
        /// <param name="includeAll">true=包含全部字体；false=只包含 UOS 上缺失的字体。</param>
        /// <param name="outputDir">输出根目录；null/空=当前工作目录。</param>
        /// <param name="baseName">包名（通常是 PPT 文件名，不含扩展名）。</param>
        /// <param name="progress">进度回调（可 null）。</param>
        /// <param name="warnings">非致命问题收集（可 null）。</param>
        /// <returns>生成结果；只有输出目录无法创建等致命情况才抛 IOException。</returns>
        public static FontPackResult Build(List<FontUsage> fonts, bool includeAll, string outputDir, string baseName,
                                           Action<ProgressInfo> progress, List<string> warnings)
        {
            if (warnings == null) warnings = new List<string>();
            FontPackResult result = new FontPackResult();
            string generated = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);

            Report(progress, 0, "准备", "开始生成字体随行包…");

            // ---------- 1. 收集需要打包的字体 ----------
            List<string> requested = new List<string>();
            List<string> skipped = new List<string>();
            HashSet<string> seenNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (fonts != null)
            {
                for (int i = 0; i < fonts.Count; i++)
                {
                    FontUsage fu = fonts[i];
                    if (fu == null) continue;
                    string name = fu.Typeface == null ? "" : fu.Typeface.Trim();
                    if (name.Length == 0) continue;
                    if (IsThemeReference(name))
                    {
                        AddUniqueString(skipped, name);
                        continue;
                    }
                    if (!includeAll && fu.AvailableOnUos)
                    {
                        AddUniqueString(skipped, name);
                        continue;
                    }
                    if (seenNames.Add(Norm(name))) requested.Add(name);
                }
            }

            if (fonts == null || fonts.Count == 0)
            {
                warnings.Add("未从演示文稿中收集到任何字体（字体列表为空），将生成空字体包；" +
                             "可把所需字体文件手动放入 fonts/ 后使用 install-fonts.sh 安装。");
            }
            else if (requested.Count == 0)
            {
                if (!includeAll)
                    warnings.Add("按「仅缺失字体」设置，本次没有需要打包的字体（PPT 用到的字体在 UOS 上均已可用或均被跳过）；" +
                                 "如需导出全部字体，请改用「包含全部字体」重新生成。");
                else
                    warnings.Add("没有可打包的字体（字体列表中的名称均为空或为 +mj-lt/+mn-ea 之类的主题引用）。");
            }

            Report(progress, 4, "收集", "需要打包的字体：" + requested.Count + " 个" +
                   (includeAll ? "（包含全部字体）" : "（仅 UOS 缺失字体）") +
                   (skipped.Count > 0 ? "，已跳过 " + skipped.Count + " 个" : ""));

            // ---------- 2. 准备输出目录（致命错误在此抛出） ----------
            string outRoot = string.IsNullOrEmpty(outputDir) ? Environment.CurrentDirectory : outputDir;
            string safeBase = SanitizeBaseName(baseName);
            // 调用方（Engine）有时会自己拼上「字体包」后缀，这里做去重，避免出现「xx字体包字体包」。
            string packageName = safeBase.EndsWith(PackageSuffix, StringComparison.Ordinal)
                ? safeBase
                : safeBase + PackageSuffix;
            string packageDir = Path.Combine(Path.GetFullPath(outRoot), packageName);
            PreparePackageDirectory(packageDir);
            string fontsDir = Path.Combine(packageDir, "fonts");
            Directory.CreateDirectory(fontsDir);
            result.Directory = packageDir;

            // ---------- 3. 建立字体文件索引（注册表 + 字体目录） ----------
            Report(progress, 8, "定位", "正在读取 Windows 字体注册表（HKLM/HKCU）与字体目录…");
            string winFonts = GetWindowsFontsDir();
            string localFonts = GetUserFontsDir();
            FontIndex index = new FontIndex();
            ScanFontRegistry(index, winFonts, localFonts, warnings);
            ScanFontDirectory(winFonts, "系统字体目录(%WINDIR%\\Fonts)", index, warnings);
            if (!string.IsNullOrEmpty(localFonts))
                ScanFontDirectory(localFonts, "用户字体目录(%LOCALAPPDATA%\\Microsoft\\Windows\\Fonts)", index, warnings);

            // ---------- 4. 逐个定位并复制字体文件 ----------
            List<PackedFont> packed = new List<PackedFont>();
            Dictionary<string, PackedFont> bySourcePath = new Dictionary<string, PackedFont>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> usedTargetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            List<string> missing = new List<string>();

            int scale = Math.Max(1, requested.Count);
            for (int i = 0; i < requested.Count; i++)
            {
                string name = requested[i];
                int pct = 12 + (int)(44.0 * i / scale);
                if (pct > 56) pct = 56;
                Report(progress, pct, "定位", "正在定位字体：" + name + "（" + (i + 1) + "/" + requested.Count + "）");

                bool copiedAny = false;
                List<FontFileInfo> found = null;
                try
                {
                    found = index.Locate(name);
                }
                catch (Exception ex)
                {
                    warnings.Add("定位字体 " + name + " 时出错：" + ex.Message);
                }

                if (found == null || found.Count == 0)
                {
                    missing.Add(name);
                    warnings.Add("未在 Windows 上找到字体文件：" + name +
                                 "（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）");
                    continue;
                }

                for (int k = 0; k < found.Count; k++)
                {
                    FontFileInfo info = found[k];
                    PackedFont existing;
                    if (bySourcePath.TryGetValue(info.FullPath, out existing))
                    {
                        AddAliasDisplayNames(existing, name);
                        copiedAny = true;
                        continue;
                    }
                    if (!IsSupportedFontFile(info.FullPath))
                    {
                        warnings.Add("字体文件类型不受支持，已跳过：" + info.FullPath);
                        continue;
                    }

                    string targetName = SanitizeFileName(Path.GetFileName(info.FullPath));
                    if (targetName.Length == 0)
                    {
                        warnings.Add("字体文件名无效，已跳过：" + info.FullPath);
                        continue;
                    }
                    targetName = UniqueTargetName(targetName, usedTargetNames);
                    string targetPath = Path.Combine(fontsDir, targetName);
                    long size;
                    try
                    {
                        size = new FileInfo(info.FullPath).Length;
                        File.Copy(info.FullPath, targetPath, true);
                    }
                    catch (Exception ex)
                    {
                        warnings.Add("复制字体文件失败：" + info.FullPath + " -> " + targetName +
                                     "（" + ex.Message + "）");
                        continue;
                    }

                    usedTargetNames.Add(targetName);
                    PackedFont pf = new PackedFont();
                    pf.FileName = targetName;
                    pf.SourcePath = info.FullPath;
                    pf.Source = info.Source;
                    pf.Size = size;
                    AddAliasDisplayNames(pf, name);
                    packed.Add(pf);
                    bySourcePath[info.FullPath] = pf;
                    copiedAny = true;
                }

                if (!copiedAny)
                {
                    missing.Add(name);
                    warnings.Add("字体 " + name + " 的候选文件都未能复制，已记入缺失列表。");
                }
            }

            if (packed.Count == 0)
            {
                warnings.Add("字体包中没有任何字体文件：请确认这些字体已安装在 Windows 上，" +
                             "或手动把字体文件放入 fonts/ 目录后再用安装脚本安装。");
            }
            Report(progress, 58, "复制", "字体文件复制完成：" + packed.Count + " 个文件，缺失字体 " + missing.Count + " 个");

            // ---------- 5. 生成两张 shell 脚本 ----------
            Report(progress, 62, "模板", "正在读取脚本模板（内嵌资源 assets/install_fonts.sh、assets/check_fonts.sh）…");
            string installTemplate = LoadTemplate("assets.install_fonts.sh", "install_fonts.sh", warnings);
            string checkTemplate = LoadTemplate("assets.check_fonts.sh", "check_fonts.sh", warnings);

            Report(progress, 68, "脚本", "正在生成 install-fonts.sh…");
            string installScript = installTemplate != null
                ? FillTemplate(installTemplate, packed, generated)
                : BuildFallbackInstallScript(packed, generated);
            WriteTextFile(Path.Combine(packageDir, "install-fonts.sh"), installScript);

            Report(progress, 73, "脚本", "正在生成 check-fonts.sh…");
            string checkScript = checkTemplate != null
                ? FillTemplate(checkTemplate, packed, generated)
                : BuildFallbackCheckScript(packed, generated);
            WriteTextFile(Path.Combine(packageDir, "check-fonts.sh"), checkScript);

            // ---------- 6. fonts.conf ----------
            Report(progress, 79, "fontconfig", "正在生成 fonts.conf 字体别名…");
            WriteTextFile(Path.Combine(packageDir, "fonts.conf"), BuildFontsConf(packed, generated));

            // ---------- 7. readme.txt ----------
            Report(progress, 86, "说明", "正在生成 readme.txt（安装/校验/卸载/版权说明）…");
            WriteTextFile(Path.Combine(packageDir, "readme.txt"),
                          BuildReadme(packed, missing, skipped, includeAll, generated, safeBase));

            // ---------- 8. fontpack.manifest.json ----------
            Report(progress, 92, "清单", "正在生成 fontpack.manifest.json…");
            WriteTextFile(Path.Combine(packageDir, "fontpack.manifest.json"),
                          BuildManifest(packed, missing, skipped, includeAll, generated));

            // ---------- 9. 结果 ----------
            for (int i = 0; i < packed.Count; i++)
                result.FontFiles.Add(Path.Combine(fontsDir, packed[i].FileName));
            result.MissingFiles.AddRange(missing);
            result.Skipped.AddRange(skipped);

            Report(progress, 100, "完成", "字体包已生成：" + packageDir +
                   "（字体文件 " + packed.Count + " 个，缺失字体 " + missing.Count + " 个）");
            return result;
        }

        // ------------------------------------------------------------------
        //  进度 / 输出目录
        // ------------------------------------------------------------------

        private static void Report(Action<ProgressInfo> progress, int percent, string stage, string message)
        {
            if (progress == null) return;
            try
            {
                progress(new ProgressInfo(percent, stage, message));
            }
            catch
            {
                // 进度回调由调用方（GUI）提供，回调自身异常不影响打包。
            }
        }

        private static void PreparePackageDirectory(string packageDir)
        {
            if (Directory.Exists(packageDir))
            {
                bool ours = File.Exists(Path.Combine(packageDir, "fontpack.manifest.json")) ||
                            File.Exists(Path.Combine(packageDir, "install-fonts.sh"));
                if (!ours)
                    throw new IOException("输出目录已存在且不是 PPTUOS 生成的字体包目录，为避免误删已停止：" + packageDir);
                Directory.Delete(packageDir, true);
            }
            Directory.CreateDirectory(packageDir);
        }

        private static string SanitizeBaseName(string baseName)
        {
            string source = string.IsNullOrEmpty(baseName) ? "" : baseName.Trim();
            if (source.Length == 0) source = "PPTUOS";
            char[] invalid = Path.GetInvalidFileNameChars();
            StringBuilder sb = new StringBuilder(source.Length);
            for (int i = 0; i < source.Length; i++)
            {
                char ch = source[i];
                bool bad = ch < 32;
                if (!bad)
                {
                    for (int j = 0; j < invalid.Length; j++)
                        if (ch == invalid[j]) { bad = true; break; }
                }
                sb.Append(bad ? '_' : ch);
            }
            string s = sb.ToString().Trim().TrimEnd('.');
            return s.Length == 0 ? "PPTUOS" : s;
        }

        private static string SanitizeFileName(string fileName)
        {
            if (string.IsNullOrEmpty(fileName)) return "";
            StringBuilder sb = new StringBuilder(fileName.Length);
            for (int i = 0; i < fileName.Length; i++)
            {
                char ch = fileName[i];
                if (ch < 32 || ch == '\u007F' || ch == '"' || ch == '\'' || ch == '`' || ch == '$' ||
                    ch == '\\' || ch == '/' || ch == ':' || ch == '*' || ch == '?' || ch == '|' ||
                    ch == '<' || ch == '>')
                    sb.Append('_');
                else
                    sb.Append(ch);
            }
            return sb.ToString().Trim().TrimEnd('.');
        }

        private static string UniqueTargetName(string fileName, HashSet<string> used)
        {
            if (!used.Contains(fileName)) return fileName;
            string baseName = Path.GetFileNameWithoutExtension(fileName);
            string ext = Path.GetExtension(fileName);
            for (int i = 2; i < 10000; i++)
            {
                string candidate = baseName + "_" + i.ToString(CultureInfo.InvariantCulture) + ext;
                if (!used.Contains(candidate)) return candidate;
            }
            return baseName + "_" + Guid.NewGuid().ToString("N").Substring(0, 8) + ext;
        }

        // ------------------------------------------------------------------
        //  Windows 字体定位
        // ------------------------------------------------------------------

        private static string GetWindowsFontsDir()
        {
            string windows = "";
            try { windows = Environment.GetFolderPath(Environment.SpecialFolder.Windows); }
            catch { }
            if (string.IsNullOrEmpty(windows))
            {
                try { windows = Environment.GetEnvironmentVariable("SystemRoot"); }
                catch { }
            }
            if (string.IsNullOrEmpty(windows)) windows = "C:\\Windows";
            return Path.Combine(windows, "Fonts");
        }

        private static string GetUserFontsDir()
        {
            try
            {
                string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                if (!string.IsNullOrEmpty(local)) return Path.Combine(local, "Microsoft", "Windows", "Fonts");
            }
            catch { }
            return "";
        }

        private static void ScanFontRegistry(FontIndex index, string winFonts, string localFonts, List<string> warnings)
        {
            List<string> errors = new List<string>();
            bool anySuccess = false;
            ScanFontRegistryHive(RegistryHive.LocalMachine, "HKLM", winFonts, localFonts, index, errors, ref anySuccess);
            ScanFontRegistryHive(RegistryHive.CurrentUser, "HKCU", winFonts, localFonts, index, errors, ref anySuccess);

            if (!anySuccess)
            {
                for (int i = 0; i < errors.Count; i++) warnings.Add(errors[i]);
                warnings.Add("无法读取 Windows 字体注册表（HKLM/HKCU），将只依赖字体目录扫描，可能定位不到部分字体文件。");
            }
            else if (errors.Count > 0)
            {
                // 单个注册表视图读取失败不影响整体，提示一下即可。
                for (int i = 0; i < errors.Count; i++) warnings.Add(errors[i]);
            }
        }

        private static void ScanFontRegistryHive(RegistryHive hive, string label, string winFonts, string localFonts,
                                                 FontIndex index, List<string> errors, ref bool anySuccess)
        {
            const string subKey = @"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts";
            RegistryView[] views = new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 };
            bool hiveSuccess = false;

            for (int v = 0; v < views.Length; v++)
            {
                RegistryKey baseKey = null;
                RegistryKey key = null;
                try
                {
                    baseKey = RegistryKey.OpenBaseKey(hive, views[v]);
                    key = baseKey.OpenSubKey(subKey);
                    if (key == null) continue;

                    string[] valueNames = key.GetValueNames();
                    for (int i = 0; i < valueNames.Length; i++)
                    {
                        string valueName = valueNames[i];
                        string raw = null;
                        try { raw = key.GetValue(valueName) as string; }
                        catch { }
                        if (string.IsNullOrEmpty(raw)) continue;

                        string fullPath = ResolveFontFilePath(raw, winFonts, localFonts);
                        if (fullPath == null) continue;

                        FontFileInfo info = new FontFileInfo();
                        info.FullPath = fullPath;
                        info.Source = "注册表(" + label + (views[v] == RegistryView.Registry64 ? " 64位)" : " 32位)");

                        List<string> displayNames = SplitRegistryFontNames(valueName);
                        for (int d = 0; d < displayNames.Count; d++)
                            index.AddFontName(displayNames[d], info);
                    }
                    hiveSuccess = true;
                    anySuccess = true;
                }
                catch (Exception ex)
                {
                    errors.Add("读取字体注册表失败（" + label + "）：" + ex.Message);
                }
                finally
                {
                    if (key != null) { try { key.Close(); } catch { } }
                    if (baseKey != null) { try { baseKey.Close(); } catch { } }
                }
            }

            if (!hiveSuccess)
                errors.Add("未读取到字体注册表项 " + label + "\\" + subKey + "（可能被系统策略/权限限制）。");
        }

        private static string ResolveFontFilePath(string raw, string winFonts, string localFonts)
        {
            string path = (raw == null ? "" : raw).Trim().Trim('"').Trim();
            if (path.Length == 0) return null;

            List<string> candidates = new List<string>();
            if (Path.IsPathRooted(path))
            {
                candidates.Add(path);
            }
            else
            {
                if (!string.IsNullOrEmpty(winFonts)) candidates.Add(Path.Combine(winFonts, path));
                if (!string.IsNullOrEmpty(localFonts)) candidates.Add(Path.Combine(localFonts, path));
                string fileName = Path.GetFileName(path);
                if (!string.Equals(fileName, path, StringComparison.OrdinalIgnoreCase))
                {
                    if (!string.IsNullOrEmpty(winFonts)) candidates.Add(Path.Combine(winFonts, fileName));
                    if (!string.IsNullOrEmpty(localFonts)) candidates.Add(Path.Combine(localFonts, fileName));
                }
            }

            for (int i = 0; i < candidates.Count; i++)
            {
                try
                {
                    if (File.Exists(candidates[i])) return Path.GetFullPath(candidates[i]);
                }
                catch { }
            }
            return null;
        }

        private static List<string> SplitRegistryFontNames(string valueName)
        {
            List<string> list = new List<string>();
            string s = (valueName == null ? "" : valueName).Trim();
            int paren = s.LastIndexOf(" (", StringComparison.Ordinal);
            if (paren > 0 && s.EndsWith(")", StringComparison.Ordinal)) s = s.Substring(0, paren).Trim();
            string[] parts = s.Split('&');
            for (int i = 0; i < parts.Length; i++)
            {
                string n = parts[i].Trim();
                if (n.Length > 0) list.Add(n);
            }
            return list;
        }

        private static void ScanFontDirectory(string dir, string source, FontIndex index, List<string> warnings)
        {
            if (string.IsNullOrEmpty(dir)) return;
            try
            {
                if (!Directory.Exists(dir)) return;
                string[] files = Directory.GetFiles(dir);
                for (int i = 0; i < files.Length; i++)
                {
                    string file = files[i];
                    if (!IsSupportedFontFile(file)) continue;
                    FontFileInfo info = new FontFileInfo();
                    info.FullPath = file;
                    info.Source = source;
                    index.AddFileBase(Path.GetFileNameWithoutExtension(file), info);
                }
            }
            catch (Exception ex)
            {
                warnings.Add("扫描字体目录失败：" + dir + "（" + ex.Message + "）");
            }
        }

        private static bool IsSupportedFontFile(string path)
        {
            if (string.IsNullOrEmpty(path)) return false;
            string ext;
            try { ext = Path.GetExtension(path); }
            catch { return false; }
            if (string.IsNullOrEmpty(ext)) return false;
            ext = ext.ToLowerInvariant();
            for (int i = 0; i < SupportedExtensions.Length; i++)
                if (ext == SupportedExtensions[i]) return true;
            return false;
        }

        // ------------------------------------------------------------------
        //  名称归一化 / 别名匹配
        // ------------------------------------------------------------------

        private static string Norm(string value)
        {
            if (string.IsNullOrEmpty(value)) return "";
            StringBuilder sb = new StringBuilder(value.Length);
            string s = value.Trim();
            for (int i = 0; i < s.Length; i++)
            {
                char ch = s[i];
                if (char.IsLetterOrDigit(ch)) sb.Append(char.ToLowerInvariant(ch));
            }
            return sb.ToString();
        }

        private static bool IsThemeReference(string name)
        {
            return name.Length > 0 && name[0] == '+';
        }

        private static List<string> AliasVariants(string name)
        {
            List<string> list = new List<string>();
            string trimmed = (name == null ? "" : name).Trim();
            if (trimmed.Length == 0) return list;
            AddUniqueString(list, trimmed);
            for (int i = 0; i < AliasPairs.GetLength(0); i++)
            {
                string en = AliasPairs[i, 0];
                string zh = AliasPairs[i, 1];
                TryReplaceAlias(list, trimmed, en, zh);
                TryReplaceAlias(list, trimmed, zh, en);
            }
            return list;
        }

        private static void TryReplaceAlias(List<string> list, string source, string from, string to)
        {
            if (string.IsNullOrEmpty(from) || string.IsNullOrEmpty(to)) return;
            int index = source.IndexOf(from, StringComparison.OrdinalIgnoreCase);
            if (index < 0) return;
            string replaced = (source.Substring(0, index) + to + source.Substring(index + from.Length)).Trim();
            AddUniqueString(list, replaced);
        }

        private static void AddUniqueString(List<string> list, string value)
        {
            if (string.IsNullOrEmpty(value)) return;
            string v = value.Trim();
            if (v.Length == 0) return;
            for (int i = 0; i < list.Count; i++)
                if (string.Equals(list[i], v, StringComparison.OrdinalIgnoreCase)) return;
            list.Add(v);
        }

        private static string StripStyleSuffix(string normalized)
        {
            if (string.IsNullOrEmpty(normalized)) return "";
            for (int i = 0; i < StyleSuffixes.Length; i++)
            {
                string suffix = StyleSuffixes[i];
                if (normalized.Length > suffix.Length &&
                    normalized.EndsWith(suffix, StringComparison.Ordinal))
                    return normalized.Substring(0, normalized.Length - suffix.Length);
            }
            return normalized;
        }

        private static bool IsFuzzyFileNameMatch(string requested, string fileBase)
        {
            if (requested.Length < 2 || fileBase.Length < 2) return false;
            if (string.Equals(requested, fileBase, StringComparison.Ordinal)) return true;
            if (fileBase.Length >= 3 && requested.StartsWith(fileBase, StringComparison.Ordinal)) return true;
            if (requested.Length >= 3 && fileBase.StartsWith(requested, StringComparison.Ordinal)) return true;
            return false;
        }

        private static bool IsKnownFontName(string name)
        {
            string n = Norm(name);
            if (n.Length == 0) return false;
            for (int i = 0; i < AliasPairs.GetLength(0); i++)
            {
                if (Norm(AliasPairs[i, 0]) == n) return true;
                if (Norm(AliasPairs[i, 1]) == n) return true;
            }
            for (int i = 0; i < CommonWindowsFonts.Length; i++)
                if (Norm(CommonWindowsFonts[i]) == n) return true;
            return false;
        }

        private static void AddAliasDisplayNames(PackedFont packedFont, string requestedName)
        {
            packedFont.AddDisplayName(requestedName);
            List<string> variants = AliasVariants(requestedName);
            for (int i = 0; i < variants.Count; i++)
                if (IsKnownFontName(variants[i])) packedFont.AddDisplayName(variants[i]);
        }

        private static string SanitizeDisplayName(string name)
        {
            if (string.IsNullOrEmpty(name)) return "";
            StringBuilder sb = new StringBuilder(name.Length);
            for (int i = 0; i < name.Length; i++)
            {
                char ch = name[i];
                sb.Append(ch < 32 || ch == '\u007F' ? ' ' : ch);
            }
            return sb.ToString().Trim();
        }

        // ------------------------------------------------------------------
        //  模板读取 / 占位符替换
        // ------------------------------------------------------------------

        private static string LoadTemplate(string resourceSuffix, string simpleName, List<string> warnings)
        {
            // ① 内嵌资源（名字可能带项目根命名空间前缀，做后缀匹配）
            try
            {
                Assembly assembly = Assembly.GetExecutingAssembly();
                string[] resources = assembly.GetManifestResourceNames();
                for (int i = 0; i < resources.Length; i++)
                {
                    string res = resources[i];
                    bool match = res.Equals(resourceSuffix, StringComparison.OrdinalIgnoreCase) ||
                                 res.EndsWith("." + resourceSuffix, StringComparison.OrdinalIgnoreCase) ||
                                 res.EndsWith(resourceSuffix, StringComparison.OrdinalIgnoreCase);
                    if (!match) continue;
                    using (Stream stream = assembly.GetManifestResourceStream(res))
                    {
                        if (stream == null) continue;
                        using (StreamReader reader = new StreamReader(stream, Encoding.UTF8, true))
                            return NormalizeNewlines(reader.ReadToEnd());
                    }
                }
            }
            catch (Exception ex)
            {
                warnings.Add("读取内嵌脚本模板失败（" + simpleName + "）：" + ex.Message);
            }

            // ② exe 同级 / 上一级 / 上两级 assets 目录（独立 harness 构建时使用）
            string baseDir = null;
            try { baseDir = AppDomain.CurrentDomain.BaseDirectory; }
            catch { }
            if (!string.IsNullOrEmpty(baseDir))
            {
                string[] candidates = new string[]
                {
                    Path.Combine(baseDir, "assets", simpleName),
                    Path.Combine(baseDir, "..", "assets", simpleName),
                    Path.Combine(baseDir, "..", "..", "assets", simpleName)
                };
                for (int i = 0; i < candidates.Length; i++)
                {
                    string candidate = candidates[i];
                    try
                    {
                        if (!File.Exists(candidate)) continue;
                        string text = File.ReadAllText(candidate, Encoding.UTF8);
                        warnings.Add("未找到内嵌脚本模板 " + resourceSuffix + "，已使用外部模板：" +
                                     Path.GetFullPath(candidate));
                        return NormalizeNewlines(text);
                    }
                    catch (Exception ex)
                    {
                        warnings.Add("读取外部脚本模板失败：" + candidate + "（" + ex.Message + "）");
                    }
                }
            }

            warnings.Add("未找到脚本模板 " + resourceSuffix + "（内嵌资源与 assets 目录均不存在），" +
                         "已在输出目录写入最简 fallback 脚本；安装功能仍可使用，但缺少详细提示与校验信息。" +
                         "请检查构建脚本是否把 assets/*.sh 作为资源嵌入。");
            return null;
        }

        private static string FillTemplate(string template, List<PackedFont> packed, string generated)
        {
            string text = template == null ? "" : template;
            text = text.Replace("@@FONT_FILES@@", BuildFontFileBlock(packed));
            text = text.Replace("@@FONT_COUNT@@", packed.Count.ToString(CultureInfo.InvariantCulture));
            text = text.Replace("@@GENERATED@@", generated);
            text = text.Replace("@@FONT_NAMES@@", BuildFontNameBlock(packed));
            return NormalizeNewlines(text);
        }

        private static string BuildFontFileBlock(List<PackedFont> packed)
        {
            if (packed.Count == 0) return "  # 本包未包含字体文件（生成时未在 Windows 上定位到字体）";
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < packed.Count; i++)
                sb.Append("  ").Append(ShellQuotedFontPath(packed[i].FileName)).Append('\n');
            return sb.ToString().TrimEnd('\n');
        }

        private static string BuildFontNameBlock(List<PackedFont> packed)
        {
            if (packed.Count == 0) return "  # 本包未包含字体文件（生成时未在 Windows 上定位到字体）";
            StringBuilder sb = new StringBuilder();
            List<string> names = new List<string>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < packed.Count; i++)
            {
                PackedFont pf = packed[i];
                for (int j = 0; j < pf.DisplayNames.Count; j++)
                    if (seen.Add(pf.DisplayNames[j])) names.Add(pf.DisplayNames[j]);
            }
            for (int i = 0; i < names.Count; i++)
                sb.Append("  ").Append(ShellQuoteToken(names[i])).Append('\n');
            return sb.ToString().TrimEnd('\n');
        }

        private static string ShellQuotedFontPath(string fileName)
        {
            string name = fileName == null ? "" : fileName;
            if (IsShellSafeToken(name)) return "$DIR/fonts/" + name;
            return "\"$DIR/fonts/" + EscapeForDoubleQuotes(name) + "\"";
        }

        private static string ShellQuoteToken(string value)
        {
            string s = value == null ? "" : value;
            if (IsShellSafeToken(s)) return s;
            return "\"" + EscapeForDoubleQuotes(s) + "\"";
        }

        private static bool IsShellSafeToken(string value)
        {
            if (string.IsNullOrEmpty(value)) return false;
            for (int i = 0; i < value.Length; i++)
            {
                char ch = value[i];
                if (!(char.IsLetterOrDigit(ch) || ch == '_' || ch == '-' || ch == '.' || ch == '+')) return false;
            }
            return true;
        }

        private static string EscapeForDoubleQuotes(string value)
        {
            StringBuilder sb = new StringBuilder(value.Length + 8);
            for (int i = 0; i < value.Length; i++)
            {
                char ch = value[i];
                if (ch == '\\' || ch == '"' || ch == '$' || ch == '`') sb.Append('\\');
                sb.Append(ch);
            }
            return sb.ToString();
        }

        // ------------------------------------------------------------------
        //  fallback 脚本（模板缺失时保证不崩溃）
        // ------------------------------------------------------------------

        private static string BuildFallbackInstallScript(List<PackedFont> packed, string generated)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("#!/bin/bash\n");
            sb.Append("# PPTUOS 字体随行包 —— 最简安装脚本（程序未找到脚本模板，自动生成）\n");
            sb.Append("# 生成时间：").Append(generated).Append('\n');
            sb.Append("DIR=\"$(cd \"$(dirname \"${BASH_SOURCE[0]:-$0}\")\" && pwd)\"\n");
            sb.Append("TARGET=\"${XDG_DATA_HOME:-$HOME/.local/share}/fonts/pptuos\"\n");
            sb.Append("mkdir -p \"$TARGET\" || { echo \"无法创建目录：$TARGET\"; exit 3; }\n");
            if (packed.Count == 0)
            {
                sb.Append("echo \"本包不包含字体文件，请手动把字体放入 fonts/ 后执行本脚本。\"\n");
            }
            else
            {
                sb.Append("for f in \\\n");
                for (int i = 0; i < packed.Count; i++)
                    sb.Append("  ").Append(ShellQuotedFontPath(packed[i].FileName)).Append(" \\\n");
                sb.Append("  ; do\n");
                sb.Append("  [ -f \"$f\" ] || { echo \"[跳过] 文件不存在：$f\"; continue; }\n");
                sb.Append("  cp -f \"$f\" \"$TARGET/\" || echo \"[失败] 复制失败：$f\"\n");
                sb.Append("  chmod 644 \"$TARGET/$(basename \"$f\")\" 2>/dev/null || true\n");
                sb.Append("done\n");
            }
            sb.Append("if command -v fc-cache >/dev/null 2>&1; then fc-cache -f \"$TARGET\" || true;");
            sb.Append(" else echo \"提示：未找到 fc-cache，请安装 fontconfig 或注销重登。\"; fi\n");
            sb.Append("echo \"安装完成。可运行 bash check-fonts.sh 校验，或 fc-list | grep -i '字体名'。\"\n");
            return sb.ToString();
        }

        private static string BuildFallbackCheckScript(List<PackedFont> packed, string generated)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("#!/bin/bash\n");
            sb.Append("# PPTUOS 字体随行包 —— 最简检查脚本（程序未找到脚本模板，自动生成）\n");
            sb.Append("# 生成时间：").Append(generated).Append('\n');
            sb.Append("if command -v fc-list >/dev/null 2>&1; then\n");
            sb.Append("  fc-list : family 2>/dev/null | tr ',' '\\n' | sed 's/^[[:space:]]*//; s/[[:space:]]*$//' | sort -u\n");
            sb.Append("else\n");
            sb.Append("  echo \"未找到 fc-list（fontconfig 未安装），以下为字体文件名：\"\n");
            sb.Append("  ls \"$HOME/.fonts\" /usr/share/fonts 2>/dev/null || true\n");
            sb.Append("fi\n");
            sb.Append("echo \"\"\n");
            sb.Append("echo \"本包提供的字体：\"\n");
            if (packed.Count == 0)
            {
                sb.Append("echo \"  （本包没有字体文件）\"\n");
            }
            else
            {
                for (int i = 0; i < packed.Count; i++)
                {
                    string display = packed[i].PrimaryName == null ? packed[i].FileName : packed[i].PrimaryName;
                    sb.Append("echo \"  ").Append(EscapeForDoubleQuotes(display)).Append("\"\n");
                }
            }
            sb.Append("exit 0\n");
            return sb.ToString();
        }

        // ------------------------------------------------------------------
        //  fonts.conf
        // ------------------------------------------------------------------

        private static string BuildFontsConf(List<PackedFont> packed, string generated)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n");
            sb.Append("<!DOCTYPE fontconfig SYSTEM \"fonts.dtd\">\n");
            sb.Append("<!-- 由 PPTUOS 字体随行包自动生成，生成时间：").Append(XmlEscape(generated)).Append(" -->\n");
            sb.Append("<!-- 作用：把常见 Windows 字体名 alias 到本包内实际提供的字体，作为字体替换的兜底。 -->\n");
            sb.Append("<!-- 可选安装：cp fonts.conf ~/.config/fontconfig/fonts.conf（先备份原文件）后执行 fc-cache -f -->\n");
            sb.Append("<fontconfig>\n");
            sb.Append("  <!-- 优先扫描本包的用户级安装目录 -->\n");
            sb.Append("  <dir>~/.local/share/fonts/pptuos</dir>\n");
            sb.Append("\n");

            if (packed.Count == 0)
            {
                sb.Append("  <!-- 本包未包含任何字体文件，未生成 alias。 -->\n");
            }
            else
            {
                HashSet<string> provided = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < packed.Count; i++)
                    for (int j = 0; j < packed[i].DisplayNames.Count; j++)
                        provided.Add(Norm(packed[i].DisplayNames[j]));

                sb.Append("  <!-- 本包已包含的字体：把各个名称都指向实际安装的字体家族 -->\n");
                for (int i = 0; i < packed.Count; i++)
                {
                    PackedFont pf = packed[i];
                    string target = CanonicalFamily(pf);
                    for (int j = 0; j < pf.DisplayNames.Count; j++)
                    {
                        string display = pf.DisplayNames[j];
                        if (Norm(display) == Norm(target)) continue;
                        sb.Append("  <alias>\n");
                        sb.Append("    <family>").Append(XmlEscape(display)).Append("</family>\n");
                        sb.Append("    <prefer>\n      <family>").Append(XmlEscape(target)).Append("</family>\n    </prefer>\n");
                        sb.Append("  </alias>\n");
                    }
                }

                sb.Append("\n  <!-- 常见 Windows 字体：本包未包含时，兜底到本包内相近的字体 -->\n");
                for (int i = 0; i < CommonWindowsFonts.Length; i++)
                {
                    string common = CommonWindowsFonts[i];
                    if (provided.Contains(Norm(common))) continue;
                    string fallback = PickFallbackFont(packed, common);
                    if (fallback == null) continue;
                    sb.Append("  <alias>\n");
                    sb.Append("    <family>").Append(XmlEscape(common)).Append("</family>\n");
                    sb.Append("    <prefer>\n      <family>").Append(XmlEscape(fallback)).Append("</family>\n    </prefer>\n");
                    sb.Append("  </alias>\n");
                }
            }

            sb.Append("</fontconfig>\n");
            return sb.ToString();
        }

        private static string CanonicalFamily(PackedFont pf)
        {
            for (int i = 0; i < pf.DisplayNames.Count; i++)
                if (!ContainsCjk(pf.DisplayNames[i])) return pf.DisplayNames[i];
            if (pf.DisplayNames.Count > 0) return pf.DisplayNames[0];
            return pf.FileName == null ? "" : pf.FileName;
        }

        private static string PickFallbackFont(List<PackedFont> packed, string commonName)
        {
            bool wantCjk = IsCjkFamilyName(commonName);
            for (int pass = 0; pass < 2; pass++)
            {
                for (int i = 0; i < packed.Count; i++)
                {
                    bool cjk = false;
                    for (int j = 0; j < packed[i].DisplayNames.Count; j++)
                        if (ContainsCjk(packed[i].DisplayNames[j])) { cjk = true; break; }
                    if (pass == 0 && cjk != wantCjk) continue;
                    return CanonicalFamily(packed[i]);
                }
            }
            return packed.Count > 0 ? CanonicalFamily(packed[0]) : null;
        }

        /// <summary>
        /// 判断某个字体名是否属于「中文字体家族」：名字本身含 CJK 字符，
        /// 或命中了 AliasPairs 对照表里的中英文名（SimHei / NSimSun / DengXian 等英文名也是中文字体）。
        /// 用于 fonts.conf 兜底 alias 时优先挑选中文字体，避免把黑体/新宋体 alias 到 Calibri 这类拉丁字体。
        /// </summary>
        private static bool IsCjkFamilyName(string name)
        {
            if (ContainsCjk(name)) return true;
            string n = Norm(name);
            for (int i = 0; i < AliasPairs.GetLength(0); i++)
            {
                if (Norm(AliasPairs[i, 0]) == n) return true;
                if (Norm(AliasPairs[i, 1]) == n) return true;
            }
            return false;
        }

        private static bool ContainsCjk(string value)
        {
            if (string.IsNullOrEmpty(value)) return false;
            for (int i = 0; i < value.Length; i++)
            {
                char ch = value[i];
                if ((ch >= 0x2E80 && ch <= 0x9FFF) || (ch >= 0xF900 && ch <= 0xFAFF) || (ch >= 0xFF00 && ch <= 0xFFEF))
                    return true;
            }
            return false;
        }

        private static string XmlEscape(string value)
        {
            if (string.IsNullOrEmpty(value)) return "";
            StringBuilder sb = new StringBuilder(value.Length + 8);
            for (int i = 0; i < value.Length; i++)
            {
                char ch = value[i];
                switch (ch)
                {
                    case '&': sb.Append("&amp;"); break;
                    case '<': sb.Append("&lt;"); break;
                    case '>': sb.Append("&gt;"); break;
                    case '"': sb.Append("&quot;"); break;
                    case '\'': sb.Append("&apos;"); break;
                    default: sb.Append(ch); break;
                }
            }
            return sb.ToString();
        }

        // ------------------------------------------------------------------
        //  readme.txt
        // ------------------------------------------------------------------

        private static string BuildReadme(List<PackedFont> packed, List<string> missing, List<string> skipped,
                                          bool includeAll, string generated, string baseName)
        {
            long totalBytes = 0;
            for (int i = 0; i < packed.Count; i++) totalBytes += packed[i].Size;

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("PPTUOS 字体随行包 —— " + baseName);
            sb.AppendLine("================================================================================");
            sb.AppendLine("生成时间：" + generated);
            sb.AppendLine("生成工具：PPTUOS（字体随行包 / FontPack）");
            sb.AppendLine("包含模式：" + (includeAll ? "包含全部字体" : "仅包含 UOS 上缺失的字体"));
            sb.AppendLine("字体文件：" + packed.Count + " 个（共 " + FormatSize(totalBytes) + "）");
            sb.AppendLine();
            sb.AppendLine("【目录内容】");
            sb.AppendLine("  fonts/                 字体文件（.ttf/.ttc/.otf，.ttc 不拆分，保留原文件名）");
            sb.AppendLine("  install-fonts.sh       一键安装脚本（安装到当前用户字体目录并刷新字体缓存）");
            sb.AppendLine("  check-fonts.sh         本机字体检查脚本（列出已安装字体 + 本包字体对照）");
            sb.AppendLine("  fonts.conf             fontconfig 字体别名配置（可选，用于字体替换兜底）");
            sb.AppendLine("  fontpack.manifest.json 本包清单（字体名/文件/大小/来源）");
            sb.AppendLine("  readme.txt             本说明文件");
            sb.AppendLine();
            sb.AppendLine("【一、在统信 UOS / deepin 上安装字体】");
            sb.AppendLine("  1. 把整个目录（" + baseName + PackageSuffix + "）复制到 UOS，U 盘 / 共享目录均可。");
            sb.AppendLine("  2. 打开终端，进入本目录：");
            sb.AppendLine("       cd \"路径/" + baseName + PackageSuffix + "\"");
            sb.AppendLine("  3. 执行安装脚本：");
            sb.AppendLine("       bash install-fonts.sh");
            sb.AppendLine("     * 无需 root 权限，字体安装到当前用户的 ~/.local/share/fonts/pptuos/；");
            sb.AppendLine("     * 脚本会自动执行 fc-cache -f 刷新字体缓存；");
            sb.AppendLine("     * 若提示权限不足，可先执行：chmod +x install-fonts.sh check-fonts.sh");
            sb.AppendLine("  4. 重新打开 WPS Office / LibreOffice，再打开原 PPT 查看效果。");
            sb.AppendLine();
            sb.AppendLine("【二、校验是否安装成功】");
            sb.AppendLine("       bash check-fonts.sh");
            sb.AppendLine("  脚本会输出两部分：");
            sb.AppendLine("    【一】本机已安装字体家族（每行一个，可作为 UOS 字体清单导入 PPTUOS）；");
            sb.AppendLine("    【二】本包提供的字体是否已安装（[已安装]/[缺失]，并统计缺失数量）。");
            sb.AppendLine("  也可以手动查询：fc-list | grep -i \"微软雅黑\"");
            sb.AppendLine();
            sb.AppendLine("【三、卸载】");
            sb.AppendLine("       bash install-fonts.sh --uninstall");
            sb.AppendLine("  卸载后建议注销并重新登录，让各程序重新扫描字体。");
            sb.AppendLine();
            sb.AppendLine("【四、fonts.conf（可选）】");
            sb.AppendLine("  仅在安装字体后仍出现字体替换 / 别名异常时使用：");
            sb.AppendLine("       cp fonts.conf ~/.config/fontconfig/fonts.conf   # 先备份原文件（如果存在）");
            sb.AppendLine("       fc-cache -f");
            sb.AppendLine("  本包字体已正常安装时，通常不需要这一步。");
            sb.AppendLine();
            sb.AppendLine("【五、本包字体清单】");
            if (packed.Count == 0)
            {
                sb.AppendLine("  （本包不含字体文件）");
            }
            else
            {
                for (int i = 0; i < packed.Count; i++)
                {
                    PackedFont pf = packed[i];
                    sb.AppendLine("  " + (i + 1).ToString(CultureInfo.InvariantCulture) + ". " +
                                  (pf.PrimaryName == null ? "" : pf.PrimaryName) +
                                  " -> fonts/" + pf.FileName + "（" + FormatSize(pf.Size) + "，来源：" +
                                  (pf.Source == null ? "" : pf.Source) + "）");
                }
            }
            sb.AppendLine();
            if (missing.Count > 0)
            {
                sb.AppendLine("【六、未找到的字体（需要你自行补齐）】");
                for (int i = 0; i < missing.Count; i++) sb.AppendLine("  - " + missing[i]);
                sb.AppendLine("  处理办法：在 Windows 上安装这些字体后重新生成字体包；");
                sb.AppendLine("  或手动把对应的 .ttf/.ttc 文件放入 fonts/ 目录，再执行 install-fonts.sh。");
                sb.AppendLine();
            }
            if (skipped.Count > 0)
            {
                sb.AppendLine("【七、生成时跳过的字体】");
                for (int i = 0; i < skipped.Count; i++) sb.AppendLine("  - " + skipped[i]);
                sb.AppendLine("  说明：这些字体在 UOS 上已可用（或属于 +mj-lt/+mn-ea 等主题引用），");
                sb.AppendLine("        按「仅缺失字体」模式跳过了它们。");
                sb.AppendLine();
            }
            sb.AppendLine("【字体版权重要提示】");
            sb.AppendLine("  微软雅黑、宋体、黑体、楷体、仿宋、等线等字体，以及方正、华文等系列字体，");
            sb.AppendLine("  版权归 Microsoft、中易、方正等原厂商所有。");
            sb.AppendLine("  本字体包仅供你在拥有合法授权的本机 / 本单位内部临时使用；");
            sb.AppendLine("  请勿公开传播、二次分发、上传网络或用于商业发布。");
            sb.AppendLine("  如需对外发布文档或商用，请自行向字体厂商取得授权；");
            sb.AppendLine("  或改用 UOS 自带开源字体（思源黑体 / 思源宋体 / 文泉驿等）。");
            sb.AppendLine();
            sb.AppendLine("================================================================================");
            sb.AppendLine("PPTUOS 提示：若在 UOS 上仍出现行距/字体替换问题，可改用「字体映射」或「排版固化」模式。");
            return sb.ToString();
        }

        private static string FormatSize(long bytes)
        {
            if (bytes < 1024) return bytes.ToString(CultureInfo.InvariantCulture) + " B";
            if (bytes < 1024L * 1024L) return (bytes / 1024.0).ToString("F1", CultureInfo.InvariantCulture) + " KB";
            if (bytes < 1024L * 1024L * 1024L)
                return (bytes / 1024.0 / 1024.0).ToString("F1", CultureInfo.InvariantCulture) + " MB";
            return (bytes / 1024.0 / 1024.0 / 1024.0).ToString("F2", CultureInfo.InvariantCulture) + " GB";
        }

        // ------------------------------------------------------------------
        //  fontpack.manifest.json
        // ------------------------------------------------------------------

        private static string BuildManifest(List<PackedFont> packed, List<string> missing, List<string> skipped,
                                            bool includeAll, string generated)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("{\n");
            sb.Append("  \"generatedAt\": \"").Append(JsonEscape(generated)).Append("\",\n");
            sb.Append("  \"includeAll\": ").Append(includeAll ? "true" : "false").Append(",\n");
            sb.Append("  \"generator\": \"PPTUOS\",\n");
            sb.Append("  \"fonts\": [");
            if (packed.Count > 0) sb.Append('\n');
            for (int i = 0; i < packed.Count; i++)
            {
                PackedFont pf = packed[i];
                sb.Append("    {\n");
                sb.Append("      \"name\": \"").Append(JsonEscape(pf.PrimaryName == null ? "" : pf.PrimaryName)).Append("\",\n");
                sb.Append("      \"file\": \"").Append(JsonEscape("fonts/" + pf.FileName)).Append("\",\n");
                sb.Append("      \"size\": ").Append(pf.Size.ToString(CultureInfo.InvariantCulture)).Append(",\n");
                sb.Append("      \"source\": \"").Append(JsonEscape(pf.Source == null ? "" : pf.Source)).Append("\"\n");
                sb.Append("    }").Append(i + 1 < packed.Count ? "," : "").Append('\n');
            }
            if (packed.Count > 0) sb.Append("  ");
            sb.Append("],\n");

            sb.Append("  \"missing\": ");
            AppendJsonStringArray(sb, missing);
            sb.Append(",\n");
            sb.Append("  \"skipped\": ");
            AppendJsonStringArray(sb, skipped);
            sb.Append('\n');
            sb.Append("}\n");
            return sb.ToString();
        }

        private static void AppendJsonStringArray(StringBuilder sb, List<string> values)
        {
            sb.Append('[');
            if (values != null && values.Count > 0)
            {
                sb.Append('\n');
                for (int i = 0; i < values.Count; i++)
                {
                    sb.Append("    \"").Append(JsonEscape(values[i])).Append('"');
                    if (i + 1 < values.Count) sb.Append(',');
                    sb.Append('\n');
                }
                sb.Append("  ");
            }
            sb.Append(']');
        }

        private static string JsonEscape(string value)
        {
            if (string.IsNullOrEmpty(value)) return "";
            StringBuilder sb = new StringBuilder(value.Length + 8);
            for (int i = 0; i < value.Length; i++)
            {
                char ch = value[i];
                switch (ch)
                {
                    case '\\': sb.Append("\\\\"); break;
                    case '"': sb.Append("\\\""); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    case '\b': sb.Append("\\b"); break;
                    case '\f': sb.Append("\\f"); break;
                    default:
                        if (ch < 0x20)
                            sb.Append("\\u").Append(((int)ch).ToString("x4", CultureInfo.InvariantCulture));
                        else
                            sb.Append(ch);
                        break;
                }
            }
            return sb.ToString();
        }

        // ------------------------------------------------------------------
        //  文件输出
        // ------------------------------------------------------------------

        private static void WriteTextFile(string path, string content)
        {
            string text = NormalizeNewlines(content);
            UTF8Encoding encoding = new UTF8Encoding(false);
            File.WriteAllText(path, text, encoding);
        }

        private static string NormalizeNewlines(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return text.Replace("\r\n", "\n").Replace('\r', '\n');
        }

        // ------------------------------------------------------------------
        //  内部数据结构
        // ------------------------------------------------------------------

        private sealed class FontFileInfo
        {
            public string FullPath;
            public string Source;
        }

        private sealed class PackedFont
        {
            public string FileName;
            public string SourcePath;
            public string Source;
            public long Size;
            public string PrimaryName;
            public List<string> DisplayNames = new List<string>();

            public void AddDisplayName(string name)
            {
                string n = SanitizeDisplayName(name);
                if (n.Length == 0) return;
                for (int i = 0; i < DisplayNames.Count; i++)
                    if (string.Equals(DisplayNames[i], n, StringComparison.OrdinalIgnoreCase)) return;
                DisplayNames.Add(n);
                if (PrimaryName == null) PrimaryName = n;
            }
        }

        /// <summary>字体名 → 文件 索引（注册表值名 + 字体目录文件名）。</summary>
        private sealed class FontIndex
        {
            private readonly Dictionary<string, List<FontFileInfo>> byName =
                new Dictionary<string, List<FontFileInfo>>(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<string, List<FontFileInfo>> byFileBase =
                new Dictionary<string, List<FontFileInfo>>(StringComparer.OrdinalIgnoreCase);

            public void AddFontName(string fontName, FontFileInfo info)
            {
                string key = Norm(fontName);
                if (key.Length == 0) return;
                Add(byName, key, info);
            }

            public void AddFileBase(string baseName, FontFileInfo info)
            {
                string key = Norm(baseName);
                if (key.Length == 0) return;
                Add(byFileBase, key, info);
            }

            public List<FontFileInfo> Locate(string requested)
            {
                List<FontFileInfo> result = new List<FontFileInfo>();
                if (string.IsNullOrEmpty(requested)) return result;
                List<string> variants = AliasVariants(requested);

                // ① 精确名字（含中英文别名替换）
                for (int i = 0; i < variants.Count; i++)
                {
                    string key = Norm(variants[i]);
                    if (key.Length == 0) continue;
                    AddHits(result, byName, key);
                    if (result.Count > 0) return result;
                }

                // ② 去掉 Light/Bold/Italic 等风格后缀
                for (int i = 0; i < variants.Count; i++)
                {
                    string key = Norm(variants[i]);
                    string baseKey = StripStyleSuffix(key);
                    if (baseKey.Length == 0 || string.Equals(baseKey, key, StringComparison.Ordinal)) continue;
                    AddHits(result, byName, baseKey);
                    if (result.Count > 0) return result;
                }

                // ③ 字体目录文件名模糊匹配（fallback）
                for (int i = 0; i < variants.Count; i++)
                {
                    string key = Norm(variants[i]);
                    if (key.Length < 2) continue;
                    foreach (KeyValuePair<string, List<FontFileInfo>> kv in byFileBase)
                    {
                        if (!IsFuzzyFileNameMatch(key, kv.Key)) continue;
                        for (int j = 0; j < kv.Value.Count; j++) AddUnique(result, kv.Value[j]);
                    }
                    if (result.Count > 0) return result;
                }

                // ④ 注册表字体名前缀/包含匹配（最后兜底）
                for (int i = 0; i < variants.Count; i++)
                {
                    string key = Norm(variants[i]);
                    if (key.Length < 3) continue;
                    foreach (KeyValuePair<string, List<FontFileInfo>> kv in byName)
                    {
                        bool hit = kv.Key.StartsWith(key, StringComparison.Ordinal) ||
                                   key.StartsWith(kv.Key, StringComparison.Ordinal);
                        if (!hit) continue;
                        for (int j = 0; j < kv.Value.Count; j++) AddUnique(result, kv.Value[j]);
                    }
                    if (result.Count > 0) return result;
                }

                return result;
            }

            private static void Add(Dictionary<string, List<FontFileInfo>> target, string key, FontFileInfo info)
            {
                List<FontFileInfo> list;
                if (!target.TryGetValue(key, out list))
                {
                    list = new List<FontFileInfo>();
                    target[key] = list;
                }
                for (int i = 0; i < list.Count; i++)
                    if (string.Equals(list[i].FullPath, info.FullPath, StringComparison.OrdinalIgnoreCase)) return;
                list.Add(info);
            }

            private static void AddHits(List<FontFileInfo> result, Dictionary<string, List<FontFileInfo>> source, string key)
            {
                List<FontFileInfo> list;
                if (!source.TryGetValue(key, out list)) return;
                for (int i = 0; i < list.Count; i++) AddUnique(result, list[i]);
            }

            private static void AddUnique(List<FontFileInfo> result, FontFileInfo info)
            {
                for (int i = 0; i < result.Count; i++)
                    if (string.Equals(result[i].FullPath, info.FullPath, StringComparison.OrdinalIgnoreCase)) return;
                result.Add(info);
            }
        }
    }
}
