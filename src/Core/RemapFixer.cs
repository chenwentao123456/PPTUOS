using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;

namespace PPTUOS
{
    /// <summary>映射改写统计。</summary>
    public sealed class RemapStats
    {
        public int FontAttrsReplaced;
        public int FixedLineSpacing;
        public int AutoFitFixed;
        public int ThemeEaFixed;
        public readonly Dictionary<string, string> Applied = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public readonly Dictionary<string, int> MissingWithoutMapping = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>
    /// 字体映射：纯 OOXML 改写，保持可编辑。
    /// 1) 所有 a:latin/a:ea/a:cs/a:sym/a:font 的 typeface 按映射表替换；
    /// 2) 主题 majorFont/minorFont 的 ea/cs 为空时补中文字体（防止中文走系统 fallback）；
    /// 3) 固定磅值行距 a:spcPts 换算为倍数行距 a:spcPct（换字体后不串行）；
    /// 4) spAutoFit 改为 noAutofit（换字体后文本框不撑大/缩小，不错位）。
    /// </summary>
    public static class RemapFixer
    {
        public static RemapStats Apply(Package pkg, FontCatalog cat, FixOptions opt, ScanResult scan,
                                       Action<ProgressInfo> progress, Func<bool> isCancelled,
                                       List<string> onlyFaces = null)
        {
            RemapStats stats = new RemapStats();
            // onlyFaces != null 时只替换这些字体名（用于“字体嵌入”里对无法嵌入的字体做兜底映射）
            bool limited = onlyFaces != null && onlyFaces.Count > 0;
            string single = opt != null ? (opt.SingleFamily ?? "").Trim() : "";
            if (single.Length > 0 && !cat.AvailableOnUos(single))
            {
                // 用户指定的统一字体可能 UOS 也没有，仍然尊重用户选择，但记入结果说明
            }

            Func<string, string> mapper = delegate (string oldFace)
            {
                if (string.IsNullOrEmpty(oldFace)) return null;
                if (oldFace.StartsWith("+", StringComparison.Ordinal)) return null; // 主题引用不处理
                if (limited && !ContainsFace(onlyFaces, oldFace)) return null;
                if (single.Length > 0)
                {
                    if (FontCatalog.IsSymbolFont(oldFace)) return null;
                    if (string.Equals(oldFace, single, StringComparison.OrdinalIgnoreCase)) return null;
                    stats.Applied[oldFace] = single;
                    return single;
                }
                string rep = cat.ChooseReplacement(oldFace);
                if (string.IsNullOrEmpty(rep)) return null;
                if (string.Equals(oldFace, rep, StringComparison.OrdinalIgnoreCase)) return null;
                stats.Applied[oldFace] = rep;
                return rep;
            };

            List<string> parts = XmlParts(pkg);
            int done = 0;
            foreach (string name in parts)
            {
                if (isCancelled != null && isCancelled()) break;
                string xml = pkg.GetText(name);
                if (string.IsNullOrEmpty(xml)) continue;
                XDocument doc;
                try { doc = Ox.LoadXml(xml); }
                catch { continue; }

                bool changed = false;
                int n = Ox.ReplaceTypefaces(doc, mapper);
                if (n > 0) { stats.FontAttrsReplaced += n; changed = true; }
                int bn = Ox.ReplaceBulletFonts(doc, mapper);
                if (bn > 0) { stats.FontAttrsReplaced += bn; changed = true; }

                bool isSlideLike = name.StartsWith("ppt/slides/", StringComparison.OrdinalIgnoreCase) ||
                                   name.StartsWith("ppt/slideLayouts/", StringComparison.OrdinalIgnoreCase) ||
                                   name.StartsWith("ppt/slideMasters/", StringComparison.OrdinalIgnoreCase) ||
                                   name.StartsWith("ppt/notesSlides/", StringComparison.OrdinalIgnoreCase) ||
                                   name.StartsWith("ppt/notesMasters/", StringComparison.OrdinalIgnoreCase);

                if (opt == null || opt.FixLineSpacing)
                {
                    int c = Ox.ConvertFixedLineSpacing(doc);
                    if (c > 0) { stats.FixedLineSpacing += c; changed = true; }
                }
                if (isSlideLike && (opt == null || opt.LockAutoFit))
                {
                    int a = Ox.LockAutoFitToNone(doc);
                    if (a > 0) { stats.AutoFitFixed += a; changed = true; }
                }
                if (name.StartsWith("ppt/theme/", StringComparison.OrdinalIgnoreCase))
                {
                    int t = FixThemeEastAsian(doc, cat.DefaultCjk);
                    if (t > 0) { stats.ThemeEaFixed += t; changed = true; }
                }
                if (string.Equals(name, "ppt/presentation.xml", StringComparison.OrdinalIgnoreCase))
                {
                    int t = Ox.EnsureEastAsianFont(doc, cat.DefaultCjk);
                    if (t > 0) { stats.ThemeEaFixed += t; changed = true; }
                }

                if (changed) pkg.SetText(name, Ox.ToXmlString(doc));

                done++;
                if (progress != null && parts.Count > 0 && done % 5 == 0)
                    progress(new ProgressInfo(5 + done * 85 / parts.Count, "改写", "正在改写 " + done + "/" + parts.Count + " 个部件…"));
            }

            foreach (FontUsage f in scan.Fonts)
            {
                if (!f.AvailableOnUos && string.IsNullOrEmpty(f.ReplaceWith) && !stats.Applied.ContainsKey(f.Typeface))
                    stats.MissingWithoutMapping[f.Typeface] = f.Count;
            }
            return stats;
        }

        /// <summary>主题字体：majorFont/minorFont 的 ea/cs 为空时补中文字体，a:font script 空时补默认中文字体。</summary>
        private static int FixThemeEastAsian(XDocument doc, string cjk)
        {
            int n = 0;
            if (string.IsNullOrEmpty(cjk)) return 0;
            foreach (XElement root in doc.Descendants())
            {
                string ln = root.Name.LocalName;
                if (ln != "majorFont" && ln != "minorFont") continue;
                foreach (XElement child in root.Elements())
                {
                    string cn = child.Name.LocalName;
                    bool isEmpty = string.IsNullOrEmpty(((string)child.Attribute("typeface") ?? "").Trim());
                    if (cn == "ea" || cn == "cs")
                    {
                        if (isEmpty) { child.SetAttributeValue("typeface", cjk); n++; }
                    }
                    else if (cn == "font")
                    {
                        string script = (string)child.Attribute("script") ?? "";
                        if (isEmpty && (script == "Hans" || script == "Hant" || script.Length == 0))
                        {
                            child.SetAttributeValue("typeface", cjk);
                            n++;
                        }
                    }
                }
            }
            return n;
        }

        /// <summary>需要改写的 XML 部件（ppt 下所有 xml + 图表字体可能在 chart 部件中）。</summary>
        private static bool ContainsFace(List<string> faces, string name)
        {
            if (faces == null) return false;
            for (int i = 0; i < faces.Count; i++)
                if (string.Equals(faces[i], name, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        public static List<string> XmlParts(Package pkg)
        {
            List<string> list = new List<string>();
            foreach (string name in pkg.Names)
            {
                if (!name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) continue;
                if (name.StartsWith("ppt/", StringComparison.OrdinalIgnoreCase) ||
                    name.StartsWith("docProps/", StringComparison.OrdinalIgnoreCase))
                    list.Add(name);
            }
            return list;
        }
    }
}
