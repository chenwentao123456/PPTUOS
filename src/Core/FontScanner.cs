using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;

namespace PPTUOS
{
    /// <summary>一次扫描的结果。</summary>
    public sealed class ScanResult
    {
        public readonly List<FontUsage> Fonts = new List<FontUsage>();
        public readonly List<string> SlideParts = new List<string>(); // 按放映顺序排列的 slide 部件路径
        public int Slides;
        public long SlideCxEmu;
        public long SlideCyEmu;
        public string SlideSize = "";
        public int FixedLineSpacing;
        public int AutoFitCount;
        public int MediaObjects;   // 音频/视频对象数（slide 内 a:audioFile / a:videoFile）
        public int Hyperlinks;     // 超链接处数（slide 内 a:hlinkClick）
        public int TransitionSlides;   // 含切换效果的页数
        public int AnimatedSlides;     // 含页内动画的页数
        public int AnimationEffects;   // 页内动画效果个数
        // 以下按 SlideParts 顺序对齐（每页一项）
        public readonly List<bool> SlideHasTransition = new List<bool>();
        public readonly List<bool> SlideHasTiming = new List<bool>();
        public readonly List<HashSet<int>> SlideAnimTargets = new List<HashSet<int>>(); // timing 引用的形状 spid
        public readonly List<int> SlideEffectCounts = new List<int>(); // 每页真正的入场/强调/退出效果数（媒体播放时序不算）
        public int PartsScanned;
        public readonly List<string> Notes = new List<string>();

        public double SlideWidthInches { get { return SlideCxEmu / 914400.0; } }
        public double SlideHeightInches { get { return SlideCyEmu / 914400.0; } }

        public List<string> MissingFonts()
        {
            List<string> list = new List<string>();
            foreach (FontUsage f in Fonts)
                if (!f.AvailableOnUos) list.Add(f.Typeface);
            return list;
        }
    }

    /// <summary>扫描 PPTX 中的字体使用、页面尺寸、可能导致串行/错位的行距与自动调整设置。</summary>
    public static class FontScanner
    {
        public static ScanResult Scan(Package pkg, FontCatalog cat)
        {
            ScanResult r = new ScanResult();
            Dictionary<string, FontUsage> byName = new Dictionary<string, FontUsage>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, string> slidePartByRel = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            // ---- presentation.xml：slide 顺序 / 尺寸 / 关系
            string presXml = pkg.GetText("ppt/presentation.xml");
            if (presXml == null) throw new InvalidDataException("不是有效的 PowerPoint 文件（缺少 ppt/presentation.xml）");
            XDocument pres = Ox.LoadXml(presXml);
            XElement sldSz = pres.Descendants(Ox.P + "sldSz").FirstOrDefault();
            if (sldSz != null)
            {
                long cx, cy;
                long.TryParse((string)sldSz.Attribute("cx") ?? "0", out cx);
                long.TryParse((string)sldSz.Attribute("cy") ?? "0", out cy);
                r.SlideCxEmu = cx;
                r.SlideCyEmu = cy;
                r.SlideSize = DescribeSize(cx, cy);
            }

            Dictionary<string, string> relTargets = ReadRelationships(pkg, "ppt/_rels/presentation.xml.rels");
            foreach (XElement sldId in pres.Descendants(Ox.P + "sldId"))
            {
                string rid = (string)sldId.Attribute(Ox.R + "id");
                if (string.IsNullOrEmpty(rid)) continue;
                string target;
                if (relTargets.TryGetValue(rid, out target))
                {
                    string part = NormalizePart("ppt", target);
                    if (part != null && pkg.Contains(part))
                    {
                        r.SlideParts.Add(part);
                        if (!slidePartByRel.ContainsKey(rid)) slidePartByRel[rid] = part;
                    }
                }
            }
            r.Slides = r.SlideParts.Count;
            Dictionary<string, int> slideNoByPart = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < r.SlideParts.Count; i++) slideNoByPart[r.SlideParts[i]] = i + 1;

            Dictionary<string, bool> slideTrans = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, bool> slideTiming = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, int> slideEffects = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, HashSet<int>> slideTargets = new Dictionary<string, HashSet<int>>(StringComparer.OrdinalIgnoreCase);

            // ---- 遍历所有 ppt/ 下的 xml 部件
            foreach (string name in pkg.Names)
            {
                if (!name.StartsWith("ppt/", StringComparison.OrdinalIgnoreCase)) continue;
                if (!name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) continue;
                string xml = pkg.GetText(name);
                if (string.IsNullOrEmpty(xml)) continue;
                r.PartsScanned++;

                XDocument doc;
                try { doc = Ox.LoadXml(xml); }
                catch { continue; }

                bool isTheme = name.StartsWith("ppt/theme/", StringComparison.OrdinalIgnoreCase);
                bool isPresentation = string.Equals(name, "ppt/presentation.xml", StringComparison.OrdinalIgnoreCase);
                bool isSlide = name.StartsWith("ppt/slides/", StringComparison.OrdinalIgnoreCase);

                if (name.StartsWith("ppt/slides/", StringComparison.OrdinalIgnoreCase) ||
                    name.StartsWith("ppt/slideLayouts/", StringComparison.OrdinalIgnoreCase) ||
                    name.StartsWith("ppt/notesSlides/", StringComparison.OrdinalIgnoreCase))
                    r.FixedLineSpacing += Ox.CountElements(doc, "spcPts");

                if (name.StartsWith("ppt/slides/", StringComparison.OrdinalIgnoreCase) ||
                    name.StartsWith("ppt/slideLayouts/", StringComparison.OrdinalIgnoreCase) ||
                    name.StartsWith("ppt/slideMasters/", StringComparison.OrdinalIgnoreCase) ||
                    name.StartsWith("ppt/notesSlides/", StringComparison.OrdinalIgnoreCase))
                    r.AutoFitCount += Ox.CountElements(doc, "spAutoFit");

                if (isSlide)
                {
                    r.MediaObjects += CountLocalName(doc, "audioFile") + CountLocalName(doc, "videoFile");
                    r.Hyperlinks += CountLocalName(doc, "hlinkClick");
                    bool hasTrans = doc.Descendants(Ox.P + "transition").Any();
                    XElement timing = doc.Descendants(Ox.P + "timing").FirstOrDefault();
                    int effects = 0;
                    HashSet<int> targets = new HashSet<int>();
                    if (timing != null)
                    {
                        foreach (XElement ctn in timing.Descendants(Ox.P + "cTn"))
                        {
                            string nt = (string)ctn.Attribute("nodeType") ?? "";
                            if (nt != "clickEffect" && nt != "withEffect" && nt != "afterEffect") continue;
                            // 音频/视频的播放时序也挂在 clickEffect/withEffect 上（presetClass="mediacall"
                            // 或内部是 p:cmd / p:cMediaNode），它不算“页内动画”（媒体对象会原样保留）。
                            string presetClass = (string)ctn.Attribute("presetClass") ?? "";
                            if (presetClass == "mediacall") continue;
                            if (ctn.Descendants(Ox.P + "cmd").Any()) continue;
                            if (ctn.Descendants(Ox.P + "cMediaNode").Any()) continue;
                            effects++;
                        }
                        foreach (XElement tgt in timing.Descendants(Ox.P + "spTgt"))
                        {
                            int id;
                            if (int.TryParse((string)tgt.Attribute("spid") ?? "", out id)) targets.Add(id);
                        }
                    }
                    slideTrans[name] = hasTrans;
                    slideTiming[name] = timing != null;
                    slideEffects[name] = effects;
                    slideTargets[name] = targets;
                }

                string defaultStyleCheck = isPresentation ? "默认文本样式" : null;

                foreach (XElement e in Ox.FontElements(doc))
                {
                    string face = ((string)e.Attribute("typeface") ?? "").Trim();
                    if (face.Length == 0) continue;
                    if (face.StartsWith("+", StringComparison.Ordinal)) continue; // +mj-lt / +mn-ea 等主题引用
                    // 主题里为几十种语言文字准备的 script 级 fallback 字体（Kalinga/Latha/…）与中文文档无关，
                    // 统计进来只会制造噪声和误报高风险，只保留中文脚本（Hans/Hant）。
                    if (e.Name.LocalName == "font" && (HasAncestor(e, "majorFont") || HasAncestor(e, "minorFont")))
                    {
                        string script = ((string)e.Attribute("script") ?? "").Trim();
                        if (script.Length > 0 && script != "Hans" && script != "Hant") continue;
                    }
                    FontUsage fu;
                    if (!byName.TryGetValue(face, out fu))
                    {
                        fu = new FontUsage();
                        fu.Typeface = face;
                        byName[face] = fu;
                    }
                    fu.Count++;
                    string kind = e.Name.LocalName;
                    if (kind == "font") kind = "font-script";
                    if (!fu.Categories.Contains(kind)) fu.Categories.Add(kind);
                    if (isTheme) fu.InTheme = true;
                    if (defaultStyleCheck != null && HasAncestor(e, "defaultTextStyle")) fu.InDefaultTextStyle = true;

                    string where;
                    if (isTheme) where = "主题";
                    else if (defaultStyleCheck != null) where = defaultStyleCheck;
                    else
                    {
                        int no;
                        if (slideNoByPart.TryGetValue(name, out no)) where = "第 " + no + " 页";
                        else if (name.StartsWith("ppt/slideLayouts/", StringComparison.OrdinalIgnoreCase)) where = "版式";
                        else if (name.StartsWith("ppt/slideMasters/", StringComparison.OrdinalIgnoreCase)) where = "母版";
                        else if (name.StartsWith("ppt/notesSlides/", StringComparison.OrdinalIgnoreCase)) where = "备注页";
                        else where = Path.GetFileNameWithoutExtension(name);
                    }
                    if (fu.Parts.Count < 5 && !fu.Parts.Contains(where)) fu.Parts.Add(where);
                }
            }

            // ---- 按放映顺序整理每页的切换/动画信息
            for (int i = 0; i < r.SlideParts.Count; i++)
            {
                string part = r.SlideParts[i];
                bool ht, hm;
                int ef;
                HashSet<int> targets;
                slideTrans.TryGetValue(part, out ht);
                slideTiming.TryGetValue(part, out hm);
                slideEffects.TryGetValue(part, out ef);
                slideTargets.TryGetValue(part, out targets);
                r.SlideHasTransition.Add(ht);
                r.SlideHasTiming.Add(hm);
                r.SlideAnimTargets.Add(targets ?? new HashSet<int>());
                r.SlideEffectCounts.Add(ef);
                if (ht) r.TransitionSlides++;
                if (ef > 0) { r.AnimatedSlides++; r.AnimationEffects += ef; }
            }

            // ---- 评估风险与替代建议
            foreach (FontUsage fu in byName.Values)
            {
                bool metric;
                bool available = cat.AvailableOnUos(fu.Typeface, out metric);
                fu.AvailableOnUos = available;
                string rep = cat.ChooseReplacement(fu.Typeface);
                fu.ReplaceWith = rep;
                FontMapEntry entry = cat.GetEntry(fu.Typeface);
                bool cjk = FontCatalog.IsCjkFontName(fu.Typeface) || (entry != null && entry.To.Count > 0 && FontCatalog.IsCjkFontName(entry.To[0]));
                bool symbol = FontCatalog.IsSymbolFont(fu.Typeface);

                if (available)
                {
                    fu.Risk = "low";
                    fu.Note = metric ? "UOS 经 fontconfig 度量兼容替换（无需安装）" : "";
                }
                else if (symbol)
                {
                    fu.Risk = "high";
                    fu.Note = "符号字体：Wingdings 类图形在 UOS 上会变成别的符号或方块，建议「排版固化」";
                }
                else if (string.IsNullOrEmpty(rep))
                {
                    fu.Risk = "high";
                    fu.Note = "UOS 无此字体且内置映射表没有对应替代，字形与行宽都会变，建议「排版固化」";
                }
                else
                {
                    bool bad = cjk || fu.InTheme || fu.Count >= 4;
                    fu.Risk = bad ? "high" : "medium";
                    fu.Note = cjk
                        ? "中文字体被替换会改变字宽与换行（串行/错位的主因），建议「字体映射」或「随行包」"
                        : "西文字体替换可能轻微改变换行";
                    if (entry != null && !string.IsNullOrEmpty(entry.Note)) fu.Note = entry.Note;
                }
                r.Fonts.Add(fu);
            }
            r.Fonts.Sort(delegate (FontUsage a, FontUsage b) { return b.Count.CompareTo(a.Count); });

            // ---- 说明性提示
            if (r.FixedLineSpacing > 0)
                r.Notes.Add("检测到 " + r.FixedLineSpacing + " 处固定磅值行距（a:spcPts）。更换字体后文字高度变化会直接造成串行/重叠，"
                            + "建议用「字体映射」模式并保留“修正固定行距”选项，或直接「排版固化」。");
            if (r.AutoFitCount > 0)
                r.Notes.Add("检测到 " + r.AutoFitCount + " 处“根据文字调整形状大小”（spAutoFit）。UOS 上字体度量不同会导致文本框被撑大/缩小，"
                            + "产生错位，建议用「字体映射」模式锁定为不自动调整。");
            if (r.MediaObjects > 0)
                r.Notes.Add("检测到 " + r.MediaObjects + " 个音频/视频对象：排版固化会保留它们在页面上的原图标与点击播放能力（自动播放/动画不保留）；"
                            + "如需完全可编辑，请用「字体映射」。");
            if (r.Hyperlinks > 0)
                r.Notes.Add("检测到 " + r.Hyperlinks + " 处超链接：排版固化会在原来的位置生成透明点击热区（放映时点击仍可跳转），"
                            + "文字本身变成图片；如需文字可编辑，请用「字体映射」。");
            if (r.TransitionSlides > 0)
                r.Notes.Add("检测到 " + r.TransitionSlides + " 页带切换效果：排版固化会保留切换效果（不依赖页面形状）。");
            if (r.AnimatedSlides > 0)
                r.Notes.Add("检测到 " + r.AnimatedSlides + " 页含页内动画（共 " + r.AnimationEffects + " 个效果）："
                            + "排版固化默认对动画页按“逐形状转图片”处理，保留出场顺序与动画效果；"
                            + "若某页动画引用文本段落/图表内部元素等无法映射的对象，该页会退回整页图片并给出提示。");
            foreach (FontUsage fu in r.Fonts)
            {
                if (fu.InTheme && !fu.AvailableOnUos)
                {
                    r.Notes.Add("主题字体包含 UOS 缺失的「" + fu.Typeface + "」，会导致整份文档所有文字被替换，影响最大。");
                }
            }
            if (r.Fonts.Count == 0)
                r.Notes.Add("未发现显式字体声明（可能全部继承主题/母版），UOS 上表现取决于主题字体是否可用。");
            return r;
        }

        private static bool HasAncestor(XElement e, string localName)
        {
            for (XElement p = e.Parent; p != null; p = p.Parent)
                if (p.Name.LocalName == localName) return true;
            return false;
        }

        private static int CountLocalName(XDocument doc, string localName)
        {
            int n = 0;
            foreach (XElement e in doc.Descendants())
                if (e.Name.LocalName == localName) n++;
            return n;
        }

        public static Dictionary<string, string> ReadRelationships(Package pkg, string relsPart)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            string xml = pkg.GetText(relsPart);
            if (string.IsNullOrEmpty(xml)) return map;
            XDocument doc;
            try { doc = Ox.LoadXml(xml); }
            catch { return map; }
            foreach (XElement rel in doc.Descendants(Ox.Rel + "Relationship"))
            {
                string id = (string)rel.Attribute("Id");
                string target = (string)rel.Attribute("Target");
                if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target)) map[id] = target;
            }
            return map;
        }

        /// <summary>把 rels 里的相对 Target 解析成包内绝对部件名；无法解析返回 null。</summary>
        public static string NormalizePart(string baseDir, string target)
        {
            if (string.IsNullOrEmpty(target)) return null;
            if (target.StartsWith("/")) return target.TrimStart('/');
            string combined = baseDir.TrimEnd('/') + "/" + target;
            List<string> stack = new List<string>();
            foreach (string seg in combined.Split('/'))
            {
                if (seg.Length == 0 || seg == ".") continue;
                if (seg == "..")
                {
                    if (stack.Count == 0) return null;
                    stack.RemoveAt(stack.Count - 1);
                }
                else stack.Add(seg);
            }
            return string.Join("/", stack.ToArray());
        }

        public static string DescribeSize(long cx, long cy)
        {
            if (cx <= 0 || cy <= 0) return "";
            double w = cx / 914400.0, h = cy / 914400.0;
            double ratio = (double)cx / cy;
            string label;
            if (Math.Abs(ratio - 16.0 / 9.0) < 0.02) label = "16:9";
            else if (Math.Abs(ratio - 4.0 / 3.0) < 0.02) label = "4:3";
            else if (Math.Abs(ratio - 16.0 / 10.0) < 0.02) label = "16:10";
            else if (Math.Abs(ratio - 3.0 / 2.0) < 0.02) label = "3:2";
            else if (Math.Abs(ratio - 1.0) < 0.02) label = "1:1";
            else label = ratio.ToString("0.00", CultureInfo.InvariantCulture) + ":1";
            return label + "（" + w.ToString("0.###", CultureInfo.InvariantCulture) + "in x " +
                   h.ToString("0.###", CultureInfo.InvariantCulture) + "in，宽 " +
                   (cx / 360000.0).ToString("0.#", CultureInfo.InvariantCulture) + "cm x " +
                   (cy / 360000.0).ToString("0.#", CultureInfo.InvariantCulture) + "cm）";
        }
    }
}
