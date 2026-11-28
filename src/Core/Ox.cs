using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace PPTUOS
{
    /// <summary>OOXML 命名空间与通用 XML 操作。</summary>
    public static class Ox
    {
        public static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
        public static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        public static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        public static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        public static readonly XNamespace Ct = "http://schemas.openxmlformats.org/package/2006/content-types";
        public static readonly XNamespace MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        public static readonly XNamespace P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";

        /// <summary>字体属性名（a:latin/a:ea/a:cs/a:sym/a:font 上的 typeface）。</summary>
        public static bool IsFontElement(XElement e)
        {
            string n = e.Name.LocalName;
            return n == "latin" || n == "ea" || n == "cs" || n == "sym" || n == "font";
        }

        public static XDocument LoadXml(string xml)
        {
            XmlReaderSettings settings = new XmlReaderSettings();
            settings.DtdProcessing = DtdProcessing.Prohibit;
            settings.XmlResolver = null;
            settings.CheckCharacters = false;
            using (StringReader sr = new StringReader(xml))
            using (XmlReader xr = XmlReader.Create(sr, settings))
                return XDocument.Load(xr, LoadOptions.PreserveWhitespace);
        }

        public static string ToXmlString(XDocument doc)
        {
            XmlWriterSettings settings = new XmlWriterSettings();
            settings.Encoding = new UTF8Encoding(false);
            settings.OmitXmlDeclaration = false;
            settings.Indent = false;
            settings.NewLineHandling = NewLineHandling.None;
            settings.NewLineChars = "\n";
            // 必须写到 MemoryStream 而不是 StringWriter：XmlWriter 在 TextWriter 上会忽略
            // settings.Encoding 而采用 TextWriter.Encoding（StringWriter 恒为 UTF-16），
            // 导致声明写成 encoding="utf-16" 而实际按 UTF-8 写入 → PowerPoint 判定文件损坏。
            using (MemoryStream ms = new MemoryStream())
            {
                using (XmlWriter xw = XmlWriter.Create(ms, settings))
                    doc.Save(xw);
                return new UTF8Encoding(false).GetString(ms.ToArray());
            }
        }

        /// <summary>遍历所有带 typeface 属性的字体元素。</summary>
        public static IEnumerable<XElement> FontElements(XDocument doc)
        {
            foreach (XElement e in doc.Descendants())
                if (IsFontElement(e) && e.Attribute("typeface") != null) yield return e;
        }

        public static int CountElements(XDocument doc, string localName)
        {
            int n = 0;
            foreach (XElement e in doc.Descendants())
                if (e.Name.LocalName == localName) n++;
            return n;
        }

        /// <summary>把 spcPts 固定行距换算成 spcPct 倍数行距；返回转换数量。</summary>
        public static int ConvertFixedLineSpacing(XDocument doc)
        {
            int converted = 0;
            List<XElement> targets = new List<XElement>();
            foreach (XElement e in doc.Descendants())
                if (e.Name.LocalName == "spcPts" && e.Attribute("val") != null) targets.Add(e);
            foreach (XElement spcPts in targets)
            {
                XElement lnSpc = spcPts.Parent;
                if (lnSpc == null || lnSpc.Name.LocalName != "lnSpc") continue;
                XElement pPr = lnSpc.Parent;
                if (pPr == null) continue;
                int pts100;
                if (!int.TryParse(spcPts.Attribute("val").Value, out pts100)) continue;
                if (pts100 <= 0) continue;
                int maxSz = MaxFontSizeHundredths(pPr);
                if (maxSz <= 0) maxSz = 1800;
                // pct = 点数 / (字号 * 1.2) * 100000（spcPct 单位是千分之一百分比）
                double pct = pts100 / (maxSz * 1.2) * 100000.0;
                if (pct < 1000) pct = 1000;
                if (pct > 1000000) pct = 1000000;
                XNamespace ns = lnSpc.Name.Namespace;
                lnSpc.ReplaceWith(new XElement(ns + "lnSpc",
                    new XElement(ns + "spcPct", new XAttribute("val", ((int)Math.Round(pct)).ToString()))));
                converted++;
            }
            return converted;
        }

        private static int MaxFontSizeHundredths(XElement pPr)
        {
            int max = 0;
            // pPr/a:defRPr/@sz
            foreach (XElement e in pPr.Elements())
                if (e.Name.LocalName == "defRPr") max = Math.Max(max, SzOf(e));
            XElement para = pPr.Parent;
            if (para != null && para.Name.LocalName == "p")
            {
                foreach (XElement r in para.Descendants())
                {
                    if (r.Name.LocalName == "rPr" || r.Name.LocalName == "endParaRPr")
                        max = Math.Max(max, SzOf(r));
                }
            }
            return max;
        }

        private static int SzOf(XElement rPr)
        {
            XAttribute a = rPr.Attribute("sz");
            int v;
            if (a != null && int.TryParse(a.Value, out v)) return v;
            return 0;
        }

        /// <summary>spAutoFit -> noAutofit（避免 UOS 上按不同度量自动缩字/溢出）。返回修改数量。</summary>
        public static int LockAutoFitToNone(XDocument doc)
        {
            int n = 0;
            List<XElement> targets = new List<XElement>();
            foreach (XElement e in doc.Descendants())
                if (e.Name.LocalName == "spAutoFit") targets.Add(e);
            foreach (XElement e in targets)
            {
                e.ReplaceWith(new XElement(e.Name.Namespace + "noAutofit"));
                n++;
            }
            return n;
        }

        /// <summary>替换所有字体名；mapper 返回 null/空表示不改。返回替换的属性数量。</summary>
        public static int ReplaceTypefaces(XDocument doc, Func<string, string> mapper)
        {
            int n = 0;
            foreach (XElement e in FontElements(doc))
            {
                string old = e.Attribute("typeface").Value;
                if (string.IsNullOrEmpty(old)) continue;
                string rep = mapper(old);
                if (string.IsNullOrEmpty(rep) || rep == old) continue;
                e.SetAttributeValue("typeface", rep);
                n++;
            }
            return n;
        }

        /// <summary>替换项目符号字体（a:buFont 上的 typeface）；返回替换数量。</summary>
        public static int ReplaceBulletFonts(XDocument doc, Func<string, string> mapper)
        {
            int n = 0;
            if (mapper == null) return 0;
            foreach (XElement e in doc.Descendants())
            {
                if (e.Name.LocalName != "buFont") continue;
                XAttribute attr = e.Attribute("typeface");
                if (attr == null) continue;
                string old = attr.Value;
                if (string.IsNullOrEmpty(old)) continue;
                string rep = mapper(old);
                if (string.IsNullOrEmpty(rep) || rep == old) continue;
                e.SetAttributeValue("typeface", rep);
                n++;
            }
            return n;
        }

        /// <summary>把复合文档（如 pptx 内的 note）里 a:rPr 的 latin 与 ea 同时设置，防止中文走 fallback。</summary>
        public static int EnsureEastAsianFont(XDocument doc, string cjkFont)
        {
            int n = 0;
            if (string.IsNullOrEmpty(cjkFont)) return 0;
            foreach (XElement latin in doc.Descendants())
            {
                if (latin.Name.LocalName != "latin") continue;
                XElement rPr = latin.Parent;
                if (rPr == null) continue;
                XElement ea = null;
                foreach (XElement c in rPr.Elements())
                    if (c.Name.LocalName == "ea") { ea = c; break; }
                if (ea == null)
                {
                    ea = new XElement(latin.Name.Namespace + "ea");
                    latin.AddAfterSelf(ea);
                    n++;
                }
                if (string.IsNullOrEmpty((string)ea.Attribute("typeface")))
                {
                    ea.SetAttributeValue("typeface", cjkFont);
                    n++;
                }
            }
            return n;
        }
    }
}
