using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml.Linq;

namespace PPTUOS
{
    /// <summary>排版固化统计。</summary>
    public sealed class FlattenStats
    {
        public int SlidesReplaced;
        public int SlidesKept;
        public int MediaAdded;
        public readonly List<string> Warnings = new List<string>();
    }

    /// <summary>
    /// 排版固化：把每页幻灯片替换成一张整页图片（p:pic），文字不再以字体形式存在。
    /// 这样在 UOS（WPS/LibreOffice）上打开时与 Windows PowerPoint 渲染结果 100% 一致，
    /// 代价是页面内容不可再编辑。保留原有页面 rels（版式等），删除动画/切换时间轴。
    /// </summary>
    public static class FlattenFixer
    {
        public static FlattenStats Apply(Package pkg, ScanResult scan, List<string> imagePaths, bool useJpeg,
                                          Action<ProgressInfo> progress, Func<bool> isCancelled)
        {
            FlattenStats stats = new FlattenStats();
            if (scan.SlideCxEmu <= 0 || scan.SlideCyEmu <= 0)
                throw new InvalidDataException("无法读取幻灯片尺寸，不能做排版固化");

            string defaultExt = useJpeg ? "jpg" : "png";
            EnsureContentType(pkg, defaultExt);

            int count = scan.SlideParts.Count;
            for (int i = 0; i < count; i++)
            {
                if (isCancelled != null && isCancelled()) break;
                string slidePart = scan.SlideParts[i];
                string imgPath = (imagePaths != null && i < imagePaths.Count) ? imagePaths[i] : null;
                bool hasImage = imgPath != null && File.Exists(imgPath);
                if (!hasImage)
                {
                    stats.SlidesKept++;
                    stats.Warnings.Add("第 " + (i + 1) + " 页没有成功渲染出图片，已保留原页面。");
                    continue;
                }

                string mediaName = NextMediaName(pkg, "ppt/media/pptuos_slide" + (i + 1) + "." + defaultExt);
                pkg.SetBytes(mediaName, File.ReadAllBytes(imgPath));
                stats.MediaAdded++;

                // ---- rels：为整页图片增加关系
                string relsPart = SlideRelsPath(slidePart);
                XDocument rels = LoadOrCreateRels(pkg, relsPart);
                string newRid = NextRelId(rels);
                string mediaTarget = "../media/" + Path.GetFileName(mediaName);
                rels.Root.Add(new XElement(Ox.Rel + "Relationship",
                    new XAttribute("Id", newRid),
                    new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"),
                    new XAttribute("Target", mediaTarget)));
                pkg.SetText(relsPart, Ox.ToXmlString(rels));

                // ---- slide XML：spTree 清空后只放一张覆盖整页的图片
                string xml = pkg.GetText(slidePart);
                if (string.IsNullOrEmpty(xml))
                {
                    stats.SlidesKept++;
                    continue;
                }
                XDocument doc;
                try { doc = Ox.LoadXml(xml); }
                catch
                {
                    stats.SlidesKept++;
                    stats.Warnings.Add("第 " + (i + 1) + " 页 XML 解析失败，已保留原页面。");
                    continue;
                }
                XElement cSld = doc.Root.Element(Ox.P + "cSld");
                if (cSld == null)
                {
                    stats.SlidesKept++;
                    continue;
                }
                XElement spTree = cSld.Element(Ox.P + "spTree");
                if (spTree == null)
                {
                    spTree = new XElement(Ox.P + "spTree");
                    cSld.Add(spTree);
                }
                List<XElement> keep = new List<XElement>();
                foreach (XElement child in spTree.Elements())
                {
                    string ln = child.Name.LocalName;
                    if (ln == "nvGrpSpPr" || ln == "grpSpPr") keep.Add(child);
                }
                spTree.RemoveNodes();
                foreach (XElement k in keep) spTree.Add(k);

                XElement pic = new XElement(Ox.P + "pic",
                    new XElement(Ox.P + "nvPicPr",
                        new XElement(Ox.P + "cNvPr", new XAttribute("id", "2"), new XAttribute("name", "PPTUOS 整页图片")),
                        new XElement(Ox.P + "cNvPicPr", new XElement(Ox.A + "picLocks", new XAttribute("noChangeAspect", "1"))),
                        new XElement(Ox.P + "nvPr")),
                    new XElement(Ox.P + "blipFill",
                        new XElement(Ox.A + "blip", new XAttribute(Ox.R + "embed", newRid)),
                        new XElement(Ox.A + "stretch", new XElement(Ox.A + "fillRect"))),
                    new XElement(Ox.P + "spPr",
                        new XElement(Ox.A + "xfrm",
                            new XElement(Ox.A + "off", new XAttribute("x", "0"), new XAttribute("y", "0")),
                            new XElement(Ox.A + "ext",
                                new XAttribute("cx", scan.SlideCxEmu.ToString(CultureInfo.InvariantCulture)),
                                new XAttribute("cy", scan.SlideCyEmu.ToString(CultureInfo.InvariantCulture)))),
                        new XElement(Ox.A + "prstGeom", new XAttribute("prst", "rect"), new XElement(Ox.A + "avLst"))));
                spTree.Add(pic);

                // 删除动画/切换（引用的形状已不存在，保留会导致 PowerPoint 提示修复）
                List<XElement> removeRoot = new List<XElement>();
                foreach (XElement child in doc.Root.Elements())
                {
                    string ln = child.Name.LocalName;
                    if (ln == "timing" || ln == "transition") removeRoot.Add(child);
                }
                foreach (XElement e in removeRoot) e.Remove();
                // 删除 cSld 里的其他内容（如 old shapes 之外的自定义数据）
                List<XElement> removeC = new List<XElement>();
                foreach (XElement child in cSld.Elements())
                {
                    string ln = child.Name.LocalName;
                    if (ln == "spTree") continue;
                    if (ln == "bg" || ln == "clrMapOvr") continue;
                    removeC.Add(child);
                }
                foreach (XElement e in removeC) e.Remove();

                pkg.SetText(slidePart, Ox.ToXmlString(doc));
                stats.SlidesReplaced++;

                if (progress != null)
                    progress(new ProgressInfo(60 + (i + 1) * 35 / Math.Max(1, count), "重建",
                        "已固化第 " + (i + 1) + "/" + count + " 页"));
            }
            return stats;
        }

        private static string NextMediaName(Package pkg, string wanted)
        {
            if (!pkg.Contains(wanted)) return wanted;
            string dir = "ppt/media/";
            string stem = Path.GetFileNameWithoutExtension(wanted);
            string ext = Path.GetExtension(wanted);
            int n = 2;
            while (pkg.Contains(dir + stem + "_" + n + ext)) n++;
            return dir + stem + "_" + n + ext;
        }

        private static string SlideRelsPath(string slidePart)
        {
            string dir = slidePart.Substring(0, slidePart.LastIndexOf('/'));
            string file = slidePart.Substring(slidePart.LastIndexOf('/') + 1);
            return dir + "/_rels/" + file + ".rels";
        }

        private static XDocument LoadOrCreateRels(Package pkg, string relsPart)
        {
            string xml = pkg.GetText(relsPart);
            if (!string.IsNullOrEmpty(xml))
            {
                try { return Ox.LoadXml(xml); }
                catch { }
            }
            return new XDocument(new XElement(Ox.Rel + "Relationships"));
        }

        private static string NextRelId(XDocument rels)
        {
            int max = 0;
            foreach (XElement e in rels.Descendants(Ox.Rel + "Relationship"))
            {
                string id = (string)e.Attribute("Id") ?? "";
                if (id.StartsWith("rId", StringComparison.OrdinalIgnoreCase))
                {
                    int v;
                    if (int.TryParse(id.Substring(3), out v) && v > max) max = v;
                }
            }
            return "rId" + (max + 1);
        }

        private static void EnsureContentType(Package pkg, string ext)
        {
            string xml = pkg.GetText("[Content_Types].xml");
            if (string.IsNullOrEmpty(xml)) return;
            XDocument doc;
            try { doc = Ox.LoadXml(xml); }
            catch { return; }
            string ct = ext == "jpg" ? "image/jpeg" : "image/png";
            bool found = false;
            foreach (XElement e in doc.Root.Elements())
            {
                string ln = e.Name.LocalName;
                if (ln != "Default") continue;
                string e2 = ((string)e.Attribute("Extension") ?? "").ToLowerInvariant();
                if (e2 == ext) { found = true; break; }
            }
            if (!found)
            {
                doc.Root.AddFirst(new XElement(Ox.Ct + "Default",
                    new XAttribute("Extension", ext), new XAttribute("ContentType", ct)));
                pkg.SetText("[Content_Types].xml", Ox.ToXmlString(doc));
            }
        }
    }
}
