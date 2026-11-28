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
        public int MediaKept;          // 保留在页面上的音频/视频对象数
        public int LinksKept;          // 转成透明热区的超链接数
        public int InteractiveSkipped; // 因位于组合内而未能保留的音频/视频数
        public int ShapeSlides;        // 逐形状图片化（保留动画）的页数
        public int ShapeFallback;      // 有动画但退回整页图片的页数
        public int TransitionsKept;    // 保留切换效果的页数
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
                                          Action<ProgressInfo> progress, Func<bool> isCancelled,
                                          Dictionary<int, Dictionary<int, LayerShot>> animationLayers = null,
                                          bool keepTransitions = false,
                                          bool preserveAnimations = false)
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

                // ---- 优先尝试“逐形状图片化”：保留页内动画（p:timing 里的 spid 不变）
                // 只有真正的入场/强调/退出效果才算动画；音频/视频的自动播放时序（p:timing 里的 media 节点）不算，
                // 这类页面仍走整页图片，但下面会保留媒体时序。
                bool hasAnim = i < scan.SlideEffectCounts.Count && scan.SlideEffectCounts[i] > 0;
                Dictionary<int, LayerShot> layers = null;
                if (preserveAnimations && hasAnim && animationLayers != null)
                    animationLayers.TryGetValue(i + 1, out layers);
                if (preserveAnimations && hasAnim && layers != null && layers.Count > 0)
                {
                    if (TryApplyShapeMode(pkg, scan, i, layers, keepTransitions, stats))
                    {
                        if (progress != null)
                            progress(new ProgressInfo(60 + (i + 1) * 35 / Math.Max(1, count), "重建",
                                "已保留第 " + (i + 1) + "/" + count + " 页的动画（逐形状图片化）"));
                        continue;
                    }
                    stats.ShapeFallback++;
                    stats.Warnings.Add("第 " + (i + 1) + " 页动画引用了文本段落/图表内部元素或形状导出失败，已退回整页图片（动画不保留）。");
                }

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
                // 先找出要保留的“交互内容”：音频/视频对象（保留原图标，点击可播放）
                // 与带超链接的形状（按原位置生成透明热区，点击仍可跳转）。
                List<XElement> keepMedia = new List<XElement>();
                List<XElement> hotspots = new List<XElement>();
                int mediaKept = 0, linksKept = 0, skipped = 0;
                foreach (XElement child in spTree.Elements())
                {
                    string ln = child.Name.LocalName;
                    if (ln == "nvGrpSpPr" || ln == "grpSpPr") continue;
                    if (ln == "pic" && IsMediaObject(child))
                    {
                        keepMedia.Add(new XElement(child));
                        mediaKept++;
                        continue;
                    }
                    if (ln == "grpSp")
                    {
                        foreach (XElement d in child.Descendants())
                            if (d.Name.LocalName == "audioFile" || d.Name.LocalName == "videoFile") { skipped++; break; }
                        continue;
                    }
                    XElement xfrm = FirstOwnXfrm(child);
                    if (xfrm == null) continue;
                    List<XElement> links = new List<XElement>();
                    foreach (XElement h in child.Descendants())
                    {
                        if (h.Name.LocalName != "hlinkClick") continue;
                        if (h.Attribute(Ox.R + "id") == null && h.Attribute("action") == null) continue;
                        bool dup = false;
                        foreach (XElement l in links)
                        {
                            if ((string)l.Attribute(Ox.R + "id") == (string)h.Attribute(Ox.R + "id") &&
                                (string)l.Attribute("action") == (string)h.Attribute("action")) { dup = true; break; }
                        }
                        if (!dup) links.Add(h);
                    }
                    foreach (XElement l in links)
                    {
                        hotspots.Add(CreateHotspot(xfrm, l, "PPTUOS 链接热区"));
                        linksKept++;
                    }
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

                // 把保留的音频/视频与超链接热区叠在整页图片之上（热区放最后，确保点击命中）
                int nextShapeId = 3;
                Dictionary<int, int> mediaIdMap = new Dictionary<int, int>();
                foreach (XElement e in keepMedia)
                {
                    XElement cnv = e.Descendants().FirstOrDefault(x => x.Name.LocalName == "cNvPr");
                    if (cnv != null)
                    {
                        int oldId;
                        if (int.TryParse((string)cnv.Attribute("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out oldId) && !mediaIdMap.ContainsKey(oldId))
                            mediaIdMap[oldId] = nextShapeId;
                        cnv.SetAttributeValue("id", (nextShapeId++).ToString(CultureInfo.InvariantCulture));
                    }
                    foreach (XElement ph in e.Descendants().Where(x => x.Name.LocalName == "ph").ToList()) ph.Remove();
                    spTree.Add(e);
                }
                foreach (XElement h in hotspots)
                {
                    XElement cnv = h.Descendants().FirstOrDefault(x => x.Name.LocalName == "cNvPr");
                    if (cnv != null) cnv.SetAttributeValue("id", (nextShapeId++).ToString(CultureInfo.InvariantCulture));
                    spTree.Add(h);
                }

                // 动画时间轴：若页面只有媒体播放时序（目标全是保留下来的音频/视频），保留它，
                // 这样自动播放/点击播放仍然可用；其它情况（引用了已删除的形状）必须删除。
                // 切换效果不引用形状，按 keepTransitions 保留。
                bool timingOnlyMedia = preserveAnimations && HasOnlyMediaTiming(scan, i, mediaIdMap);
                List<XElement> removeRoot = new List<XElement>();
                foreach (XElement child in doc.Root.Elements())
                {
                    string ln = child.Name.LocalName;
                    if (ln == "timing")
                    {
                        if (!timingOnlyMedia) removeRoot.Add(child);
                    }
                    else if (ln == "transition")
                    {
                        if (keepTransitions) stats.TransitionsKept++;
                        else removeRoot.Add(child);
                    }
                }
                // 保留媒体时序时，形状 id 已重排，把 timing 里的 spid 一起改成新 id。
                if (timingOnlyMedia)
                {
                    foreach (XElement tgt in doc.Root.Descendants())
                    {
                        if (tgt.Name.LocalName != "spTgt") continue;
                        XAttribute spid = tgt.Attribute("spid");
                        if (spid == null) continue;
                        int oldId;
                        if (int.TryParse(spid.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out oldId) && mediaIdMap.ContainsKey(oldId))
                            spid.Value = mediaIdMap[oldId].ToString(CultureInfo.InvariantCulture);
                    }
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
                stats.MediaKept += mediaKept;
                stats.LinksKept += linksKept;
                stats.InteractiveSkipped += skipped;
                if (skipped > 0)
                    stats.Warnings.Add("第 " + (i + 1) + " 页有 " + skipped + " 个音频/视频位于组合形状内，未能保留（组合已被整页图片覆盖）。");

                if (progress != null)
                    progress(new ProgressInfo(60 + (i + 1) * 35 / Math.Max(1, count), "重建",
                        "已固化第 " + (i + 1) + "/" + count + " 页"));
            }
            return stats;
        }

        /// <summary>
        /// 逐形状图片化：把每个顶层形状换成同 id、同位置尺寸的图片，保留 p:timing（动画/出场顺序）与 p:transition。
        /// 任一形状无法映射（组合内部动画、文本段落/图表内部引用、缺少导出图）时返回 false，由调用方退回整页图片。
        /// </summary>
        private static bool TryApplyShapeMode(Package pkg, ScanResult scan, int slideIndex,
            Dictionary<int, LayerShot> layers, bool keepTransitions, FlattenStats stats)
        {
            string slidePart = scan.SlideParts[slideIndex];
            string xml = pkg.GetText(slidePart);
            if (string.IsNullOrEmpty(xml)) return false;
            XDocument doc;
            try { doc = Ox.LoadXml(xml); }
            catch { return false; }
            XElement cSld = doc.Root.Element(Ox.P + "cSld");
            if (cSld == null) return false;
            XElement spTree = cSld.Element(Ox.P + "spTree");
            if (spTree == null) return false;

            XElement timing = doc.Root.Elements().FirstOrDefault(x => x.Name.LocalName == "timing");
            if (timing == null) return false;

            // 段落级/图表内部动画（txEl、graphicEl）无法用整形状图片保留
            foreach (XElement d in timing.Descendants())
            {
                string ln = d.Name.LocalName;
                if (ln == "txEl" || ln == "graphicEl") return false;
            }

            List<XElement> top = new List<XElement>();
            HashSet<int> topIds = new HashSet<int>();
            HashSet<int> mediaIds = new HashSet<int>();
            if (!CollectTopShapes(spTree, top, topIds, mediaIds)) return false;

            // 动画目标必须都是顶层形状或保留的媒体对象（组合内部形状会失败）
            HashSet<int> targets = slideIndex < scan.SlideAnimTargets.Count
                ? scan.SlideAnimTargets[slideIndex] : new HashSet<int>();
            foreach (int t in targets)
                if (!topIds.Contains(t)) return false;

            // 只把“含文字的形状 / 表格 / 图表”换成图片：这些内容依赖本机字体，必须在 Windows 上
            // 烘焙成像素；纯图形、图片、音视频对象一律保持矢量原样（样式、旋转、增强属性都不丢，
            // 而且动画 spid 不变）。无法安全映射的页面返回 false，由调用方退回整页图片。
            if (layers == null) layers = new Dictionary<int, LayerShot>();
            List<XElement> toRaster = new List<XElement>();
            foreach (XElement child in top)
            {
                int id = ShapeId(child);
                if (id < 0) return false;
                if (mediaIds.Contains(id)) continue;
                if (!NeedsRasterize(child)) continue;
                XElement xfrmCheck = FirstOwnXfrm(child);
                if (xfrmCheck == null) return false;
                if (IsRotatedOrFlipped(xfrmCheck)) return false;   // 旋转/翻转形状的裁剪框与视觉框不一致，退回整页
                LayerShot layerCheck;
                if (!layers.TryGetValue(id, out layerCheck) || layerCheck == null || !File.Exists(layerCheck.Path)) return false;
                toRaster.Add(child);
            }

            string relsPart = SlideRelsPath(slidePart);
            XDocument rels = LoadOrCreateRels(pkg, relsPart);
            List<KeyValuePair<XElement, XElement>> replacements = new List<KeyValuePair<XElement, XElement>>();
            foreach (XElement child in toRaster)
            {
                int id = ShapeId(child);
                LayerShot layer = layers[id];
                XElement cnv = child.Descendants().First(x => x.Name.LocalName == "cNvPr");
                string name = (string)cnv.Attribute("name") ?? ("形状 " + id);
                string mediaName = NextMediaName(pkg, "ppt/media/pptuos_sh" + (slideIndex + 1) + "_" + id + ".png");
                pkg.SetBytes(mediaName, File.ReadAllBytes(layer.Path));
                string rid = NextRelId(rels);
                rels.Root.Add(new XElement(Ox.Rel + "Relationship",
                    new XAttribute("Id", rid),
                    new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"),
                    new XAttribute("Target", "../media/" + Path.GetFileName(mediaName))));
                // 几何直接用叠加层的裁剪矩形（磅 → EMU），与 PowerPoint 渲染时的位置一致
                XElement aXfrm = new XElement(Ox.A + "xfrm",
                    new XElement(Ox.A + "off",
                        new XAttribute("x", ((long)Math.Round(layer.LeftPt * 12700.0)).ToString(CultureInfo.InvariantCulture)),
                        new XAttribute("y", ((long)Math.Round(layer.TopPt * 12700.0)).ToString(CultureInfo.InvariantCulture))),
                    new XElement(Ox.A + "ext",
                        new XAttribute("cx", ((long)Math.Round(layer.WidthPt * 12700.0)).ToString(CultureInfo.InvariantCulture)),
                        new XAttribute("cy", ((long)Math.Round(layer.HeightPt * 12700.0)).ToString(CultureInfo.InvariantCulture))));
                XElement hlink = cnv.Element(Ox.A + "hlinkClick");
                XElement pic = new XElement(Ox.P + "pic",
                    new XElement(Ox.P + "nvPicPr",
                        new XElement(Ox.P + "cNvPr",
                            new XAttribute("id", id.ToString(CultureInfo.InvariantCulture)),
                            new XAttribute("name", name),
                            hlink != null ? new XElement(hlink) : null),
                        new XElement(Ox.P + "cNvPicPr"),
                        new XElement(Ox.P + "nvPr")),
                    new XElement(Ox.P + "blipFill",
                        new XElement(Ox.A + "blip", new XAttribute(Ox.R + "embed", rid)),
                        new XElement(Ox.A + "stretch", new XElement(Ox.A + "fillRect"))),
                    new XElement(Ox.P + "spPr",
                        aXfrm,
                        new XElement(Ox.A + "prstGeom", new XAttribute("prst", "rect"), new XElement(Ox.A + "avLst"))));
                replacements.Add(new KeyValuePair<XElement, XElement>(child, pic));
            }

            // 原地替换，保持原有 z 序与 spid 不变
            foreach (KeyValuePair<XElement, XElement> kv in replacements)
                kv.Key.ReplaceWith(kv.Value);

            if (keepTransitions) stats.TransitionsKept++;
            else
                foreach (XElement t in doc.Root.Elements().Where(x => x.Name.LocalName == "transition").ToList())
                    t.Remove();

            // 与整页模式一致：清掉 cSld 里除 spTree/bg/clrMapOvr 之外的内容
            List<XElement> removeC = new List<XElement>();
            foreach (XElement child in cSld.Elements())
            {
                string ln = child.Name.LocalName;
                if (ln == "spTree" || ln == "bg" || ln == "clrMapOvr") continue;
                removeC.Add(child);
            }
            foreach (XElement e in removeC) e.Remove();

            pkg.SetText(relsPart, Ox.ToXmlString(rels));
            pkg.SetText(slidePart, Ox.ToXmlString(doc));
            stats.SlidesReplaced++;
            stats.ShapeSlides++;
            stats.MediaAdded += replacements.Count;
            return true;
        }

        /// <summary>收集 spTree 顶层形状（跳过 nvGrpSpPr/grpSpPr），记录 id 与媒体对象 id。id 异常返回 false。</summary>
        private static bool CollectTopShapes(XElement spTree, List<XElement> top, HashSet<int> ids, HashSet<int> mediaIds)
        {
            foreach (XElement child in spTree.Elements())
            {
                string ln = child.Name.LocalName;
                if (ln == "nvGrpSpPr" || ln == "grpSpPr") continue;
                int id = ShapeId(child);
                if (id < 0) return false;
                top.Add(child);
                ids.Add(id);
                if (ln == "pic" && IsMediaObject(child)) mediaIds.Add(id);
            }
            return true;
        }

        private static int ShapeId(XElement shape)
        {
            XElement cnv = shape.Descendants().FirstOrDefault(x => x.Name.LocalName == "cNvPr");
            if (cnv == null) return -1;
            int id;
            return int.TryParse((string)cnv.Attribute("id") ?? "", out id) ? id : -1;
        }

        /// <summary>
        /// 为“保留页内动画”的页面生成叠加层渲染任务：幻灯片序号(1 起) → 需要烘焙成图片的顶层形状 id。
        /// 只包含含文字的形状、表格/图表；纯图形/图片保持矢量原样（样式与动画都不受影响）。
        /// 返回 null 表示没有需要处理的页面。
        /// </summary>
        public static Dictionary<int, List<int>> BuildShapeJobs(Package pkg, ScanResult scan)
        {
            if (pkg == null || scan == null) return null;
            Dictionary<int, List<int>> jobs = new Dictionary<int, List<int>>();
            for (int i = 0; i < scan.SlideParts.Count; i++)
            {
                if (i >= scan.SlideEffectCounts.Count || scan.SlideEffectCounts[i] <= 0) continue;
                List<int> ids = RasterizableIds(pkg, scan.SlideParts[i]);
                if (ids == null || ids.Count == 0) continue;
                jobs[i + 1] = ids;
            }
            return jobs.Count == 0 ? null : jobs;
        }

        /// <summary>列出该页需要栅格化的顶层形状 id；null 表示该页不适合逐形状处理。</summary>
        private static List<int> RasterizableIds(Package pkg, string slidePart)
        {
            string xml = pkg.GetText(slidePart);
            if (string.IsNullOrEmpty(xml)) return null;
            XDocument doc;
            try { doc = Ox.LoadXml(xml); }
            catch { return null; }
            if (doc.Root.Elements().FirstOrDefault(x => x.Name.LocalName == "timing") == null) return null;
            XElement cSld = doc.Root.Element(Ox.P + "cSld");
            XElement spTree = cSld == null ? null : cSld.Element(Ox.P + "spTree");
            if (spTree == null) return null;
            List<int> ids = new List<int>();
            foreach (XElement child in spTree.Elements())
            {
                string ln = child.Name.LocalName;
                if (ln == "nvGrpSpPr" || ln == "grpSpPr") continue;
                int id = ShapeId(child);
                if (id < 0) return null;
                if (ln == "pic" && IsMediaObject(child)) continue;
                if (!NeedsRasterize(child)) continue;
                if (ln == "grpSp") return null;
                XElement xfrm = FirstOwnXfrm(child);
                if (xfrm == null) return null;
                if (IsRotatedOrFlipped(xfrm)) return null;
                ids.Add(id);
            }
            return ids;
        }

        /// <summary>该形状是否需要烘焙成图片：含文字的形状、表格/图表/SmartArt（graphicFrame）。</summary>
        private static bool NeedsRasterize(XElement shape)
        {
            if (shape.Name.LocalName == "graphicFrame") return true;
            return HasText(shape);
        }

        /// <summary>形状（含表格单元格）里是否含文字 run（a:t）。</summary>
        private static bool HasText(XElement shape)
        {
            foreach (XElement d in shape.Descendants())
                if (d.Name.LocalName == "t" && d.Name.Namespace == Ox.A) return true;
            return false;
        }

        /// <summary>形状是否带旋转或翻转（EMF 导出会烘焙这些变换，放进带 rot 的图片会二次变换）。</summary>
        private static bool IsRotatedOrFlipped(XElement xfrm)
        {
            XAttribute rot = xfrm.Attribute("rot");
            if (rot != null && rot.Value != "0") return true;
            XAttribute fh = xfrm.Attribute("flipH");
            if (fh != null && fh.Value == "1") return true;
            XAttribute fv = xfrm.Attribute("flipV");
            if (fv != null && fv.Value == "1") return true;
            return false;
        }

        /// <summary>判断 p:pic 是否是音频/视频对象（nvPr 下含 a:audioFile / a:videoFile）。</summary>
        private static bool IsMediaObject(XElement pic)
        {
            foreach (XElement d in pic.Descendants())
            {
                string ln = d.Name.LocalName;
                if (ln == "audioFile" || ln == "videoFile") return true;
            }
            return false;
        }

        /// <summary>取形状自身的 a:xfrm（同时含 off/ext，可定位）；组合形状的 xfrm 只有 chOff/chExt，返回 null。</summary>
        private static XElement FirstOwnXfrm(XElement shape)
        {
            foreach (XElement e in shape.Descendants())
            {
                if (e.Name.LocalName != "xfrm") continue;
                if (e.Element(Ox.A + "off") != null && e.Element(Ox.A + "ext") != null) return e;
            }
            return null;
        }

        /// <summary>生成一个覆盖原形状位置、完全透明的矩形热区，继承原超链接（r:id / action）。</summary>
        private static XElement CreateHotspot(XElement xfrm, XElement link, string name)
        {
            XElement off = xfrm.Element(Ox.A + "off");
            XElement ext = xfrm.Element(Ox.A + "ext");
            XElement h = new XElement(Ox.A + "hlinkClick");
            foreach (XAttribute a in link.Attributes())
            {
                if (a.IsNamespaceDeclaration) continue;
                h.SetAttributeValue(a.Name, a.Value);
            }
            return new XElement(Ox.P + "sp",
                new XElement(Ox.P + "nvSpPr",
                    new XElement(Ox.P + "cNvPr", new XAttribute("id", "0"), new XAttribute("name", name), h),
                    new XElement(Ox.P + "cNvSpPr"),
                    new XElement(Ox.P + "nvPr")),
                new XElement(Ox.P + "spPr",
                    new XElement(Ox.A + "xfrm",
                        new XElement(Ox.A + "off", off.Attributes()),
                        new XElement(Ox.A + "ext", ext.Attributes())),
                    new XElement(Ox.A + "prstGeom", new XAttribute("prst", "rect"), new XElement(Ox.A + "avLst")),
                    new XElement(Ox.A + "noFill"),
                    new XElement(Ox.A + "ln", new XElement(Ox.A + "noFill"))),
                new XElement(Ox.P + "txBody",
                    new XElement(Ox.A + "bodyPr"),
                    new XElement(Ox.A + "lstStyle"),
                    new XElement(Ox.A + "p")));
        }

        /// <summary>判断该页 p:timing 引用的形状是否全部是保留下来的音频/视频对象（即只有媒体播放时序）。</summary>
        private static bool HasOnlyMediaTiming(ScanResult scan, int slideIndex, Dictionary<int, int> mediaIdMap)
        {
            if (slideIndex < 0 || slideIndex >= scan.SlideAnimTargets.Count) return false;
            HashSet<int> targets = scan.SlideAnimTargets[slideIndex];
            if (targets == null || targets.Count == 0) return false;
            foreach (int t in targets)
            {
                if (!mediaIdMap.ContainsKey(t)) return false;
            }
            return true;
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
