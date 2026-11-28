using System;
using System.Collections.Generic;
using System.Text;

namespace PPTUOS
{
    /// <summary>处理模式。</summary>
    public enum FixMode
    {
        Diagnose = 0,   // 仅诊断
        Flatten = 1,    // 排版固化（渲染为整页图片）
        Remap = 2,      // 字体映射（纯 OOXML 改写，可编辑）
        FontPack = 3,   // 生成 UOS 字体安装包
        EmbedFonts = 4  // 字体嵌入（PowerPoint 原生把字体写进 PPT，文字仍可编辑）
    }

    /// <summary>一次处理选项。所有字段对四种模式共用，按模式取用。</summary>
    public sealed class FixOptions
    {
        public FixMode Mode = FixMode.Diagnose;
        public string OutputDir;              // null = 源文件所在目录
        public string OutputSuffix = "_UOS";  // 输出文件名后缀
        public int Dpi = 220;                 // Flatten：渲染 DPI
        public bool JpegQualityMode;          // Flatten：true 用 JPG（体积小）
        public int JpegQuality = 92;
        public bool BackupEditable = true;    // Flatten：另存原始可编辑副本
        public bool ExportPdf;                // Flatten：同时导出 PDF
        public bool KeepTransitions = true;   // Flatten：保留每页切换效果（不依赖形状，安全）
        public bool PreserveAnimations = true; // Flatten：逐形状转图片，保留页内动画与出场顺序
        public bool ExportVideo;              // Flatten：同时导出 MP4（完整保留切换/动画/音频）
        public bool FixLineSpacing = true;    // Remap：固定磅值行距 -> 倍数行距
        public bool LockAutoFit = true;       // Remap：spAutoFit -> noAutofit
        public string SingleFamily;           // Remap：全文统一到该字体（null/空=按映射表）
        public string MappingPath;            // 自定义映射 JSON（null=内置）
        public string UosFontListPath;        // 自定义 UOS 字体清单 txt（null=内置）
        public bool FontPackAll;              // FontPack：包含全部字体（false=仅缺失字体）
        public bool EmbedFallbackRemap;       // EmbedFonts：PowerPoint 不允许嵌入的字体，自动映射为 UOS 可用字体

        public FixOptions Clone()
        {
            return (FixOptions)this.MemberwiseClone();
        }

        public static string ModeName(FixMode m)
        {
            switch (m)
            {
                case FixMode.Flatten: return "排版固化";
                case FixMode.Remap: return "字体映射";
                case FixMode.FontPack: return "字体随行包";
                case FixMode.EmbedFonts: return "字体嵌入";
                default: return "诊断";
            }
        }
    }

    /// <summary>进度回调（后台线程触发，GUI 需 Invoke 回 UI 线程）。</summary>
    public sealed class ProgressInfo
    {
        public int Percent;      // 0..100，负值表示不确定进度
        public string Stage;     // 阶段名，如 "渲染"
        public string Message;   // 一行可显示文本

        public ProgressInfo() { Percent = -1; Stage = ""; Message = ""; }
        public ProgressInfo(int percent, string stage, string message)
        {
            Percent = percent; Stage = stage ?? ""; Message = message ?? "";
        }
        public override string ToString()
        {
            return Percent >= 0 ? ("[" + Percent + "%] " + Message) : Message;
        }
    }

    /// <summary>单个字体的扫描结果。</summary>
    public sealed class FontUsage
    {
        public string Typeface = "";
        public int Count;                       // 出现次数（属性命中数）
        public bool InTheme;                    // 是否出现在主题字体方案
        public bool InDefaultTextStyle;         // 是否出现在 presentation.xml defaultTextStyle
        public List<string> Categories = new List<string>(); // latin/ea/cs/sym/font-script/chart/diagram
        public List<string> Parts = new List<string>();      // 出现位置摘要（最多 5 条）
        public bool AvailableOnUos;
        public string ReplaceWith = "";         // 建议替换字体（空=无建议）
        public string Risk = "low";             // high / medium / low
        public string Note = "";

        public bool IsHighRisk { get { return Risk == "high"; } }

        public string RiskName
        {
            get
            {
                switch (Risk) { case "high": return "高"; case "medium": return "中"; default: return "低"; }
            }
        }
    }

    /// <summary>诊断/处理报告，GUI 表格与文本/HTML 导出共用。</summary>
    public sealed class FixReport
    {
        public string FileName = "";
        public List<FontUsage> Fonts = new List<FontUsage>();
        public List<string> MissingOnUos = new List<string>();
        public Dictionary<string, string> AppliedMappings = new Dictionary<string, string>();
        public int SlidesTotal;
        public int SlidesFlattened;
        public int SlidesFallback;
        public int FixedLineSpacing;            // 扫描到的固定磅值行距处数（串行风险）
        public int AutoFitCount;                // 扫描到的自动调整文本框处数（错位风险）
        public int MediaObjects;                // 扫描到的音频/视频对象数（排版固化会保留图标与点击播放）
        public int Hyperlinks;                  // 扫描到的超链接处数（排版固化为透明热区）
        public List<string> EmbeddedFonts = new List<string>();   // EmbedFonts：已嵌入 PPT 的字体
        public List<string> NotEmbeddedFonts = new List<string>(); // EmbedFonts：PowerPoint 不允许嵌入的字体
        public int TransitionSlides;            // 扫描到的含切换效果的页数
        public int AnimatedSlides;              // 扫描到的含页内动画的页数
        public int AnimationEffects;            // 扫描到的页内动画效果个数
        public int SlidesAnimKept;              // 排版固化时保留动画的页数（逐形状图片化或字体映射）
        public int SlidesAnimFallback;          // 含动画但无法保留、退回整页图片的页数
        public int ShapeFlattenedSlides;        // 逐形状图片化的页数（保留动画且视觉一致）
        public long OutputBytes;
        public string SlideSize = "";           // "16:9 (13.333in x 7.5in)"
        public string OfficeHost = "";          // "PowerPoint 16.0" / "WPS" / ""
        public string UosFontListSource = "";   // "内置清单" / 文件名
        public List<string> Notes = new List<string>();

        public int HighRiskCount
        {
            get { int n = 0; foreach (FontUsage f in Fonts) if (f.Risk == "high") n++; return n; }
        }

        /// <summary>纯文本报告：可直接复制到邮件/微信。</summary>
        public string ToPlainText()
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("PPT 跨平台兼容性报告（Windows → 统信 UOS）");
            sb.AppendLine("================================================");
            sb.AppendLine("文件：" + FileName);
            if (!string.IsNullOrEmpty(OfficeHost)) sb.AppendLine("渲染引擎：" + OfficeHost);
            if (!string.IsNullOrEmpty(SlideSize)) sb.AppendLine("页面：" + SlideSize);
            if (SlidesTotal > 0) sb.AppendLine("页数：" + SlidesTotal);
            if (MediaObjects > 0 || Hyperlinks > 0)
                sb.AppendLine("音频/视频：" + MediaObjects + " 个    超链接：" + Hyperlinks + " 处");
            if (TransitionSlides > 0 || AnimatedSlides > 0 || AnimationEffects > 0)
                sb.AppendLine("切换效果：" + TransitionSlides + " 页    页内动画：" + AnimatedSlides + " 页（" + AnimationEffects + " 个效果）");
            sb.AppendLine("字体种类：" + Fonts.Count + "    高风险字体：" + HighRiskCount);
            if (EmbeddedFonts.Count > 0)
                sb.AppendLine("已嵌入字体：" + EmbeddedFonts.Count + " 种（" + string.Join("、", EmbeddedFonts.ToArray()) + "）");
            if (NotEmbeddedFonts.Count > 0)
                sb.AppendLine("未能嵌入字体：" + NotEmbeddedFonts.Count + " 种（" + string.Join("、", NotEmbeddedFonts.ToArray()) + "）");
            sb.AppendLine();

            if (Fonts.Count == 0)
            {
                sb.AppendLine("未在演示文稿中发现显式字体声明。");
            }
            else
            {
                sb.AppendLine("【字体清单】（UOS 是否可用 / 建议替换 / 风险）");
                List<FontUsage> sorted = new List<FontUsage>(Fonts);
                sorted.Sort(delegate (FontUsage a, FontUsage b)
                {
                    int ra = a.Risk == "high" ? 0 : (a.Risk == "medium" ? 1 : 2);
                    int rb = b.Risk == "high" ? 0 : (b.Risk == "medium" ? 1 : 2);
                    if (ra != rb) return ra.CompareTo(rb);
                    return b.Count.CompareTo(a.Count);
                });
                foreach (FontUsage f in sorted)
                {
                    string avail = f.AvailableOnUos ? "可用" : "缺失";
                    string rep = string.IsNullOrEmpty(f.ReplaceWith) ? "-" : f.ReplaceWith;
                    sb.AppendLine(string.Format("  {0,-24} {1,-6} 出现 {2,4} 次  {3,-4} 建议：{4}",
                        f.Typeface, avail, f.Count, f.RiskName, rep));
                    if (!string.IsNullOrEmpty(f.Note)) sb.AppendLine("      注：" + f.Note);
                }
                sb.AppendLine();
            }

            if (MissingOnUos.Count > 0)
            {
                sb.AppendLine("【UOS 上会缺字体的名称】");
                foreach (string m in MissingOnUos) sb.AppendLine("  - " + m);
                sb.AppendLine();
            }

            if (AppliedMappings.Count > 0)
            {
                sb.AppendLine("【已应用的字体替换】");
                foreach (KeyValuePair<string, string> kv in AppliedMappings)
                    sb.AppendLine("  " + kv.Key + "  ->  " + kv.Value);
                sb.AppendLine();
            }

            if (SlidesTotal > 0)
            {
                sb.AppendLine("【处理结果】");
                sb.AppendLine("  总页数：" + SlidesTotal + "，已处理：" + SlidesFlattened +
                              (SlidesFallback > 0 ? "，未处理（保留原页）：" + SlidesFallback : ""));
                if (SlidesAnimKept > 0 || SlidesAnimFallback > 0)
                    sb.AppendLine("  保留动画页：" + SlidesAnimKept +
                                  (SlidesAnimFallback > 0 ? "，动画无法保留（整页图片）：" + SlidesAnimFallback : ""));
                if (OutputBytes > 0) sb.AppendLine("  输出体积：" + FormatBytes(OutputBytes));
                sb.AppendLine();
            }

            if (Notes.Count > 0)
            {
                sb.AppendLine("【注意】");
                foreach (string n in Notes) sb.AppendLine("  * " + n);
                sb.AppendLine();
            }

            sb.AppendLine("【建议】");
            sb.Append(MakeAdvice());
            return sb.ToString();
        }

        private string MakeAdvice()
        {
            if (HighRiskCount == 0 && MissingOnUos.Count == 0)
                return "未发现高风险字体，可直接拿到 UOS 上打开；如仍有细微差异，建议使用「排版固化」模式输出图片版。";
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("  1) 需要「像素级一致、不需再编辑」：用「排版固化」模式，生成整页图片版 PPT（UOS 上 100% 还原）。");
            sb.AppendLine("  2) 需要「继续编辑」：用「字体映射」把 Windows 字体替换为 UOS 自带开源字体（思源黑体/思源宋体等）。");
            sb.AppendLine("  3) 需要「保留原字体效果」：用「字体随行包」导出字体文件 + 一键安装脚本，在 UOS 上安装后再打开原 PPT。");
            return sb.ToString();
        }

        /// <summary>单文件 HTML 报告（内联 CSS，可直接打印/发送）。</summary>
        public string ToHtml()
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("<!DOCTYPE html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\">");
            sb.AppendLine("<title>PPT 跨平台兼容性报告 - " + HtmlEscape(System.IO.Path.GetFileName(FileName)) + "</title>");
            sb.AppendLine("<style>body{font-family:'Microsoft YaHei','Noto Sans CJK SC',sans-serif;margin:24px;color:#222;background:#fff}" +
                          "h1{font-size:20px;border-bottom:2px solid #2f6feb;padding-bottom:8px}" +
                          "table{border-collapse:collapse;width:100%;margin:12px 0;font-size:13px}" +
                          "th,td{border:1px solid #ddd;padding:6px 10px;text-align:left}" +
                          "th{background:#f3f6fb}tr:nth-child(even){background:#fafbfd}" +
                          ".risk-high{color:#c0392b;font-weight:bold}.risk-medium{color:#b9770e}.risk-low{color:#1e8449}" +
                          ".ok{color:#1e8449}.miss{color:#c0392b;font-weight:bold}" +
                          ".note{background:#fff8e1;border-left:4px solid #f0b429;padding:10px 14px;margin:12px 0}" +
                          ".meta{color:#666;font-size:13px;line-height:1.7}</style></head><body>");
            sb.AppendLine("<h1>PPT 跨平台兼容性报告（Windows → 统信 UOS）</h1>");
            sb.AppendLine("<p class=\"meta\"><b>文件：</b>" + HtmlEscape(System.IO.Path.GetFileName(FileName)) + "<br>");
            if (!string.IsNullOrEmpty(OfficeHost)) sb.AppendLine("<b>渲染引擎：</b>" + HtmlEscape(OfficeHost) + "<br>");
            if (!string.IsNullOrEmpty(SlideSize)) sb.AppendLine("<b>页面：</b>" + HtmlEscape(SlideSize) + "<br>");
            sb.AppendLine("<b>页数：</b>" + SlidesTotal + "　<b>字体种类：</b>" + Fonts.Count +
                          "　<b>高风险：</b>" + HighRiskCount +
                          (MediaObjects > 0 || Hyperlinks > 0
                              ? "　<b>音频/视频：</b>" + MediaObjects + "　<b>超链接：</b>" + Hyperlinks
                              : "") +
                          (TransitionSlides > 0 || AnimatedSlides > 0
                              ? "　<b>切换：</b>" + TransitionSlides + " 页　<b>页内动画：</b>" + AnimatedSlides + " 页（" + AnimationEffects + " 个）"
                              : "") +
                          (EmbeddedFonts.Count > 0 ? "　<b>已嵌入字体：</b>" + EmbeddedFonts.Count + " 种" : "") +
                          (NotEmbeddedFonts.Count > 0 ? "　<b>未能嵌入：</b>" + NotEmbeddedFonts.Count + " 种" : "") + "</p>");

            if (Fonts.Count > 0)
            {
                sb.AppendLine("<h2 style=\"font-size:16px\">字体清单</h2><table><tr><th>字体</th><th>UOS</th><th>出现次数</th><th>位置</th><th>风险</th><th>建议替换</th></tr>");
                List<FontUsage> sorted = new List<FontUsage>(Fonts);
                sorted.Sort(delegate (FontUsage a, FontUsage b) { return b.Count.CompareTo(a.Count); });
                foreach (FontUsage f in sorted)
                {
                    string risk = "risk-" + f.Risk;
                    string avail = f.AvailableOnUos ? "<span class=\"ok\">可用</span>" : "<span class=\"miss\">缺失</span>";
                    string where = f.InTheme ? "主题字体" : "正文/占位符";
                    if (f.InDefaultTextStyle) where += "、默认文本样式";
                    sb.AppendLine("<tr><td>" + HtmlEscape(f.Typeface) + "</td><td>" + avail + "</td><td>" + f.Count +
                                  "</td><td>" + HtmlEscape(where) + "</td><td class=\"" + risk + "\">" + f.RiskName +
                                  "</td><td>" + HtmlEscape(string.IsNullOrEmpty(f.ReplaceWith) ? "-" : f.ReplaceWith) + "</td></tr>");
                }
                sb.AppendLine("</table>");
            }

            if (AppliedMappings.Count > 0)
            {
                sb.AppendLine("<h2 style=\"font-size:16px\">已应用的字体替换</h2><table><tr><th>原字体</th><th>替换为</th></tr>");
                foreach (KeyValuePair<string, string> kv in AppliedMappings)
                    sb.AppendLine("<tr><td>" + HtmlEscape(kv.Key) + "</td><td>" + HtmlEscape(kv.Value) + "</td></tr>");
                sb.AppendLine("</table>");
            }

            if (SlidesTotal > 0)
            {
                sb.AppendLine("<h2 style=\"font-size:16px\">处理结果</h2><p class=\"meta\">总页数 " + SlidesTotal +
                              "，已处理 " + SlidesFlattened +
                              (SlidesFallback > 0 ? "，保留原页 " + SlidesFallback : "") +
                              (SlidesAnimKept > 0 ? "，保留动画页 " + SlidesAnimKept : "") +
                              (SlidesAnimFallback > 0 ? "，动画退回整页图片 " + SlidesAnimFallback : "") +
                              (OutputBytes > 0 ? "　输出体积 " + FormatBytes(OutputBytes) : "") + "</p>");
            }

            if (Notes.Count > 0)
            {
                sb.AppendLine("<div class=\"note\"><b>注意</b><br>");
                foreach (string n in Notes) sb.AppendLine("· " + HtmlEscape(n) + "<br>");
                sb.AppendLine("</div>");
            }

            sb.AppendLine("<h2 style=\"font-size:16px\">建议</h2><p class=\"meta\">" +
                          HtmlEscape(MakeAdvice()).Replace("\n", "<br>") + "</p>");
            sb.AppendLine("</body></html>");
            return sb.ToString();
        }

        public static string FormatBytes(long n)
        {
            if (n < 1024) return n + " B";
            if (n < 1024 * 1024) return (n / 1024.0).ToString("F1") + " KB";
            if (n < 1024L * 1024 * 1024) return (n / 1024.0 / 1024.0).ToString("F1") + " MB";
            return (n / 1024.0 / 1024.0 / 1024.0).ToString("F2") + " GB";
        }

        public static string HtmlEscape(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        }
    }

    /// <summary>单文件处理结果。</summary>
    public sealed class FileResult
    {
        public string SourcePath = "";
        public FixMode Mode;
        public bool Success;
        public string OutputPath;                 // 主产物；诊断模式可为报告文件
        public List<string> ExtraOutputs = new List<string>(); // 备份副本 / PDF / 字体包目录
        public string ErrorMessage;
        public List<string> Warnings = new List<string>();
        public FixReport Report = new FixReport();
        public long ElapsedMs;

        public string StatusText
        {
            get
            {
                if (Success) return "完成";
                if (ErrorMessage == "已取消") return "已取消";
                return "失败：" + (ErrorMessage ?? "未知错误");
            }
        }
    }
}
