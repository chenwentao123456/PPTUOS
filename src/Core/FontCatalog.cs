using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace PPTUOS
{
    /// <summary>一条 Windows 字体 -> UOS 字体映射。</summary>
    public sealed class FontMapEntry
    {
        public string From = "";
        public List<string> To = new List<string>();
        public string Note = "";
        public string Confidence = "medium"; // high / medium / low

        public string ToText
        {
            get { return To.Count == 0 ? "" : string.Join(" / ", To.ToArray()); }
        }
    }

    /// <summary>
    /// 字体映射目录：内置映射表 + UOS 可用字体清单 + 用户自定义覆盖。
    /// 内置数据在 assets\mapping.json / assets\uos_fonts.json 存在并成功解析时会被它们扩展，
    /// 否则使用代码内的兜底数据，保证程序在资源缺失时仍能工作。
    /// </summary>
    public sealed class FontCatalog
    {
        public readonly List<FontMapEntry> Entries = new List<FontMapEntry>();
        public readonly HashSet<string> UosFonts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public string Source = "内置映射表";
        public string UosFontsSource = "内置 UOS 字体清单";
        public string DefaultCjk = "思源黑体";
        public string DefaultLatin = "Liberation Sans";

        private readonly Dictionary<string, FontMapEntry> _byName =
            new Dictionary<string, FontMapEntry>(StringComparer.OrdinalIgnoreCase);

        private static FontCatalog _cachedBuiltin;

        // ------------------------------------------------------------------ 加载
        /// <summary>加载映射目录：mappingPath / uosListPath 为空时用内置资源。</summary>
        public static FontCatalog Load(string mappingPath, string uosListPath, List<string> warnings)
        {
            FontCatalog c = new FontCatalog();
            c.AddBuiltinEntries();
            c.AddBuiltinUosFonts();

            // 资源里的扩展数据（可选，失败不影响兜底）
            LoadMappingInto(c, Resources.Text("mapping.json"), "内置映射表(mapping.json)", warnings);
            LoadUosFontsInto(c, Resources.Text("uos_fonts.json"), "内置 UOS 字体清单(uos_fonts.json)", warnings);

            // 用户自定义映射
            if (!string.IsNullOrEmpty(mappingPath))
            {
                try
                {
                    if (!File.Exists(mappingPath)) throw new FileNotFoundException("文件不存在：" + mappingPath);
                    string text = File.ReadAllText(mappingPath, Encoding.UTF8);
                    c.AddBuiltinEntries(); // 用户表覆盖同名项
                    int n = LoadMappingInto(c, text, "自定义映射(" + Path.GetFileName(mappingPath) + ")", warnings);
                    if (n > 0) c.Source = "用户映射：" + Path.GetFileName(mappingPath);
                }
                catch (Exception ex)
                {
                    if (warnings != null) warnings.Add("读取自定义映射失败，已退回内置映射表：" + ex.Message);
                }
            }

            // 用户提供的 UOS 字体清单（每行一个，来自 check-fonts.sh）
            if (!string.IsNullOrEmpty(uosListPath))
            {
                try
                {
                    if (!File.Exists(uosListPath)) throw new FileNotFoundException("文件不存在：" + uosListPath);
                    string[] lines = File.ReadAllLines(uosListPath, Encoding.UTF8);
                    int n = 0;
                    foreach (string raw in lines)
                    {
                        string name = CleanName(raw);
                        if (name.Length == 0) continue;
                        c.UosFonts.Add(name);
                        n++;
                    }
                    if (n > 0) c.UosFontsSource = "本机清单：" + Path.GetFileName(uosListPath) + "（" + n + " 项）";
                }
                catch (Exception ex)
                {
                    if (warnings != null) warnings.Add("读取 UOS 字体清单失败，已退回内置清单：" + ex.Message);
                }
            }

            c.Reindex();
            return c;
        }

        /// <summary>内置兜底映射（资源缺失时使用）。</summary>
        public static FontCatalog Builtin()
        {
            if (_cachedBuiltin != null) return _cachedBuiltin;
            List<string> ignored = new List<string>();
            FontCatalog c = Load(null, null, ignored);
            _cachedBuiltin = c;
            return c;
        }

        private void Reindex()
        {
            _byName.Clear();
            foreach (FontMapEntry e in Entries)
            {
                string key = Normalize(e.From);
                if (key.Length == 0) continue;
                _byName[key] = e;
            }
            // 默认中文字体：优先微软雅黑映射的第一个目标
            FontMapEntry yahei;
            if (_byName.TryGetValue(Normalize("微软雅黑"), out yahei) && yahei.To.Count > 0)
                DefaultCjk = yahei.To[0];
            // 默认西文字体
            FontMapEntry arial;
            if (_byName.TryGetValue(Normalize("Arial"), out arial) && arial.To.Count > 0)
                DefaultLatin = arial.To[0];
        }

        // ------------------------------------------------------------------ 查询
        public static string Normalize(string name)
        {
            if (string.IsNullOrEmpty(name)) return "";
            StringBuilder sb = new StringBuilder(name.Length);
            bool lastSpace = false;
            foreach (char ch in name.Trim())
            {
                if (ch == ' ' || ch == '\t')
                {
                    if (!lastSpace && sb.Length > 0) sb.Append(' ');
                    lastSpace = true;
                }
                else
                {
                    sb.Append(char.ToLowerInvariant(ch));
                    lastSpace = false;
                }
            }
            return sb.ToString().Trim();
        }

        /// <summary>该字体是否可直接在 UOS 上使用（含 fontconfig 度量兼容替代）。</summary>
        public bool AvailableOnUos(string name)
        {
            bool metric;
            return AvailableOnUos(name, out metric);
        }

        public bool AvailableOnUos(string name, out bool metricCompat)
        {
            metricCompat = false;
            string n = Normalize(name);
            if (n.Length == 0) return true;
            if (UosFonts.Contains(n)) return true;
            string alias;
            if (_uosAliases.TryGetValue(n, out alias) && UosFonts.Contains(Normalize(alias))) return true;
            if (IsMetricCompatibleLatin(n)) { metricCompat = true; return true; }
            return false;
        }

        public bool HasMapping(string name)
        {
            return _byName.ContainsKey(Normalize(name));
        }

        public FontMapEntry GetEntry(string name)
        {
            FontMapEntry e;
            if (_byName.TryGetValue(Normalize(name), out e)) return e;
            return null;
        }

        /// <summary>建议替换字体（第一个候选），无映射时返回空串。</summary>
        public string ChooseReplacement(string name)
        {
            FontMapEntry e = GetEntry(name);
            if (e == null || e.To.Count == 0) return "";
            return e.To[0];
        }

        public List<string> Candidates(string name)
        {
            FontMapEntry e = GetEntry(name);
            if (e == null) return new List<string>();
            return new List<string>(e.To);
        }

        /// <summary>中文字体（CJK）判断：名字含中文、或属于已知 CJK 字体、或映射目标含中文。</summary>
        public static bool IsCjkFontName(string name)
        {
            if (string.IsNullOrEmpty(name)) return false;
            foreach (char c in name)
                if (c >= 0x2E80 && c <= 0x9FFF) return true;
            string n = Normalize(name);
            foreach (string cjk in _cjkLatinNames)
                if (string.Equals(cjk, n, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        public static bool IsMetricCompatibleLatin(string normalizedName)
        {
            string n = Normalize(normalizedName);
            return _metricCompat.Contains(n);
        }

        public static bool IsSymbolFont(string name)
        {
            return _symbolFonts.Contains(Normalize(name));
        }

        // ------------------------------------------------------------------ 内置数据
        private void AddBuiltinEntries()
        {
            if (Entries.Count > 0) return;
            string[] table = new string[]
            {
                // ---- 中文 ----
                "微软雅黑|思源黑体;Noto Sans CJK SC;文泉驿微米黑|high|同为无衬线黑体，字宽接近，替换后观感变化小",
                "Microsoft YaHei|思源黑体;Noto Sans CJK SC|high|同上",
                "Microsoft YaHei UI|思源黑体;Noto Sans CJK SC|high|同上",
                "微软雅黑 Light|思源黑体 Light;思源黑体|medium|细体优先，缺失时回落思源黑体",
                "Microsoft YaHei Light|思源黑体 Light;思源黑体|medium|同上",
                "Microsoft JhengHei|Noto Sans CJK TC|high|繁体黑体",
                "微軟正黑體|Noto Sans CJK TC|high|繁体黑体",
                "宋体|思源宋体;Noto Serif CJK SC;方正书宋|high|衬线宋体，保持字形风格；宋体是“串行”重灾区",
                "SimSun|思源宋体;Noto Serif CJK SC|high|同上",
                "新宋体|思源宋体|high|同上",
                "NSimSun|思源宋体|high|同上",
                "宋体-方正超大字符集|思源宋体|medium|生僻字较多的旧版宋体",
                "黑体|思源黑体;文泉驿正黑|high|无衬线黑体",
                "SimHei|思源黑体;文泉驿正黑|high|同上",
                "楷体|方正楷体;AR PL UKai CN;Noto Serif CJK SC|medium|UOS 未必自带楷体，缺失时回落宋体",
                "KaiTi|方正楷体;AR PL UKai CN|medium|同上",
                "楷体_GB2312|方正楷体|medium|同上",
                "华文楷体|方正楷体|medium|同上",
                "STKaiti|方正楷体|medium|同上",
                "仿宋|方正仿宋;Noto Serif CJK SC|medium|仿宋体型较窄，替换后行宽会变化",
                "FangSong|方正仿宋|medium|同上",
                "仿宋_GB2312|方正仿宋|medium|同上",
                "华文仿宋|方正仿宋|medium|同上",
                "STFangsong|方正仿宋|medium|同上",
                "等线|思源黑体;Noto Sans CJK SC|high|Office 默认中文字体，缺字最常见",
                "DengXian|思源黑体;Noto Sans CJK SC|high|同上",
                "等线 Light|思源黑体 Light;思源黑体|medium|细体优先",
                "等线 Light|思源黑体|medium|细体",
                "隶书|思源黑体|low|书法体，UOS 无等价字体，建议排版固化",
                "LiSu|思源黑体|low|同上",
                "幼圆|文泉驿微米黑;思源黑体|low|圆体，UOS 无等价字体",
                "YouYuan|文泉驿微米黑|low|同上",
                "华文细黑|思源黑体|medium|黑体族",
                "STXihei|思源黑体|medium|同上",
                "华文中宋|思源宋体|medium|宋体族",
                "STZhongsong|思源宋体|medium|同上",
                "华文宋体|思源宋体|medium|宋体族",
                "华文彩云|思源黑体|low|装饰字体，建议固化",
                "方正舒体|文泉驿微米黑|low|装饰字体，建议固化",
                "FZShuTi|文泉驿微米黑|low|同上",
                "方正姚体|文泉驿微米黑|low|装饰字体，建议固化",
                "FZYaoTi|文泉驿微米黑|low|同上",
                "Wingdings|OpenSymbol|low|符号字体，替换后图形可能变形，建议排版固化",
                "Wingdings 2|OpenSymbol|low|同上",
                "Wingdings 3|OpenSymbol|low|同上",
                "Symbol|OpenSymbol|medium|符号字体",
                "Marlett|DejaVu Sans|low|界面符号字体",
                "MS Gothic|Noto Sans CJK JP|high|日文黑体",
                "MS Mincho|Noto Serif CJK JP|high|日文明朝体",
                "Yu Gothic|Noto Sans CJK JP|high|日文黑体",
                "MingLiU|Noto Serif CJK TC|high|繁体明体",
                "細明體|Noto Serif CJK TC|high|繁体明体",
                "PMingLiU|Noto Serif CJK TC|high|繁体明体",
                "新細明體|Noto Serif CJK TC|high|繁体明体",
                // ---- 西文 ----
                "Calibri|Carlito;Liberation Sans;DejaVu Sans|high|Carlito 与 Calibri 度量兼容，替换后基本不跑版",
                "Calibri Light|Carlito;Liberation Sans|medium|细体",
                "Cambria|Caladea;Liberation Serif;DejaVu Serif|high|Caladea 与 Cambria 度量兼容",
                "Arial|Liberation Sans;DejaVu Sans|high|Liberation Sans 与 Arial 度量兼容",
                "Arial Black|Liberation Sans|medium|字重差异较大",
                "Arial Narrow|Liberation Sans Narrow|medium|窄体",
                "Times New Roman|Liberation Serif;DejaVu Serif|high|度量兼容",
                "Tahoma|DejaVu Sans|medium|字宽略宽，可能换行",
                "Verdana|DejaVu Sans|medium|字宽较宽，注意换行",
                "Courier New|Liberation Mono;DejaVu Sans Mono|high|等宽，度量兼容",
                "Consolas|DejaVu Sans Mono;Liberation Mono|medium|等宽，字宽略有差异",
                "Segoe UI|Noto Sans;DejaVu Sans|medium|界面字体，正文可用",
                "Segoe UI Symbol|DejaVu Sans|low|符号字体",
                "Georgia|DejaVu Serif|medium|衬线体",
                "Trebuchet MS|DejaVu Sans|medium|无衬线",
                "Century Gothic|DejaVu Sans|medium|几何无衬线",
                "Palatino Linotype|DejaVu Serif|medium|衬线体",
                "Garamond|DejaVu Serif|medium|衬线体，字宽差异",
                "Franklin Gothic Medium|DejaVu Sans|medium|无衬线",
                "Candara|DejaVu Sans|medium|无衬线",
                "Corbel|DejaVu Sans|medium|无衬线",
                "Maiandra GD|DejaVu Sans|medium|无衬线",
                "MS Sans Serif|DejaVu Sans|low|旧版界面字体",
                "Lucida Console|DejaVu Sans Mono|medium|等宽",
                "Lucida Sans Unicode|DejaVu Sans|medium|无衬线",
                "Bahnschrift|DejaVu Sans|medium|可变字体",
                "Comic Sans MS|DejaVu Sans|low|手写体，观感差异大，建议固化"
            };
            foreach (string row in table)
            {
                string[] parts = row.Split('|');
                if (parts.Length < 3) continue;
                FontMapEntry e = new FontMapEntry();
                e.From = parts[0].Trim();
                string[] tos = parts[1].Split(';');
                foreach (string t in tos)
                {
                    string tt = t.Trim();
                    if (tt.Length > 0) e.To.Add(tt);
                }
                e.Confidence = parts[2].Trim();
                if (parts.Length > 3) e.Note = parts[3].Trim();
                if (e.From.Length > 0 && e.To.Count > 0) Entries.Add(e);
            }
        }

        private void AddBuiltinUosFonts()
        {
            string[] fonts = new string[]
            {
                "思源黑体", "思源宋体", "思源黑体 Light", "文泉驿微米黑", "文泉驿正黑", "文泉驿等宽正黑",
                "方正黑体", "方正书宋", "方正楷体", "方正仿宋",
                "Noto Sans CJK SC", "Noto Sans CJK TC", "Noto Sans CJK JP", "Noto Serif CJK SC", "Noto Serif CJK TC",
                "Source Han Sans CN", "Source Han Serif CN", "Source Han Sans SC", "Source Han Serif SC",
                "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "WenQuanYi Zen Hei Mono",
                "Liberation Sans", "Liberation Serif", "Liberation Mono", "Liberation Sans Narrow",
                "DejaVu Sans", "DejaVu Serif", "DejaVu Sans Mono",
                "Noto Sans", "Noto Serif", "OpenSymbol", "Carlito", "Caladea", "AR PL UKai CN", "AR PL UMing CN"
            };
            foreach (string f in fonts) UosFonts.Add(f);
        }

        private static readonly HashSet<string> _metricCompat = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "arial", "times new roman", "courier new", "arial black",
            "liberation sans", "liberation serif", "liberation mono", "liberation sans narrow",
            "dejavu sans", "dejavu serif", "dejavu sans mono",
            "noto sans", "noto serif", "carlito", "caladea"
        };

        private static readonly HashSet<string> _symbolFonts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "wingdings", "wingdings 2", "wingdings 3", "symbol", "marlett", "webdings", "segoe ui symbol"
        };

        private static readonly string[] _cjkLatinNames = new string[]
        {
            "simsun", "nsimsun", "simhei", "kaiti", "fangsong", "lisu", "youyuan", "dengxian",
            "microsoft yahei", "microsoft yahei ui", "microsoft yahei light", "microsoft jhenghei",
            "stxihei", "stzhongsong", "stkaiti", "stfangsong", "fzshuti", "fzyaoti",
            "ms gothic", "ms mincho", "yu gothic", "mingliu", "pmingliu", "simsun-extb"
        };

        // 字体别名 -> 规范名（用于把 "Source Han Sans CN" 与 "思源黑体" 视为同一族）
        private static readonly Dictionary<string, string> _uosAliases =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "source han sans cn", "思源黑体" },
                { "source han sans sc", "思源黑体" },
                { "source han sans", "思源黑体" },
                { "source han serif cn", "思源宋体" },
                { "source han serif sc", "思源宋体" },
                { "noto sans cjk sc", "思源黑体" },
                { "noto serif cjk sc", "思源宋体" },
                { "wenquanyi micro hei", "文泉驿微米黑" },
                { "wenquanyi zen hei", "文泉驿正黑" },
                { "wenquanyi zen hei mono", "文泉驿等宽正黑" }
            };

        // ------------------------------------------------------------------ 解析外部数据
        private static int LoadMappingInto(FontCatalog c, string json, string source, List<string> warnings)
        {
            if (string.IsNullOrEmpty(json)) return 0;
            object root;
            try { root = MiniJson.Parse(json); }
            catch (Exception ex)
            {
                if (warnings != null) warnings.Add("解析 " + source + " 失败：" + ex.Message);
                return 0;
            }
            List<object> rows = new List<object>();
            Dictionary<string, object> map = root as Dictionary<string, object>;
            if (map != null)
            {
                List<object> arr = MiniJson.Arr(map, "mappings");
                if (arr.Count > 0) rows.AddRange(arr);
                else if (root is Dictionary<string, object>)
                {
                    // 直接 {from: to, ...} 结构（排除以 _ 开头的注释字段与 uos_fonts）
                    foreach (KeyValuePair<string, object> kv in map)
                    {
                        if (kv.Key.StartsWith("_")) continue;
                        if (string.Equals(kv.Key, "uos_fonts", StringComparison.OrdinalIgnoreCase)) continue;
                        Dictionary<string, object> probe = kv.Value as Dictionary<string, object>;
                        if (probe != null) continue;
                        rows.Add(kv);
                    }
                }
            }
            else
            {
                List<object> list = root as List<object>;
                if (list != null) rows.AddRange(list);
            }

            int added = 0;
            foreach (object row in rows)
            {
                FontMapEntry e = ParseEntry(row);
                if (e == null) continue;
                MergeEntry(c, e);
                added++;
            }
            if (added > 0 && source != null) c.Source = source;
            return added;
        }

        private static FontMapEntry ParseEntry(object row)
        {
            Dictionary<string, object> obj = row as Dictionary<string, object>;
            if (obj != null)
            {
                string from = MiniJson.Str(obj, "from", null);
                if (string.IsNullOrEmpty(from)) from = MiniJson.Str(obj, "windows", null);
                if (string.IsNullOrEmpty(from)) from = MiniJson.Str(obj, "name", null);
                if (string.IsNullOrEmpty(from)) return null;
                FontMapEntry e = new FontMapEntry();
                e.From = from.Trim();
                object to = null;
                obj.TryGetValue("to", out to);
                if (to == null) obj.TryGetValue("replacement", out to);
                if (to == null) obj.TryGetValue("uos", out to);
                AddTargets(e, to);
                e.Note = MiniJson.Str(obj, "note", "");
                e.Confidence = MiniJson.Str(obj, "confidence", MiniJson.Str(obj, "risk", "medium")).ToLowerInvariant();
                if (e.To.Count == 0) return null;
                return e;
            }
            KeyValuePair<string, object>? pair = row as KeyValuePair<string, object>?;
            if (pair.HasValue)
            {
                FontMapEntry e = new FontMapEntry();
                e.From = pair.Value.Key.Trim();
                AddTargets(e, pair.Value.Value);
                if (e.To.Count == 0) return null;
                return e;
            }
            return null;
        }

        private static void AddTargets(FontMapEntry e, object to)
        {
            string s = to as string;
            if (s != null)
            {
                foreach (string part in s.Split(';', ','))
                {
                    string t = part.Trim();
                    if (t.Length > 0 && !e.To.Contains(t)) e.To.Add(t);
                }
                return;
            }
            List<object> arr = to as List<object>;
            if (arr != null)
            {
                foreach (object o in arr)
                {
                    string t = o as string;
                    if (t == null) continue;
                    t = t.Trim();
                    if (t.Length > 0 && !e.To.Contains(t)) e.To.Add(t);
                }
            }
        }

        private static void MergeEntry(FontCatalog c, FontMapEntry e)
        {
            string key = Normalize(e.From);
            for (int i = 0; i < c.Entries.Count; i++)
            {
                if (Normalize(c.Entries[i].From) == key)
                {
                    // 外部数据覆盖内置项（用户意图优先）
                    e.To = MergeList(e.To, c.Entries[i].To);
                    c.Entries[i] = e;
                    return;
                }
            }
            c.Entries.Add(e);
        }

        private static List<string> MergeList(List<string> first, List<string> second)
        {
            List<string> result = new List<string>(first);
            foreach (string s in second)
                if (!result.Contains(s)) result.Add(s);
            return result;
        }

        private static int LoadUosFontsInto(FontCatalog c, string json, string source, List<string> warnings)
        {
            if (string.IsNullOrEmpty(json)) return 0;
            object root;
            try { root = MiniJson.Parse(json); }
            catch (Exception ex)
            {
                if (warnings != null) warnings.Add("解析 " + source + " 失败：" + ex.Message);
                return 0;
            }
            int added = 0;
            Dictionary<string, object> map = root as Dictionary<string, object>;
            List<object> rows = new List<object>();
            if (map != null)
            {
                rows.AddRange(MiniJson.Arr(map, "fonts"));
                if (rows.Count == 0) rows.AddRange(MiniJson.Arr(map, "uos_fonts"));
            }
            else
            {
                List<object> list = root as List<object>;
                if (list != null) rows.AddRange(list);
            }
            foreach (object row in rows)
            {
                string name = null;
                Dictionary<string, object> obj = row as Dictionary<string, object>;
                if (obj != null) name = MiniJson.Str(obj, "name", null);
                else name = row as string;
                if (string.IsNullOrEmpty(name)) continue;
                string clean = CleanName(name);
                if (clean.Length == 0) continue;
                c.UosFonts.Add(clean);
                added++;
                if (obj != null)
                {
                    List<object> aliases = MiniJson.Arr(obj, "aliases");
                    foreach (object a in aliases)
                    {
                        string alias = a as string;
                        if (!string.IsNullOrEmpty(alias)) c.UosFonts.Add(CleanName(alias));
                    }
                }
            }
            if (added > 0 && source != null) c.UosFontsSource = source;
            return added;
        }

        private static string CleanName(string raw)
        {
            if (raw == null) return "";
            string s = raw.Trim();
            if (s.StartsWith("#")) return "";
            int hash = s.IndexOf("（");
            if (hash > 0) s = s.Substring(0, hash).Trim();
            if (s.Length > 200) s = s.Substring(0, 200);
            return s;
        }
    }
}
