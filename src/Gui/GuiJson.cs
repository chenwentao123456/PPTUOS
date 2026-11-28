using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace PPTUOS
{
    /// <summary>
    /// 手写的极简 JSON 读写：只服务于字体映射表（mapping.json / mapping.user.json），
    /// 不引入任何第三方库。支持对象、数组、字符串、数字、布尔与 null。
    /// </summary>
    internal static class GuiJson
    {
        // ---------------- 内置兜底数据 ----------------
        public static Dictionary<string, string> DefaultMapping()
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            map["微软雅黑"] = "Noto Sans CJK SC";
            map["微软雅黑 Light"] = "Noto Sans CJK SC";
            map["Microsoft YaHei"] = "Noto Sans CJK SC";
            map["Microsoft YaHei UI"] = "Noto Sans CJK SC";
            map["宋体"] = "Noto Serif CJK SC";
            map["SimSun"] = "Noto Serif CJK SC";
            map["新宋体"] = "Noto Serif CJK SC";
            map["NSimSun"] = "Noto Serif CJK SC";
            map["黑体"] = "Noto Sans CJK SC";
            map["SimHei"] = "Noto Sans CJK SC";
            map["等线"] = "Noto Sans CJK SC";
            map["DengXian"] = "Noto Sans CJK SC";
            map["楷体"] = "Noto Serif CJK SC";
            map["KaiTi"] = "Noto Serif CJK SC";
            map["仿宋"] = "Noto Serif CJK SC";
            map["FangSong"] = "Noto Serif CJK SC";
            map["华文细黑"] = "Noto Sans CJK SC";
            map["STXihei"] = "Noto Sans CJK SC";
            map["华文楷体"] = "Noto Serif CJK SC";
            map["STKaiti"] = "Noto Serif CJK SC";
            map["Calibri"] = "Liberation Sans";
            map["Calibri Light"] = "Liberation Sans";
            map["Arial"] = "Liberation Sans";
            map["Times New Roman"] = "Liberation Serif";
            map["Cambria"] = "Noto Serif";
            map["Verdana"] = "Noto Sans";
            map["Tahoma"] = "Noto Sans";
            map["Segoe UI"] = "Noto Sans";
            map["Consolas"] = "DejaVu Sans Mono";
            map["Courier New"] = "Liberation Mono";
            return map;
        }

        public static List<string> DefaultUosFonts()
        {
            List<string> list = new List<string>();
            list.Add("Noto Sans CJK SC");
            list.Add("Noto Serif CJK SC");
            list.Add("Source Han Sans SC");
            list.Add("Source Han Serif SC");
            list.Add("思源黑体");
            list.Add("思源宋体");
            list.Add("Noto Sans");
            list.Add("Noto Serif");
            list.Add("Noto Sans Mono");
            list.Add("Liberation Sans");
            list.Add("Liberation Serif");
            list.Add("Liberation Mono");
            list.Add("DejaVu Sans");
            list.Add("DejaVu Sans Mono");
            list.Add("WenQuanYi Micro Hei");
            list.Add("WenQuanYi Zen Hei");
            list.Add("AR PL UMing CN");
            list.Add("AR PL UKai CN");
            list.Add("FandolHei");
            list.Add("FandolSong");
            return list;
        }

        /// <summary>读取内置映射：优先编译进 exe 的 assets.mapping.json，失败则用内置兜底表。</summary>
        public static Dictionary<string, string> LoadBuiltinMapping(out List<string> uosFonts)
        {
            uosFonts = new List<string>();
            Dictionary<string, string> map = null;
            string text = GuiUtil.GetEmbeddedText("assets.mapping.json");
            if (!string.IsNullOrEmpty(text))
            {
                try
                {
                    object root = Parse(text);
                    map = ExtractMap(root, uosFonts);
                }
                catch (Exception) { map = null; }
            }
            if (map == null || map.Count == 0)
            {
                map = DefaultMapping();
                uosFonts = DefaultUosFonts();
            }
            if (uosFonts.Count == 0) uosFonts = DefaultUosFonts();
            return map;
        }

        /// <summary>读取映射 JSON 文件（兼容 {version,uosFonts,map} 与直接 {字体:替换} 两种结构）。</summary>
        public static Dictionary<string, string> LoadMappingFile(string path, out List<string> uosFonts)
        {
            uosFonts = new List<string>();
            string text = GuiUtil.ReadTextAuto(path);
            Dictionary<string, string> map = null;
            try
            {
                object root = Parse(text);
                map = ExtractMap(root, uosFonts);
            }
            catch (Exception) { map = null; }
            if (map == null) throw new FormatException("不是有效的字体映射 JSON 文件。");
            if (uosFonts.Count == 0) uosFonts = DefaultUosFonts();
            return map;
        }

        /// <summary>把映射表写回 exe 同级 mapping.user.json（UTF-8 无 BOM，结构兼容引擎）。</summary>
        public static void SaveMappingFile(string path, Dictionary<string, string> map, List<string> uosFonts)
        {
            List<string> keys = new List<string>(map.Keys);
            keys.Sort(StringComparer.OrdinalIgnoreCase);
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("{");
            sb.AppendLine("  \"version\": 1,");
            sb.Append("  \"uosFonts\": [");
            List<string> fonts = uosFonts ?? DefaultUosFonts();
            for (int i = 0; i < fonts.Count; i++)
            {
                if (i > 0) sb.Append(", ");
                sb.Append("\"").Append(Escape(fonts[i])).Append("\"");
            }
            sb.AppendLine("],");
            sb.AppendLine("  \"map\": {");
            for (int i = 0; i < keys.Count; i++)
            {
                string k = keys[i];
                sb.Append("    \"").Append(Escape(k)).Append("\": \"")
                  .Append(Escape(map[k])).Append("\"");
                if (i < keys.Count - 1) sb.Append(",");
                sb.AppendLine();
            }
            sb.AppendLine("  }");
            sb.AppendLine("}");
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            File.WriteAllText(path, sb.ToString(), new UTF8Encoding(false));
        }

        /// <summary>
        /// 解析导入文本：既支持 JSON（{map:{...}} 或直接 {...}），也支持每行「Windows字体=UOS字体」。
        /// </summary>
        public static bool TryParseMappingText(string text, out Dictionary<string, string> map, out List<string> uosFonts)
        {
            map = null;
            uosFonts = new List<string>();
            if (text == null) return false;
            string trimmed = text.Trim();
            if (trimmed.Length == 0) return false;

            if (trimmed[0] == '{' || trimmed[0] == '[')
            {
                try
                {
                    object root = Parse(trimmed);
                    map = ExtractMap(root, uosFonts);
                    if (map != null && map.Count > 0) return true;
                }
                catch (Exception) { map = null; }
            }

            Dictionary<string, string> lines = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            string[] rows = trimmed.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            foreach (string raw in rows)
            {
                string line = raw.Trim();
                if (line.Length == 0 || line.StartsWith("#") || line.StartsWith("//")) continue;
                int pos = line.IndexOf('=');
                if (pos <= 0) pos = line.IndexOf('\t');
                if (pos <= 0) pos = line.IndexOf("->", StringComparison.Ordinal);
                if (pos <= 0) continue;
                string key = line.Substring(0, pos).Trim();
                string value = line.Substring(pos + (line[pos] == '=' || line[pos] == '\t' ? 1 : 2)).Trim();
                if (key.Length == 0 || value.Length == 0) continue;
                lines[key] = value;
            }
            if (lines.Count == 0) return false;
            map = lines;
            uosFonts = DefaultUosFonts();
            return true;
        }

        /// <summary>解析 UOS 字体清单文本（check-fonts.sh 的输出）：每行一个字体名，# 开头为注释。</summary>
        public static List<string> ParseFontList(string text)
        {
            List<string> list = new List<string>();
            if (string.IsNullOrEmpty(text)) return list;
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            string[] rows = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            foreach (string raw in rows)
            {
                string line = raw.Trim();
                if (line.Length == 0) continue;
                if (line.StartsWith("#") || line.StartsWith("//")) continue;
                if (line.Length > 256) continue;
                if (seen.Add(line)) list.Add(line);
            }
            return list;
        }

        // ---------------- 提取 map / uosFonts ----------------
        private static Dictionary<string, string> ExtractMap(object root, List<string> uosFonts)
        {
            Dictionary<string, object> obj = root as Dictionary<string, object>;
            if (obj == null) return null;

            object fontsObj;
            if (obj.TryGetValue("uosFonts", out fontsObj))
            {
                List<object> arr = fontsObj as List<object>;
                if (arr != null)
                {
                    foreach (object o in arr) AddString(uosFonts, o);
                }
            }

            object mapObj;
            if (obj.TryGetValue("map", out mapObj))
            {
                Dictionary<string, object> mo = mapObj as Dictionary<string, object>;
                if (mo == null) return null;
                return ConvertMap(mo);
            }

            // 引擎内置表结构：mappings: [ { from: "Windows字体", to: ["UOS字体", ...] }, ... ]
            object mappingsObj;
            if (obj.TryGetValue("mappings", out mappingsObj))
            {
                List<object> list = mappingsObj as List<object>;
                if (list != null)
                {
                    Dictionary<string, string> fromArray = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    foreach (object item in list)
                    {
                        Dictionary<string, object> mo = item as Dictionary<string, object>;
                        if (mo == null) continue;
                        object fromObj;
                        object toObj;
                        if (!mo.TryGetValue("from", out fromObj)) continue;
                        if (!mo.TryGetValue("to", out toObj)) continue;
                        string from = fromObj as string;
                        string to = FirstString(toObj);
                        if (string.IsNullOrEmpty(from) || string.IsNullOrEmpty(to)) continue;
                        fromArray[from.Trim()] = to.Trim();
                    }
                    if (fromArray.Count > 0) return fromArray;
                }
            }

            // 允许直接 { "字体A": "字体B" } 的简写形式（跳过元数据字段）
            Dictionary<string, object> plain = new Dictionary<string, object>();
            foreach (KeyValuePair<string, object> kv in obj)
            {
                if (IsMetaKey(kv.Key)) continue;
                plain[kv.Key] = kv.Value;
            }
            Dictionary<string, string> result = ConvertMap(plain);
            return result.Count > 0 ? result : null;
        }

        private static bool IsMetaKey(string key)
        {
            if (string.IsNullOrEmpty(key)) return true;
            switch (key.Trim().ToLowerInvariant())
            {
                case "version":
                case "uosfonts":
                case "mappings":
                case "map":
                case "_comment":
                case "updated":
                case "confidencelegend":
                case "notes":
                case "name":
                case "description":
                    return true;
                default:
                    return false;
            }
        }

        private static Dictionary<string, string> ConvertMap(Dictionary<string, object> source)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, object> kv in source)
            {
                string key = kv.Key == null ? "" : kv.Key.Trim();
                if (key.Length == 0) continue;
                string value = FirstString(kv.Value);
                if (string.IsNullOrEmpty(value)) continue;
                map[key] = value.Trim();
            }
            return map;
        }

        private static string FirstString(object value)
        {
            if (value == null) return null;
            string s = value as string;
            if (s != null) return s;
            List<object> arr = value as List<object>;
            if (arr != null)
            {
                foreach (object o in arr)
                {
                    string item = o as string;
                    if (!string.IsNullOrEmpty(item)) return item;
                }
            }
            return null;
        }

        private static void AddString(List<string> list, object value)
        {
            string s = value as string;
            if (!string.IsNullOrEmpty(s)) list.Add(s.Trim());
        }

        // ---------------- JSON 解析器 ----------------
        public static object Parse(string text)
        {
            if (text == null) throw new ArgumentNullException("text");
            JsonReader reader = new JsonReader(text);
            object value = reader.ReadValue();
            reader.SkipWhitespace();
            if (!reader.AtEnd) throw new FormatException("JSON 末尾存在多余内容。");
            return value;
        }

        private sealed class JsonReader
        {
            private readonly string _s;
            private int _i;

            public JsonReader(string text)
            {
                _s = text;
                _i = 0;
                if (_s.Length > 0 && _s[0] == '\uFEFF') _i = 1;
            }

            public bool AtEnd { get { return _i >= _s.Length; } }

            public void SkipWhitespace()
            {
                while (_i < _s.Length)
                {
                    char c = _s[_i];
                    if (c == ' ' || c == '\t' || c == '\r' || c == '\n') { _i++; continue; }
                    break;
                }
            }

            public object ReadValue()
            {
                SkipWhitespace();
                if (_i >= _s.Length) throw new FormatException("JSON 意外结束。");
                char c = _s[_i];
                switch (c)
                {
                    case '{': return ReadObject();
                    case '[': return ReadArray();
                    case '"': return ReadString();
                    case 't': Expect("true"); return true;
                    case 'f': Expect("false"); return false;
                    case 'n': Expect("null"); return null;
                    default:
                        if (c == '-' || (c >= '0' && c <= '9')) return ReadNumber();
                        throw new FormatException("JSON 中出现非法字符：" + c);
                }
            }

            private Dictionary<string, object> ReadObject()
            {
                Dictionary<string, object> obj = new Dictionary<string, object>();
                _i++; // {
                SkipWhitespace();
                if (_i < _s.Length && _s[_i] == '}') { _i++; return obj; }
                while (true)
                {
                    SkipWhitespace();
                    if (_i >= _s.Length || _s[_i] != '"') throw new FormatException("JSON 对象缺少字符串键。");
                    string key = ReadString();
                    SkipWhitespace();
                    if (_i >= _s.Length || _s[_i] != ':') throw new FormatException("JSON 对象缺少冒号。");
                    _i++;
                    object value = ReadValue();
                    obj[key] = value;
                    SkipWhitespace();
                    if (_i >= _s.Length) throw new FormatException("JSON 对象未闭合。");
                    char c = _s[_i];
                    if (c == ',') { _i++; continue; }
                    if (c == '}') { _i++; return obj; }
                    throw new FormatException("JSON 对象中出现非法字符：" + c);
                }
            }

            private List<object> ReadArray()
            {
                List<object> arr = new List<object>();
                _i++; // [
                SkipWhitespace();
                if (_i < _s.Length && _s[_i] == ']') { _i++; return arr; }
                while (true)
                {
                    object value = ReadValue();
                    arr.Add(value);
                    SkipWhitespace();
                    if (_i >= _s.Length) throw new FormatException("JSON 数组未闭合。");
                    char c = _s[_i];
                    if (c == ',') { _i++; continue; }
                    if (c == ']') { _i++; return arr; }
                    throw new FormatException("JSON 数组中出现非法字符：" + c);
                }
            }

            private string ReadString()
            {
                _i++; // "
                StringBuilder sb = new StringBuilder();
                while (_i < _s.Length)
                {
                    char c = _s[_i++];
                    if (c == '"') return sb.ToString();
                    if (c == '\\')
                    {
                        if (_i >= _s.Length) break;
                        char esc = _s[_i++];
                        switch (esc)
                        {
                            case '"': sb.Append('"'); break;
                            case '\\': sb.Append('\\'); break;
                            case '/': sb.Append('/'); break;
                            case 'b': sb.Append('\b'); break;
                            case 'f': sb.Append('\f'); break;
                            case 'n': sb.Append('\n'); break;
                            case 'r': sb.Append('\r'); break;
                            case 't': sb.Append('\t'); break;
                            case 'u':
                                if (_i + 4 > _s.Length) throw new FormatException("JSON 转义不完整。");
                                string hex = _s.Substring(_i, 4);
                                _i += 4;
                                int code;
                                if (!int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out code))
                                    throw new FormatException("JSON 转义非法：" + hex);
                                sb.Append((char)code);
                                break;
                            default: throw new FormatException("JSON 未知转义：" + esc);
                        }
                        continue;
                    }
                    sb.Append(c);
                }
                throw new FormatException("JSON 字符串未闭合。");
            }

            private double ReadNumber()
            {
                int start = _i;
                if (_i < _s.Length && _s[_i] == '-') _i++;
                while (_i < _s.Length)
                {
                    char c = _s[_i];
                    if ((c >= '0' && c <= '9') || c == '.' || c == 'e' || c == 'E' || c == '+' || c == '-') { _i++; continue; }
                    break;
                }
                string token = _s.Substring(start, _i - start);
                double d;
                if (!double.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                    throw new FormatException("JSON 数字非法：" + token);
                return d;
            }

            private void Expect(string literal)
            {
                if (string.CompareOrdinal(_s, _i, literal, 0, literal.Length) != 0)
                    throw new FormatException("JSON 期望：" + literal);
                _i += literal.Length;
            }
        }

        private static string Escape(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            StringBuilder sb = new StringBuilder(s.Length + 8);
            foreach (char c in s)
            {
                switch (c)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\b': sb.Append("\\b"); break;
                    case '\f': sb.Append("\\f"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default:
                        if (c < ' ') sb.Append("\\u").Append(((int)c).ToString("x4", CultureInfo.InvariantCulture));
                        else sb.Append(c);
                        break;
                }
            }
            return sb.ToString();
        }
    }

    /// <summary>与具体业务无关的小工具：安全读文本、读内嵌资源、格式化时长等。</summary>
    internal static class GuiUtil
    {
        /// <summary>自动识别 BOM / UTF-8 / 系统 ANSI(GBK) 读取文本。</summary>
        public static string ReadTextAuto(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
                return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
            if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
                return Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
            if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
                return Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2);
            try
            {
                UTF8Encoding strict = new UTF8Encoding(false, true);
                return strict.GetString(bytes);
            }
            catch (DecoderFallbackException)
            {
                return Encoding.Default.GetString(bytes);
            }
        }

        /// <summary>读取编译进 exe 的资源（名称形如 assets.help.txt）。</summary>
        public static string GetEmbeddedText(string name)
        {
            try
            {
                System.Reflection.Assembly asm = typeof(GuiUtil).Assembly;
                Stream stream = asm.GetManifestResourceStream(name);
                if (stream == null)
                {
                    foreach (string candidate in asm.GetManifestResourceNames())
                    {
                        if (candidate.EndsWith(name, StringComparison.OrdinalIgnoreCase))
                        {
                            stream = asm.GetManifestResourceStream(candidate);
                            break;
                        }
                    }
                }
                if (stream == null) return null;
                using (stream)
                {
                    using (StreamReader reader = new StreamReader(stream, Encoding.UTF8, true))
                    {
                        return reader.ReadToEnd();
                    }
                }
            }
            catch (Exception)
            {
                return null;
            }
        }

        public static string FormatElapsed(long milliseconds)
        {
            if (milliseconds < 1000) return Math.Max(0, milliseconds) + " 毫秒";
            if (milliseconds < 60000) return (milliseconds / 1000.0).ToString("F1", CultureInfo.InvariantCulture) + " 秒";
            long totalSeconds = milliseconds / 1000;
            long minutes = totalSeconds / 60;
            long seconds = totalSeconds % 60;
            return minutes + " 分 " + seconds + " 秒";
        }

        /// <summary>去掉文件名中非法字符，用于输出后缀。</summary>
        public static string SafeFileName(string name)
        {
            if (string.IsNullOrEmpty(name)) return "";
            StringBuilder sb = new StringBuilder(name.Length);
            char[] invalid = Path.GetInvalidFileNameChars();
            foreach (char c in name)
            {
                bool bad = false;
                foreach (char ic in invalid)
                {
                    if (c == ic) { bad = true; break; }
                }
                if (!bad) sb.Append(c);
            }
            return sb.ToString().Trim();
        }
    }
}
