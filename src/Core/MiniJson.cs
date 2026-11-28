using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace PPTUOS
{
    /// <summary>
    /// 极简 JSON 解析/序列化。只依赖 BCL，供内置字体映射表、清单文件读写使用。
    /// 解析结果为：Dictionary&lt;string,object&gt; / List&lt;object&gt; / string / double / bool / null。
    /// </summary>
    public static class MiniJson
    {
        public static object Parse(string text)
        {
            if (text == null) return null;
            int i = 0;
            object v = ParseValue(text, ref i);
            SkipWs(text, ref i);
            return v;
        }

        public static Dictionary<string, object> ParseObject(string text)
        {
            return Parse(text) as Dictionary<string, object>;
        }

        public static string Quote(string s)
        {
            if (s == null) return "null";
            StringBuilder sb = new StringBuilder(s.Length + 8);
            sb.Append('"');
            foreach (char c in s)
            {
                switch (c)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    case '\b': sb.Append("\\b"); break;
                    case '\f': sb.Append("\\f"); break;
                    default:
                        if (c < 0x20) sb.Append("\\u").Append(((int)c).ToString("x4"));
                        else sb.Append(c);
                        break;
                }
            }
            sb.Append('"');
            return sb.ToString();
        }

        public static string Serialize(object value)
        {
            StringBuilder sb = new StringBuilder();
            WriteValue(sb, value, 0);
            return sb.ToString();
        }

        private static void WriteValue(StringBuilder sb, object v, int depth)
        {
            if (depth > 64) { sb.Append("null"); return; }
            if (v == null) { sb.Append("null"); return; }
            string s = v as string;
            if (s != null) { sb.Append(Quote(s)); return; }
            if (v is bool) { sb.Append((bool)v ? "true" : "false"); return; }
            if (v is double || v is float || v is decimal || v is int || v is long)
            {
                double d = Convert.ToDouble(v, CultureInfo.InvariantCulture);
                if (d == Math.Floor(d) && Math.Abs(d) < 1e15) sb.Append(((long)d).ToString(CultureInfo.InvariantCulture));
                else sb.Append(d.ToString("R", CultureInfo.InvariantCulture));
                return;
            }
            Dictionary<string, object> map = v as Dictionary<string, object>;
            if (map != null)
            {
                sb.Append('{');
                bool first = true;
                foreach (KeyValuePair<string, object> kv in map)
                {
                    if (!first) sb.Append(',');
                    first = false;
                    sb.Append(Quote(kv.Key)).Append(':');
                    WriteValue(sb, kv.Value, depth + 1);
                }
                sb.Append('}');
                return;
            }
            System.Collections.IEnumerable seq = v as System.Collections.IEnumerable;
            if (seq != null)
            {
                sb.Append('[');
                bool first = true;
                foreach (object item in seq)
                {
                    if (!first) sb.Append(',');
                    first = false;
                    WriteValue(sb, item, depth + 1);
                }
                sb.Append(']');
                return;
            }
            sb.Append(Quote(v.ToString()));
        }

        // ------------------------------------------------------------------ 解析
        private static void SkipWs(string t, ref int i)
        {
            while (i < t.Length && (t[i] == ' ' || t[i] == '\t' || t[i] == '\r' || t[i] == '\n')) i++;
        }

        private static object ParseValue(string t, ref int i)
        {
            SkipWs(t, ref i);
            if (i >= t.Length) throw new FormatException("JSON 意外结束");
            char c = t[i];
            if (c == '{') return ParseMap(t, ref i);
            if (c == '[') return ParseList(t, ref i);
            if (c == '"') return ParseString(t, ref i);
            if (c == 't') { Expect(t, ref i, "true"); return true; }
            if (c == 'f') { Expect(t, ref i, "false"); return false; }
            if (c == 'n') { Expect(t, ref i, "null"); return null; }
            if (c == '-' || (c >= '0' && c <= '9')) return ParseNumber(t, ref i);
            throw new FormatException("JSON 非法字符：" + c + "（位置 " + i + "）");
        }

        private static void Expect(string t, ref int i, string word)
        {
            if (string.CompareOrdinal(t, i, word, 0, word.Length) != 0)
                throw new FormatException("JSON 期望 " + word + "（位置 " + i + "）");
            i += word.Length;
        }

        private static Dictionary<string, object> ParseMap(string t, ref int i)
        {
            Dictionary<string, object> map = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            i++; // {
            SkipWs(t, ref i);
            if (i < t.Length && t[i] == '}') { i++; return map; }
            while (true)
            {
                SkipWs(t, ref i);
                if (i >= t.Length || t[i] != '"') throw new FormatException("JSON 对象属性名必须是字符串（位置 " + i + "）");
                string key = ParseString(t, ref i);
                SkipWs(t, ref i);
                if (i >= t.Length || t[i] != ':') throw new FormatException("JSON 缺少冒号（位置 " + i + "）");
                i++;
                object val = ParseValue(t, ref i);
                map[key] = val;
                SkipWs(t, ref i);
                if (i >= t.Length) throw new FormatException("JSON 对象未闭合");
                if (t[i] == ',') { i++; continue; }
                if (t[i] == '}') { i++; break; }
                throw new FormatException("JSON 对象格式错误（位置 " + i + "）");
            }
            return map;
        }

        private static List<object> ParseList(string t, ref int i)
        {
            List<object> list = new List<object>();
            i++; // [
            SkipWs(t, ref i);
            if (i < t.Length && t[i] == ']') { i++; return list; }
            while (true)
            {
                list.Add(ParseValue(t, ref i));
                SkipWs(t, ref i);
                if (i >= t.Length) throw new FormatException("JSON 数组未闭合");
                if (t[i] == ',') { i++; continue; }
                if (t[i] == ']') { i++; break; }
                throw new FormatException("JSON 数组格式错误（位置 " + i + "）");
            }
            return list;
        }

        private static string ParseString(string t, ref int i)
        {
            i++; // "
            StringBuilder sb = new StringBuilder();
            while (i < t.Length)
            {
                char c = t[i++];
                if (c == '"') return sb.ToString();
                if (c != '\\') { sb.Append(c); continue; }
                if (i >= t.Length) break;
                char e = t[i++];
                switch (e)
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
                        {
                            if (i + 4 > t.Length) throw new FormatException("JSON \\u 转义不完整");
                            int code = int.Parse(t.Substring(i, 4), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                            i += 4;
                            sb.Append((char)code);
                            break;
                        }
                    default: throw new FormatException("JSON 非法转义 \\" + e);
                }
            }
            throw new FormatException("JSON 字符串未闭合");
        }

        private static double ParseNumber(string t, ref int i)
        {
            int start = i;
            if (i < t.Length && (t[i] == '-' || t[i] == '+')) i++;
            while (i < t.Length && ((t[i] >= '0' && t[i] <= '9') || t[i] == '.' || t[i] == 'e' || t[i] == 'E' || t[i] == '+' || t[i] == '-')) i++;
            string s = t.Substring(start, i - start);
            double d;
            if (!double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                throw new FormatException("JSON 数字格式错误：" + s);
            return d;
        }

        // ------------------------------------------------------------------ 便捷取值
        public static string Str(Dictionary<string, object> map, string key, string def)
        {
            if (map == null) return def;
            object v;
            if (!map.TryGetValue(key, out v) || v == null) return def;
            return v as string ?? Convert.ToString(v, CultureInfo.InvariantCulture);
        }

        public static List<object> Arr(Dictionary<string, object> map, string key)
        {
            if (map == null) return new List<object>();
            object v;
            if (!map.TryGetValue(key, out v)) return new List<object>();
            List<object> list = v as List<object>;
            return list ?? new List<object>();
        }

        public static Dictionary<string, object> Obj(Dictionary<string, object> map, string key)
        {
            if (map == null) return null;
            object v;
            if (!map.TryGetValue(key, out v)) return null;
            return v as Dictionary<string, object>;
        }
    }
}
