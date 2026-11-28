using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text;

namespace PPTUOS
{
    /// <summary>
    /// 内嵌资源读取（字体映射表、UOS 字体清单、帮助文本、shell 脚本模板）。
    /// 优先读编译进 exe 的资源（build.ps1 用 /resource:...,assets.xxx 嵌入），
    /// 找不到时再按 exe 同级 assets\ 目录及上两级目录查找（便于开发期直接运行）。
    /// </summary>
    public static class Resources
    {
        private static readonly Dictionary<string, string> _textCache =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private static readonly List<string> _resourceNames = new List<string>();

        static Resources()
        {
            try
            {
                Assembly asm = Assembly.GetExecutingAssembly();
                foreach (string n in asm.GetManifestResourceNames()) _resourceNames.Add(n);
            }
            catch { }
        }

        /// <summary>内嵌资源名（用于诊断输出）。</summary>
        public static List<string> ResourceNames { get { return new List<string>(_resourceNames); } }

        /// <summary>按文件名读取文本资源（例如 "mapping.json"、"help.txt"、"install_fonts.sh"）。不存在返回 null。</summary>
        public static string Text(string fileName)
        {
            if (string.IsNullOrEmpty(fileName)) return null;
            string cached;
            if (_textCache.TryGetValue(fileName, out cached)) return cached;

            string text = ReadEmbedded(fileName);
            if (text == null) text = ReadFileFallback(fileName);
            if (text != null) _textCache[fileName] = text;
            return text;
        }

        public static byte[] Bytes(string fileName)
        {
            string s = Text(fileName);
            return s == null ? null : Encoding.UTF8.GetBytes(s);
        }

        public static bool Exists(string fileName)
        {
            return Text(fileName) != null;
        }

        /// <summary>在 exe 同级、上一级、上两级目录中查找 assets\fileName 或 fileName。</summary>
        public static string FindAssetPath(string fileName)
        {
            string[] roots = new string[]
            {
                AppDomain.CurrentDomain.BaseDirectory,
                Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ".."),
                Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", ".."),
                Environment.CurrentDirectory
            };
            foreach (string root in roots)
            {
                try
                {
                    string a = Path.Combine(root, "assets", fileName);
                    if (File.Exists(a)) return Path.GetFullPath(a);
                    string b = Path.Combine(root, fileName);
                    if (File.Exists(b)) return Path.GetFullPath(b);
                }
                catch { }
            }
            return null;
        }

        private static string ReadEmbedded(string fileName)
        {
            try
            {
                Assembly asm = Assembly.GetExecutingAssembly();
                string wanted = "assets." + fileName;
                string found = null;
                foreach (string n in _resourceNames)
                {
                    if (string.Equals(n, wanted, StringComparison.OrdinalIgnoreCase) ||
                        n.EndsWith("." + wanted, StringComparison.OrdinalIgnoreCase))
                    {
                        found = n;
                        break;
                    }
                }
                if (found == null) return null;
                using (Stream s = asm.GetManifestResourceStream(found))
                {
                    if (s == null) return null;
                    using (StreamReader r = new StreamReader(s, Encoding.UTF8, true))
                        return r.ReadToEnd();
                }
            }
            catch { return null; }
        }

        private static string ReadFileFallback(string fileName)
        {
            try
            {
                string path = FindAssetPath(fileName);
                if (path == null) return null;
                return File.ReadAllText(path, Encoding.UTF8);
            }
            catch { return null; }
        }
    }
}
