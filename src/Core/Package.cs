using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace PPTUOS
{
    /// <summary>
    /// 内存中的 OOXML 包（.pptx 本质是 zip）。读入所有条目到内存，允许改文本/二进制后整体另存，
    /// 保留原条目顺序与相对路径，只替换真正被修改的部分，未改动的部件原样写回。
    /// </summary>
    public sealed class Package : IDisposable
    {
        private readonly List<string> _order = new List<string>();
        private readonly Dictionary<string, byte[]> _entries =
            new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);

        public string SourcePath = "";
        public long SourceBytes;

        public static Package Open(string path)
        {
            Package p = new Package();
            p.SourcePath = path;
            p.SourceBytes = new FileInfo(path).Length;
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read, false, Encoding.UTF8))
            {
                foreach (ZipArchiveEntry e in zip.Entries)
                {
                    string name = e.FullName;
                    if (string.IsNullOrEmpty(name) || name.EndsWith("/", StringComparison.Ordinal)) continue;
                    if (p._entries.ContainsKey(name)) continue;
                    using (Stream s = e.Open())
                    using (MemoryStream ms = new MemoryStream())
                    {
                        s.CopyTo(ms);
                        p._entries[name] = ms.ToArray();
                        p._order.Add(name);
                    }
                }
            }
            return p;
        }

        public static bool LooksLikeOpenXml(string path)
        {
            try
            {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read, false, Encoding.UTF8))
                {
                    foreach (ZipArchiveEntry e in zip.Entries)
                        if (string.Equals(e.FullName, "[Content_Types].xml", StringComparison.OrdinalIgnoreCase)) return true;
                }
            }
            catch { }
            return false;
        }

        public List<string> Names { get { return new List<string>(_order); } }
        public int Count { get { return _order.Count; } }

        public bool Contains(string name)
        {
            return _entries.ContainsKey(name);
        }

        public byte[] GetBytes(string name)
        {
            byte[] data;
            if (_entries.TryGetValue(name, out data)) return data;
            return null;
        }

        public string GetText(string name)
        {
            byte[] data = GetBytes(name);
            if (data == null) return null;
            int offset = (data.Length >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF) ? 3 : 0;
            return Encoding.UTF8.GetString(data, offset, data.Length - offset);
        }

        public void SetText(string name, string text)
        {
            SetBytes(name, new UTF8Encoding(false).GetBytes(text));
        }

        public void SetBytes(string name, byte[] data)
        {
            if (!_entries.ContainsKey(name)) _order.Add(name);
            _entries[name] = data;
        }

        public void Remove(string name)
        {
            if (_entries.Remove(name)) _order.Remove(name);
        }

        /// <summary>把包写到指定路径（先写临时文件再替换，避免半截文件）。</summary>
        public void Save(string path)
        {
            string dir = Path.GetDirectoryName(Path.GetFullPath(path));
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            string tmp = path + ".tmp_" + Guid.NewGuid().ToString("N").Substring(0, 8);
            try
            {
                using (FileStream fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None))
                using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create, false, Encoding.UTF8))
                {
                    foreach (string name in _order)
                    {
                        byte[] data;
                        if (!_entries.TryGetValue(name, out data)) continue;
                        ZipArchiveEntry e = zip.CreateEntry(name, CompressionLevelFor(name));
                        using (Stream s = e.Open())
                            s.Write(data, 0, data.Length);
                    }
                }
                if (File.Exists(path)) File.Delete(path);
                File.Move(tmp, path);
            }
            finally
            {
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
            }
        }

        private static CompressionLevel CompressionLevelFor(string name)
        {
            string ext = Path.GetExtension(name).ToLowerInvariant();
            if (ext == ".png" || ext == ".jpg" || ext == ".jpeg" || ext == ".gif" ||
                ext == ".mp3" || ext == ".mp4" || ext == ".wmv" || ext == ".bin" || ext == ".wdp")
                return CompressionLevel.NoCompression;
            return CompressionLevel.Optimal;
        }

        public string GetContentTypes()
        {
            return GetText("[Content_Types].xml");
        }

        public void Dispose()
        {
            _entries.Clear();
            _order.Clear();
        }
    }
}
