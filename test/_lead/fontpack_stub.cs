using System;
using System.Collections.Generic;

namespace PPTUOS
{
    /// <summary>仅 Lead 冒烟测试用的 FontPack 占位（真实实现在 src/Core/FontPack.cs，尚在开发中）。</summary>
    public sealed class FontPackResult
    {
        public string Directory = "";
        public List<string> FontFiles = new List<string>();
        public List<string> MissingFiles = new List<string>();
        public List<string> Skipped = new List<string>();
    }

    public static class FontPack
    {
        public static FontPackResult Build(List<FontUsage> fonts, bool includeAll, string outputDir, string baseName,
                                           Action<ProgressInfo> progress, List<string> warnings)
        {
            if (warnings != null) warnings.Add("FontPack 尚未实现（冒烟测试占位）。");
            return new FontPackResult();
        }
    }
}
