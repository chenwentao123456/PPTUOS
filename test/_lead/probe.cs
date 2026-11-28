using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using PPTUOS;

// Lead 的引擎冒烟测试（不参与产品构建）：直接调用 Core 层，验证诊断/映射/固化。
internal static class LeadProbe
{
    private static int _fail;
    private static readonly List<string> Log = new List<string>();

    private static int Main(string[] args)
    {
        string root = @"C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS";
        if (args.Length > 0 && Directory.Exists(args[0])) root = args[0];
        string samples = Path.Combine(root, "test", "samples");
        string outDir = Path.Combine(root, "out", "probe");
        Directory.CreateDirectory(outDir);

        Say("== EnvironmentSummary");
        Say(Engine.EnvironmentSummary());

        string[] files = Directory.GetFiles(samples, "*.pptx");
        Array.Sort(files);
        Say("");
        Say("== 诊断全部样本（" + files.Length + " 个）");
        foreach (string f in files) DiagnoseOne(f);

        Say("");
        Say("== 字体映射 sample_basic");
        string basic = Path.Combine(samples, "sample_basic.pptx");
        RemapOne(basic, Path.Combine(outDir, "remap"));

        Say("");
        Say("== 排版固化 sample_basic");
        FlattenOne(basic, Path.Combine(outDir, "flat"), 150);

        Say("");
        Say(_fail == 0 ? "PROBE ALL PASS" : ("PROBE FAILURES: " + _fail));
        File.WriteAllText(Path.Combine(outDir, "probe.log"), string.Join(Environment.NewLine, Log.ToArray()), new System.Text.UTF8Encoding(false));
        return _fail == 0 ? 0 : 1;
    }

    private static void DiagnoseOne(string file)
    {
        Stopwatch sw = Stopwatch.StartNew();
        FileResult r = Engine.Diagnose(file, new FixOptions());
        sw.Stop();
        if (!r.Success) { _fail++; Say("  [FAIL] " + Path.GetFileName(file) + " -> " + r.ErrorMessage); return; }
        Say("  " + Path.GetFileName(file) + "  " + r.Report.SlidesTotal + " 页  " + r.Report.SlideSize +
            "  字体 " + r.Report.Fonts.Count + "  缺失 " + r.Report.MissingOnUos.Count +
            "  高 " + r.Report.HighRiskCount + "  固定行距 " + r.Report.FixedLineSpacing +
            "  autoFit " + r.Report.AutoFitCount + "  (" + sw.ElapsedMilliseconds + "ms)");
        foreach (FontUsage f in r.Report.Fonts)
            Say("      - " + f.Typeface + " x" + f.Count + " avail=" + f.AvailableOnUos + " risk=" + f.Risk + " rep=" + f.ReplaceWith);
        foreach (string n in r.Report.Notes) Say("      * " + n);
        if (r.Report.Fonts.Count == 0) Say("      ! 没扫到任何字体");
        string html = r.Report.ToHtml();
        if (html.Length < 500) { _fail++; Say("      [FAIL] HTML 报告异常短"); }
    }

    private static void RemapOne(string file, string outDir)
    {
        Stopwatch sw = Stopwatch.StartNew();
        FixOptions o = new FixOptions();
        o.Mode = FixMode.Remap;
        o.OutputDir = outDir;
        o.OutputSuffix = "_UOS";
        FileResult r = Engine.Fix(file, o, null, null);
        sw.Stop();
        if (!r.Success) { _fail++; Say("  [FAIL] 映射失败：" + r.ErrorMessage); return; }
        Say("  输出 " + r.OutputPath + "  " + FixReport.FormatBytes(r.Report.OutputBytes) + "  (" + sw.ElapsedMilliseconds + "ms)");
        foreach (KeyValuePair<string, string> kv in r.Report.AppliedMappings) Say("      映射 " + kv.Key + " -> " + kv.Value);
        foreach (string w in r.Warnings) Say("      [warn] " + w);
        // 结构校验 + 抽查字体是否真的改掉
        using (Package p = Package.Open(r.OutputPath))
        {
            if (!p.Contains("[Content_Types].xml")) { _fail++; Say("      [FAIL] 缺 Content_Types"); }
            FontCatalog cat = FontCatalog.Builtin();
            ScanResult s2 = FontScanner.Scan(p, cat);
            Say("      重扫：字体 " + s2.Fonts.Count + "，缺失 " + s2.MissingFonts().Count);
            foreach (string m in s2.MissingFonts()) Say("      [warn] 仍缺 " + m);
        }
    }

    private static void FlattenOne(string file, string outDir, int dpi)
    {
        Stopwatch sw = Stopwatch.StartNew();
        FixOptions o = new FixOptions();
        o.Mode = FixMode.Flatten;
        o.OutputDir = outDir;
        o.OutputSuffix = "_UOS";
        o.Dpi = dpi;
        o.BackupEditable = true;
        o.ExportPdf = false;
        List<string> stages = new List<string>();
        FileResult r = Engine.Fix(file, o, delegate (ProgressInfo pi) { if (stages.Count < 40) stages.Add(pi.ToString()); }, null);
        sw.Stop();
        if (!r.Success) { _fail++; Say("  [FAIL] 固化失败：" + r.ErrorMessage); foreach (string l in stages) Say("      " + l); return; }
        Say("  输出 " + r.OutputPath + "  " + FixReport.FormatBytes(r.Report.OutputBytes) + "  (" + sw.ElapsedMilliseconds + "ms)");
        Say("  页：总 " + r.Report.SlidesTotal + " 固化 " + r.Report.SlidesFlattened + " 保留 " + r.Report.SlidesFallback);
        foreach (string e in r.ExtraOutputs) Say("  附加 " + e);
        foreach (string w in r.Warnings) Say("  [warn] " + w);
        if (r.Report.SlidesFlattened == 0) { _fail++; Say("  [FAIL] 没有任何页被固化"); }
        using (Package p = Package.Open(r.OutputPath))
        {
            if (!p.Contains("ppt/media/pptuos_slide1.png") && !p.Contains("ppt/media/pptuos_slide1.jpg"))
                Say("  [warn] 未找到预期媒体名");
            ScanResult s2 = FontScanner.Scan(p, FontCatalog.Builtin());
            Say("  重扫字体数：" + s2.Fonts.Count + "（应为 0 或很少）");
            foreach (FontUsage f in s2.Fonts) Say("      - " + f.Typeface + " x" + f.Count + " in " + string.Join(",", f.Parts.ToArray()));
            foreach (string name in p.Names)
                if (name.StartsWith("ppt/media/", StringComparison.OrdinalIgnoreCase)) Say("  媒体 " + name + " " + p.GetBytes(name).Length + "B");
        }
    }

    private static void Say(string s)
    {
        Console.WriteLine(s);
        Log.Add(s);
    }
}
