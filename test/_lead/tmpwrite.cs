using System; using System.IO;
class T {
  static int Main(string[] a){
    string dir = Path.Combine(Path.GetTempPath(), "PPTUOS_probe_" + Guid.NewGuid().ToString("N").Substring(0,6));
    try { Directory.CreateDirectory(dir); Console.WriteLine("CreateDirectory OK " + dir); }
    catch (Exception e) { Console.WriteLine("CreateDirectory FAIL " + e.GetType().Name + ": " + e.Message); }
    try { File.WriteAllText(Path.Combine(dir,"x.txt"), "hi"); Console.WriteLine("Write OK"); }
    catch (Exception e) { Console.WriteLine("Write FAIL " + e.GetType().Name + ": " + e.Message); }
    try {
      Type t = Type.GetTypeFromProgID("PowerPoint.Application");
      object o = Activator.CreateInstance(t);
      dynamic app = o;
      try { app.Visible = -1; } catch (Exception e) { Console.WriteLine("Visible FAIL " + e.Message); }
      object p = app.Presentations.Open(a[0], -1, 0, -1);
      dynamic pres = p;
      int n = (int)pres.Slides.Count;
      Console.WriteLine("Slides=" + n);
      string png = Path.Combine(dir, "s1.png");
      try { dynamic s = pres.Slides[1]; s.Export(png, "PNG", 960, 540); Console.WriteLine("Export OK " + (File.Exists(png) ? new FileInfo(png).Length + "B" : "MISSING")); }
      catch (Exception e) { Console.WriteLine("Export FAIL " + e.GetType().Name + ": " + e.Message); }
      try { pres.Close(); } catch {}
      try { app.Quit(); } catch {}
    } catch (Exception e) { Console.WriteLine("COM FAIL " + e.GetType().Name + ": " + e.Message); }
    try { Directory.Delete(dir, true); Console.WriteLine("Cleanup OK"); } catch (Exception e) { Console.WriteLine("Cleanup FAIL " + e.Message); }
    return 0;
  }
}
