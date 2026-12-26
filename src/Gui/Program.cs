using System;
using System.Windows.Forms;

namespace PPTUOS
{
    /// <summary>
    /// 图形版程序入口：默认启动界面；--cli / --selftest / --help 交给 Cli 处理（与控制台版共用实现）；
    /// --uipreview 用于开发/文档截图。
    /// </summary>
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            Cli.SetupConsoleEncoding();
            try
            {
                if (Cli.HasFlag(args, "--help") || Cli.HasFlag(args, "-h") || Cli.HasFlag(args, "/?"))
                {
                    Cli.PrintHelp();
                    return 0;
                }
                if (Cli.HasFlag(args, "--selftest"))
                    return Cli.RunSelfTest(args);
                if (Cli.HasFlag(args, "--cli"))
                    return Cli.RunCli(args);

                string preview = Cli.GetOption(args, "--uipreview");
                if (preview != null)
                    return RenderUiPreview(preview);

                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.ThreadException += delegate (object s, System.Threading.ThreadExceptionEventArgs e)
                {
                    MessageBox.Show(e.Exception.Message, "出错了", MessageBoxButtons.OK, MessageBoxIcon.Error);
                };
                Application.Run(new MainForm());
                return 0;
            }
            catch (Exception ex)
            {
                try { MessageBox.Show("程序启动失败：\r\n\r\n" + ex.Message, "PPT 跨平台排版修复器", MessageBoxButtons.OK, MessageBoxIcon.Error); }
                catch { }
                return 1;
            }
        }

        // ---------------------------------------------------------------- 界面截图（开发用）
        private static int RenderUiPreview(string pngPath)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            using (MainForm f = new MainForm())
            {
                f.ShowInTaskbar = false;
                f.Location = new System.Drawing.Point(-4000, -4000);
                f.Show();
                Application.DoEvents();
                System.Threading.Thread.Sleep(300);
                Application.DoEvents();
                using (System.Drawing.Bitmap bmp = new System.Drawing.Bitmap(f.Width, f.Height))
                {
                    f.DrawToBitmap(bmp, new System.Drawing.Rectangle(0, 0, f.Width, f.Height));
                    bmp.Save(pngPath, System.Drawing.Imaging.ImageFormat.Png);
                }
                f.EndPreviewSession();
                f.Close();
            }
            Console.WriteLine("UIPREVIEW\t" + pngPath);
            return 0;
        }
    }
}
