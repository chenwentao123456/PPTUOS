using System;

namespace PPTUOS
{
    /// <summary>
    /// 控制台版入口（out\PPTUOS-cli.exe）。不带界面依赖，供批处理 / qa.ps1 / UOS 侧脚本调用。
    /// </summary>
    internal static class CliEntry
    {
        [STAThread]
        private static int Main(string[] args)
        {
            return Cli.RunMain(args);
        }
    }
}
