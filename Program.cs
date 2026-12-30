using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace scorerlauncher;

static class Program
{
    private static Mutex? _appMutex;

    [STAThread]
    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    static void Main(string[] args)
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);

        string mode = args.Length > 0
            && args[0].Equals("-kc", StringComparison.OrdinalIgnoreCase)
            ? "PasswordManager"
            : "ScoreLauncher";

        _appMutex = new Mutex(initiallyOwned: true, $"Local\\ScoreLauncher.{mode}", out bool createdNew);
        if (!createdNew)
        {
            MessageBox.Show("该程序已经在运行中。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        if (args.Length > 0 && args[0].Equals("-kc", StringComparison.OrdinalIgnoreCase))
            Application.Run(new Form2());
        else
            Application.Run(new Form1());

        GC.KeepAlive(_appMutex);
    }
}