using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;

internal static class Launcher
{
    [STAThread]
    private static int Main(string[] args)
    {
        string dir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
        string script = Path.Combine(dir, "TradingAutoSwitch.ps1");
        string mode = "GUI";
        if (args.Length > 0) { mode = args[0]; }
        string ps = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System),
            @"WindowsPowerShell\v1.0\powershell.exe");
        ProcessStartInfo psi = new ProcessStartInfo();
        psi.FileName = ps;
        psi.Arguments = "-STA -ExecutionPolicy Bypass -WindowStyle Hidden -File \"" + script + "\" -Mode " + mode;
        psi.WorkingDirectory = dir;
        psi.UseShellExecute = false;
        psi.CreateNoWindow = true;
        Process p = Process.Start(psi);
        if (!string.Equals(mode, "GUI", StringComparison.OrdinalIgnoreCase))
        {
            p.WaitForExit();
            return p.ExitCode;
        }
        return 0;
    }
}
