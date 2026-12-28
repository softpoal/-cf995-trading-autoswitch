using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Security.Principal;

internal static class Launcher
{
    private static bool IsAdmin()
    {
        WindowsPrincipal p = new WindowsPrincipal(WindowsIdentity.GetCurrent());
        return p.IsInRole(WindowsBuiltInRole.Administrator);
    }

    [STAThread]
    private static int Main(string[] args)
    {
        string dir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
        string mode = "GUI";
        if (args.Length > 0) { mode = args[0]; }
        if (!IsAdmin())
        {
            ProcessStartInfo self = new ProcessStartInfo();
            self.FileName = Assembly.GetExecutingAssembly().Location;
            self.Arguments = mode;
            self.WorkingDirectory = dir;
            self.UseShellExecute = true;
            self.Verb = "runas";
            try { Process.Start(self); } catch { return 1; }
            return 0;
        }
        string script = Path.Combine(dir, "TradingAutoSwitch.ps1");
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
