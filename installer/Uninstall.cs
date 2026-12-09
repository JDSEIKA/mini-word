using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;
using Microsoft.Win32;

internal static class Uninstall
{
    [STAThread]
    private static int Main(string[] args)
    {
        bool silent = Array.IndexOf(args, "/S") >= 0;
        string installDir = Path.GetDirectoryName(Application.ExecutablePath);
        string overrideDir = Argument(args, "/DIR=");
        if (!string.IsNullOrEmpty(overrideDir)) installDir = overrideDir.Trim('"');

        if (!silent)
        {
            DialogResult answer = MessageBox.Show(
                "¿Desinstalar Mini Word de este equipo?\r\n\r\n" + installDir,
                "Mini Word", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (answer != DialogResult.Yes) return 0;
        }

        try
        {
            RemoveShortcut(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonPrograms), "Mini Word.lnk"));
            RemoveShortcut(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory), "Mini Word.lnk"));
            Registry.CurrentUser.DeleteSubKeyTree(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\MiniWord", false);
        }
        catch
        {
        }

        try
        {
            string temp = Path.Combine(installDir, "MiniWord-Uninstall-" + Guid.NewGuid().ToString("N") + ".cmd");
            string script = "@echo off\r\n"
                + "timeout /t 2 /nobreak >nul\r\n"
                + "rmdir /s /q \"" + installDir + "\"\r\n"
                + "del /f /q \"%~f0\"\r\n";
            File.WriteAllText(temp, script, System.Text.Encoding.Default);
            Process.Start(new ProcessStartInfo("cmd.exe", "/c \"" + temp + "\"") { WindowStyle = ProcessWindowStyle.Hidden });
        }
        catch
        {
        }

        if (!silent) MessageBox.Show("Mini Word se desinstalará.", "Mini Word", MessageBoxButtons.OK, MessageBoxIcon.Information);
        return 0;
    }

    private static void RemoveShortcut(string path)
    {
        if (File.Exists(path)) File.Delete(path);
    }

    private static string Argument(string[] args, string prefix)
    {
        foreach (string arg in args)
            if (arg.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                return arg.Substring(prefix.Length);
        return null;
    }
}
