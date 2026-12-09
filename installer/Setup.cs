using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;

internal sealed class SetupForm : Form
{
    private readonly TextBox _path;
    private readonly CheckBox _desktop;
    private readonly Label _status;
    private readonly Button _install;

    public SetupForm()
    {
        Text = "Instalador de Mini Word";
        ClientSize = new Size(520, 260);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9f);

        Label title = new Label();
        title.Text = "Mini Word";
        title.Font = new Font("Segoe UI Semibold", 20f);
        title.AutoSize = true;
        title.Location = new Point(24, 20);
        Controls.Add(title);

        Label subtitle = new Label();
        subtitle.Text = "Procesador de textos compatible con DOCX";
        subtitle.ForeColor = Color.FromArgb(90, 90, 90);
        subtitle.AutoSize = true;
        subtitle.Location = new Point(28, 62);
        Controls.Add(subtitle);

        Label pathLabel = new Label();
        pathLabel.Text = "Carpeta de instalación:";
        pathLabel.AutoSize = true;
        pathLabel.Location = new Point(28, 100);
        Controls.Add(pathLabel);

        _path = new TextBox();
        _path.Location = new Point(28, 122);
        _path.Width = 360;
        _path.Text = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "MiniWord");
        Controls.Add(_path);

        Button browse = new Button();
        browse.Text = "Cambiar...";
        browse.Location = new Point(396, 120);
        browse.Width = 96;
        browse.Click += delegate
        {
            using (FolderBrowserDialog dialog = new FolderBrowserDialog())
            {
                dialog.Description = "Seleccione la carpeta de instalación";
                if (Directory.Exists(_path.Text)) dialog.SelectedPath = _path.Text;
                if (dialog.ShowDialog(this) == DialogResult.OK) _path.Text = dialog.SelectedPath;
            }
        };
        Controls.Add(browse);

        _desktop = new CheckBox();
        _desktop.Text = "Crear acceso directo en el escritorio";
        _desktop.AutoSize = true;
        _desktop.Location = new Point(28, 158);
        _desktop.Checked = true;
        Controls.Add(_desktop);

        _status = new Label();
        _status.Text = "Listo para instalar.";
        _status.ForeColor = Color.FromArgb(90, 90, 90);
        _status.AutoSize = true;
        _status.Location = new Point(28, 196);
        Controls.Add(_status);

        _install = new Button();
        _install.Text = "Instalar";
        _install.Location = new Point(300, 220);
        _install.Width = 90;
        _install.Height = 28;
        _install.Click += delegate { Install(); };
        Controls.Add(_install);

        Button cancel = new Button();
        cancel.Text = "Cancelar";
        cancel.Location = new Point(400, 220);
        cancel.Width = 90;
        cancel.Height = 28;
        cancel.DialogResult = DialogResult.Cancel;
        Controls.Add(cancel);
        CancelButton = cancel;
    }

    private void Install()
    {
        string dir = _path.Text.Trim();
        if (string.IsNullOrEmpty(dir))
        {
            MessageBox.Show(this, "Indique una carpeta de instalación.", "Mini Word",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        try
        {
            _install.Enabled = false;
            _status.Text = "Instalando...";
            Application.DoEvents();
            Installer.Install(dir, true, _desktop.Checked, true);
            _status.Text = "Instalado.";
            MessageBox.Show(this, "Mini Word se instaló correctamente.\r\n\r\n" + dir,
                "Mini Word", MessageBoxButtons.OK, MessageBoxIcon.Information);
            Close();
        }
        catch (Exception ex)
        {
            _install.Enabled = true;
            _status.Text = "Error.";
            MessageBox.Show(this, ex.Message, "No se pudo instalar",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}

internal static class Installer
{
    internal const string PayloadName = "MiniWord.Payload";
    internal const string UninstallName = "MiniWord.Uninstall";

    [STAThread]
    private static int Main(string[] args)
    {
        bool silent = Array.IndexOf(args, "/S") >= 0;
        string dir = Argument(args, "/DIR=");
        if (silent)
        {
            if (string.IsNullOrEmpty(dir))
                dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "MiniWord");
            try
            {
                Install(dir, false, false, false);
                return 0;
            }
            catch (Exception ex)
            {
                try { File.WriteAllText(Path.Combine(Path.GetTempPath(), "MiniWordSetup.log"), ex.ToString()); }
                catch { }
                return 1;
            }
        }
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new SetupForm());
        return 0;
    }

    internal static void Install(string directory, bool createShortcuts, bool desktopShortcut, bool showErrors)
    {
        directory = Path.GetFullPath(directory);
        Directory.CreateDirectory(directory);
        string exe = Path.Combine(directory, "MiniWord.exe");
        string uninstall = Path.Combine(directory, "MiniWord-Uninstall.exe");
        Extract(PayloadName, exe);
        Extract(UninstallName, uninstall);

        if (createShortcuts)
        {
            string programs = Environment.GetFolderPath(Environment.SpecialFolder.CommonPrograms);
            try { CreateShortcut(Path.Combine(programs, "Mini Word.lnk"), exe, directory); }
            catch { }
            if (desktopShortcut)
            {
                try
                {
                    CreateShortcut(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory),
                        "Mini Word.lnk"), exe, directory);
                }
                catch { }
            }
        }

        try
        {
            using (RegistryKey key = Registry.LocalMachine.CreateSubKey(
                @"Software\Microsoft\Windows\CurrentVersion\Uninstall\MiniWord"))
            {
                key.SetValue("DisplayName", "Mini Word");
                key.SetValue("DisplayVersion", "0.0.61");
                key.SetValue("Publisher", "Mini Word");
                key.SetValue("InstallLocation", directory);
                key.SetValue("DisplayIcon", exe);
                key.SetValue("UninstallString", "\"" + uninstall + "\"");
                key.SetValue("QuietUninstallString", "\"" + uninstall + "\" /S");
                key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
            }
        }
        catch
        {
        }

        File.WriteAllText(Path.Combine(directory, "VERSION.txt"),
            "Mini Word 0.0.61 Beta (" + DateTime.Now.ToString("yyyy-MM-dd") + ")",
            new System.Text.UTF8Encoding(false));
    }

    private static void Extract(string resource, string target)
    {
        using (Stream input = Assembly.GetExecutingAssembly().GetManifestResourceStream(resource))
        {
            if (input == null) throw new InvalidOperationException("Falta el recurso " + resource + ".");
            using (FileStream output = new FileStream(target, FileMode.Create, FileAccess.Write, FileShare.None))
                input.CopyTo(output);
        }
    }

    private static void CreateShortcut(string path, string target, string working)
    {
        object shell = null;
        object shortcut = null;
        try
        {
            shell = Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
            shortcut = shell.GetType().InvokeMember("CreateShortcut",
                BindingFlags.InvokeMethod, null, shell, new object[] { path });
            shortcut.GetType().InvokeMember("TargetPath", BindingFlags.SetProperty, null, shortcut, new object[] { target });
            shortcut.GetType().InvokeMember("WorkingDirectory", BindingFlags.SetProperty, null, shortcut, new object[] { working });
            shortcut.GetType().InvokeMember("Description", BindingFlags.SetProperty, null, shortcut, new object[] { "Mini Word" });
            shortcut.GetType().InvokeMember("Save", BindingFlags.InvokeMethod, null, shortcut, null);
        }
        finally
        {
            if (shortcut != null && System.Runtime.InteropServices.Marshal.IsComObject(shortcut))
                System.Runtime.InteropServices.Marshal.ReleaseComObject(shortcut);
            if (shell != null && System.Runtime.InteropServices.Marshal.IsComObject(shell))
                System.Runtime.InteropServices.Marshal.ReleaseComObject(shell);
        }
    }

    private static string Argument(string[] args, string prefix)
    {
        foreach (string arg in args)
            if (arg.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                return arg.Substring(prefix.Length);
        return null;
    }
}
