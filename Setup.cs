using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

internal static class Setup
{
    private const string FileName = "SpamBayes.Outlook.dll";
    private static readonly Type AddIn = typeof(SpamBayes.AddIn);
    private static readonly string ProgId = Marshal.GenerateProgIdForType(AddIn);
    private static readonly string InstallDir = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), ProgId, "bin");
    private static readonly string Target = Path.Combine(InstallDir, FileName);
    private static readonly string ClassId = AddIn.GUID.ToString("B").ToUpperInvariant();
    private static readonly string ClassPath = @"Software\Classes\CLSID\" + ClassId;
    private static readonly string ProgPath = @"Software\Classes\" + ProgId;
    private static readonly string OutlookPath = @"Software\Microsoft\Office\Outlook\Addins\" + ProgId;
    private const string Title = "SpamBayes for Outlook 2021 (64-bit)";

    [STAThread]
    private static int Main(string[] args)
    {
        bool check = args.Length == 1 && args[0] == "/check";
        try
        {
            var identity = AssemblyName.GetAssemblyName(Path.Combine(Application.StartupPath, FileName));
            if (identity.FullName != AddIn.Assembly.FullName || identity.GetPublicKeyToken().Length == 0 ||
                !Environment.Is64BitProcess || identity.ProcessorArchitecture != ProcessorArchitecture.Amd64 ||
                ProgId != "SpamBayes.Outlook2021" || !Marshal.IsTypeVisibleFromCom(AddIn))
                throw new InvalidDataException("The matching strong-named add-in DLL is required.");
            if (check)
            {
                var map = Registration();
                return (int)map[OutlookPath]["LoadBehavior"] == 3 &&
                    (string)map[ProgPath + @"\CLSID"][""] == ClassId &&
                    (string)map[ClassPath + @"\InprocServer32"]["Assembly"] == identity.FullName ? 0 : 1;
            }
            Application.EnableVisualStyles();
            var answer = Prompt();
            if (answer == DialogResult.Cancel) return 0;
            if (Process.GetProcessesByName("OUTLOOK").Length > 0)
                throw new InvalidOperationException("Close Outlook completely and run setup again.");
            bool install = answer == DialogResult.Yes;
            if (install)
            {
                OutlookHost.Verify();
                Directory.CreateDirectory(InstallDir);
                string source = Path.Combine(Application.StartupPath, FileName);
                if (!string.Equals(source, Target, StringComparison.OrdinalIgnoreCase))
                    File.Copy(source, Target, true);
            }

            Apply(install);
            if (!install && File.Exists(Target)) File.Delete(Target);
            MessageBox.Show(install ? "Installed for this user. Open Outlook and look for SpamBayes on the Mail Home tab."
                                    : "Uninstalled. Your settings, training data and activity log have been kept.",
                            Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return 0;
        }
        catch (Exception ex)
        {
            if (!check) MessageBox.Show(ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }

    private static Dictionary<string, Dictionary<string, object>> Registration()
    {
        string server = ClassPath + @"\InprocServer32";
        var managed = new Dictionary<string, object> {
            { "Class", AddIn.FullName }, { "Assembly", AddIn.Assembly.FullName },
            { "RuntimeVersion", AddIn.Assembly.ImageRuntimeVersion }, { "CodeBase", new Uri(Target).AbsoluteUri }
        };
        return new Dictionary<string, Dictionary<string, object>> {
            { ProgPath, new Dictionary<string, object> { { "", AddIn.FullName } } },
            { ProgPath + @"\CLSID", new Dictionary<string, object> { { "", ClassId } } },
            { ClassPath, new Dictionary<string, object> { { "", AddIn.FullName } } },
            { ClassPath + @"\ProgId", new Dictionary<string, object> { { "", ProgId } } },
            { server, new Dictionary<string, object>(managed) { { "", "mscoree.dll" }, { "ThreadingModel", "Both" } } },
            { server + @"\" + AddIn.Assembly.GetName().Version, managed },
            { ClassPath + @"\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}", new Dictionary<string, object>() },
            { OutlookPath, new Dictionary<string, object> {
                { "FriendlyName", Title }, { "Description", "Train, inspect and filter mail locally." },
                { "LoadBehavior", 3 }, { "CommandLineSafe", 0 } } }
        };
    }

    private static void Apply(bool install)
    {
        using (var user = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
        {
            if (install)
            {
                foreach (var entry in Registration())
                    using (var key = user.CreateSubKey(entry.Key))
                        foreach (var value in entry.Value) key.SetValue(value.Key, value.Value);
            }
            else
            {
                user.DeleteSubKeyTree(OutlookPath, false);
                user.DeleteSubKeyTree(ProgPath, false);
                user.DeleteSubKeyTree(ClassPath, false);
            }
        }
    }

    private static DialogResult Prompt()
    {
        string version = FileVersionInfo.GetVersionInfo(AddIn.Assembly.Location).FileVersion;
        using (var dialog = new Form { Text = Title + "  v" + version, FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false, MinimizeBox = false, StartPosition = FormStartPosition.CenterScreen,
            Font = new Font("Segoe UI", 9), ClientSize = new Size(451, 154) })
        {
            dialog.Controls.Add(new Label { Left = 18, Top = 16, Width = 415, Height = 78,
                Text = "Close Outlook before continuing. Setup installs SpamBayes for your Windows account in 64-bit Outlook 2021.\r\n\r\nUninstall keeps training, settings and the activity log." });
            var install = new Button { Left = 18, Top = 106, Width = 150, Height = 30, Text = "Install or update", DialogResult = DialogResult.Yes };
            var remove = new Button { Left = 180, Top = 106, Width = 120, Height = 30, Text = "Uninstall", DialogResult = DialogResult.No };
            var cancel = new Button { Left = 312, Top = 106, Width = 120, Height = 30, Text = "Cancel", DialogResult = DialogResult.Cancel };
            dialog.Controls.AddRange(new Control[] { install, remove, cancel });
            dialog.CancelButton = cancel;
            return dialog.ShowDialog();
        }
    }
}
