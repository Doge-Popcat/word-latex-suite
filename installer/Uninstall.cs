using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using System.Windows.Forms;
using Microsoft.Win32;

namespace WordLatexSuiteUninstall
{
    public class UninstallForm : Form
    {
        private readonly TextBox log = new TextBox();
        private readonly CheckBox removeFonts = new CheckBox();
        private readonly CheckBox removeCert = new CheckBox();
        private readonly Button run = new Button();
        private readonly string dataDir;
        private readonly string roamingDir;

        public UninstallForm()
        {
            Text = "卸载 Word LaTeX Suite / Uninstall";
            ClientSize = new Size(640, 460);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;

            dataDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "WordLatexSuite");
            roamingDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordLatexVsto");

            var title = new Label();
            title.Text = "Word LaTeX Suite";
            title.Font = new Font("Segoe UI", 16, FontStyle.Bold);
            title.SetBounds(20, 15, 400, 40);
            Controls.Add(title);

            var hint = new Label();
            hint.Text = "将移除 Word 加载项注册、计划任务、程序目录与配置。\n卸载会修改/删除以下注册表项（详见 README）：";
            hint.SetBounds(20, 55, 600, 40);
            Controls.Add(hint);

            log.Multiline = true;
            log.ReadOnly = true;
            log.ScrollBars = ScrollBars.Vertical;
            log.SetBounds(20, 100, 600, 250);
            log.Font = new Font("Consolas", 9);
            Controls.Add(log);

            removeFonts.Text = "同时移除随包安装的数学字体（管理员）";
            removeFonts.SetBounds(20, 360, 400, 24);
            removeFonts.Checked = false;
            Controls.Add(removeFonts);

            removeCert.Text = "同时移除受信任的签名证书";
            removeCert.SetBounds(20, 384, 400, 24);
            removeCert.Checked = false;
            Controls.Add(removeCert);

            run.Text = "卸载 / Uninstall";
            run.SetBounds(430, 410, 190, 36);
            run.Click += delegate { Uninstall(); };
            Controls.Add(run);
        }

        private void Write(string message)
        {
            log.AppendText(message + Environment.NewLine);
        }

        private static void DeleteKeyView(RegistryHive hive, RegistryView view, string path, string label, Action<string> write)
        {
            try
            {
                using (var root = RegistryKey.OpenBaseKey(hive, view))
                {
                    using (var key = root.OpenSubKey(path, true))
                    {
                        if (key == null) { write("  [skip] " + label); return; }
                    }
                    root.DeleteSubKeyTree(path, false);
                    write("  [removed] " + label);
                }
            }
            catch (Exception ex)
            {
                write("  [fail] " + label + ": " + ex.Message);
            }
        }
        private static void DeleteKey(RegistryKey root, string path, string label, Action<string> write)
        {
            try
            {
                using (var key = root.OpenSubKey(path, true))
                {
                    if (key == null) { write("  [skip] " + label); return; }
                }
                root.DeleteSubKeyTree(path, false);
                write("  [removed] " + label);
            }
            catch (Exception ex)
            {
                write("  [fail] " + label + ": " + ex.Message);
            }
        }

        private void Uninstall()
        {
            run.Enabled = false;
            Write("开始卸载 ...");

            DeleteKeyView(RegistryHive.LocalMachine, RegistryView.Registry64, @"Software\Microsoft\Office\Word\Addins\WordLatexVsto", "HKLM64 add-in", Write);
            DeleteKeyView(RegistryHive.LocalMachine, RegistryView.Registry32, @"Software\Microsoft\Office\Word\Addins\WordLatexVsto", "HKLM32 add-in", Write);
            DeleteKeyView(RegistryHive.CurrentUser, RegistryView.Default, @"Software\Microsoft\Office\Word\Addins\WordLatexVsto", "HKCU add-in", Write);
            DeleteKeyView(RegistryHive.LocalMachine, RegistryView.Registry64, @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\WordLatexSuite", "ARP (64)", Write);
            DeleteKeyView(RegistryHive.LocalMachine, RegistryView.Registry32, @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\WordLatexSuite", "ARP (32)", Write);

            try
            {
                Process.Start(new ProcessStartInfo("schtasks", "/Delete /TN WordLatexSuiteServer /F")
                { UseShellExecute = false, CreateNoWindow = true }).WaitForExit(15000);
                Write("  [removed] scheduled task WordLatexSuiteServer (if it existed)");
            }
            catch (Exception ex) { Write("  [skip] task: " + ex.Message); }

            if (removeFonts.Checked) RemoveFonts();
            if (removeCert.Checked) RemoveCertificate();

            foreach (var dir in new[] { dataDir, roamingDir, Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordLatexVsto"), Path.Combine(Path.GetTempPath(), "WordLatexVsto") })
            {
                try
                {
                    if (Directory.Exists(dir)) { Directory.Delete(dir, true); Write("  [removed] " + dir); }
                    else Write("  [skip] " + dir);
                }
                catch (Exception ex) { Write("  [fail] " + dir + ": " + ex.Message); }
            }

            Write("");
            Write("完成。请重启 Word。未勾选的字体/证书可稍后手动清理。");
            try
            {
                string self = Application.ExecutablePath;
                if (self.StartsWith(dataDir, StringComparison.OrdinalIgnoreCase))
                {
                    // The uninstaller cannot delete its own exe; let cmd do it
                    // after this process exits.
                    string bat = Path.Combine(Path.GetTempPath(), "wls-uninstall.cmd");
                    string q = "\"";
                    string script = "@echo off" + Environment.NewLine +
                        "for /L %%i in (1,1,90) do (" + Environment.NewLine +
                        "  del /f /q " + q + self + q + " >nul 2>&1" + Environment.NewLine +
                        "  if not exist " + q + self + q + " goto done" + Environment.NewLine +
                        "  ping -n 2 127.0.0.1 >nul" + Environment.NewLine +
                        ")" + Environment.NewLine +
                        ":done" + Environment.NewLine +
                        "rmdir /s /q " + q + dataDir + q + " >nul 2>&1" + Environment.NewLine +
                        "del " + q + "%~f0" + q + " >nul 2>&1" + Environment.NewLine;
                    File.WriteAllText(bat, script);
                    Process.Start(new ProcessStartInfo("cmd.exe", "/c " + q + bat + q) { CreateNoWindow = true, UseShellExecute = false });
                }
            }
            catch { }
            run.Enabled = true;
        }

        private static readonly string[] FontFiles =
        {
            "latinmodern-math.otf",
            "STIXTwoMath-Regular.otf", "STIXTwoText-Regular.otf", "STIXTwoText-Bold.otf",
            "STIXTwoText-Italic.otf", "STIXTwoText-BoldItalic.otf",
            "STIXTwoText-Medium.otf", "STIXTwoText-SemiBold.otf",
            "STIXTwoText-MediumItalic.otf", "STIXTwoText-SemiBoldItalic.otf",
            "XITSMath-Regular.otf", "XITSMath-Bold.otf",
            "XITS-Regular.otf", "XITS-Bold.otf", "XITS-Italic.otf", "XITS-BoldItalic.otf",
        };

        private void RemoveFonts()
        {
            string fontsDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
            using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts", true))
            {
                foreach (var name in FontFiles)
                {
                    try
                    {
                        string path = Path.Combine(fontsDir, name);
                        if (File.Exists(path)) File.Delete(path);
                        if (key != null)
                        {
                            foreach (var valueName in key.GetValueNames())
                            {
                                if (string.Equals(Convert.ToString(key.GetValue(valueName)), name, StringComparison.OrdinalIgnoreCase))
                                {
                                    key.DeleteValue(valueName, false);
                                }
                            }
                        }
                        Write("  [removed] font " + name);
                    }
                    catch (Exception ex) { Write("  [fail] font " + name + ": " + ex.Message); }
                }
            }
        }

        private void RemoveCertificate()
        {
            foreach (var location in new[] { StoreLocation.LocalMachine, StoreLocation.CurrentUser })
            {
                foreach (var storeName in new[] { StoreName.TrustedPublisher, StoreName.Root })
                {
                    try
                    {
                        using (var store = new X509Store(storeName, location))
                        {
                            store.Open(OpenFlags.ReadWrite);
                            var found = store.Certificates.Find(X509FindType.FindBySubjectDistinguishedName, "CN=WordLatexVsto", false);
                            foreach (var cert in found)
                            {
                                store.Remove(cert);
                                Write("  [removed] cert " + location + "/" + storeName);
                            }
                        }
                    }
                    catch (Exception ex) { Write("  [skip] cert " + location + "/" + storeName + ": " + ex.Message); }
                }
            }
        }
    }

    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new UninstallForm());
        }
    }
}
