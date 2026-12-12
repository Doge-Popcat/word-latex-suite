using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Net;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

namespace WordLatexSuiteSetupEn
{
    public class SetupForm : Form
    {
        private readonly TextBox log = new TextBox();
        private readonly Button install = new Button();
        private string payload;
        private readonly string dataDir;

        public SetupForm()
        {
            Text = "Word LaTeX Suite Setup";
            ClientSize = new Size(640, 420);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            payload = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "payload");
            dataDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "WordLatexSuite");

            var title = new Label();
            title.Text = "Word LaTeX Suite";
            title.Font = new Font("Segoe UI", 16, FontStyle.Bold);
            title.SetBounds(20, 15, 400, 40);
            Controls.Add(title);

            var hint = new Label();
            hint.Text = "Installs the VSTO add-in, the pane server and the bundled math fonts (administrator required).";
            hint.SetBounds(20, 55, 600, 24);
            Controls.Add(hint);

            log.Multiline = true;
            log.ReadOnly = true;
            log.ScrollBars = ScrollBars.Vertical;
            log.SetBounds(20, 90, 600, 260);
            log.Font = new Font("Consolas", 9);
            Controls.Add(log);

            install.Text = "Install";
            install.SetBounds(430, 365, 190, 36);
            install.Click += async delegate { await InstallAsync(); };
            Controls.Add(install);
        }

        private static bool WebView2Present()
        {
            string[] paths = {
                @"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}",
                @"SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
            };
            foreach (string path in paths)
            {
                using (var key = Registry.LocalMachine.OpenSubKey(path))
                {
                    if (key != null && key.GetValue("pv") != null) return true;
                }
            }
            using (var user = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"))
            {
                return user != null && user.GetValue("pv") != null;
            }
        }
[DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr SendMessageTimeout(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam, uint flags, uint timeout, out IntPtr result);
[DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
        private static extern int AddFontResource(string path);

        private void Write(string message)
        {
            log.AppendText(message + Environment.NewLine);
            try
            {
                Directory.CreateDirectory(dataDir);
                File.AppendAllText(Path.Combine(dataDir, "install.log"),
                    DateTime.Now.ToString("HH:mm:ss ") + message + Environment.NewLine);
            }
            catch { }
        }

        private async Task InstallAsync()
        {
            install.Enabled = false;
            try
            {
                if (!WebView2Present())
                {
                    string wv = Path.Combine(Path.GetTempPath(), "MicrosoftEdgeWebView2Setup.exe");
                    try
                    {
                        Write("Downloading Microsoft Edge WebView2 Runtime ...");
                        using (var client = new WebClient())
                        {
                            client.DownloadFile("https://go.microsoft.com/fwlink/p/?LinkId=2124703", wv);
                        }
                        RunLong(wv, "/silent /install");
                        for (int i = 0; i < 20 && !WebView2Present(); i++)
                        {
                            System.Threading.Thread.Sleep(1000);
                        }
                    }
                    catch (Exception ex)
                    {
                        Write("[warn] WebView2 install failed: " + ex.Message);
                    }
                    if (!WebView2Present() && MessageBox.Show("WebView2 Runtime is still missing. The pane will not work. Continue anyway?", "Word LaTeX Suite", MessageBoxButtons.YesNo) != DialogResult.Yes) return;
                }
                if (Process.GetProcessesByName("WINWORD").Length > 0)
                {
                    MessageBox.Show("Please close Word before installing.", "Word LaTeX Suite");
                    return;
                }
                Run("schtasks.exe", "/Delete /TN WordLatexSuiteServer /F");
                if (!Directory.Exists(payload)) { Write("payload folder not found. Extract the whole zip first."); return; }

                // Copy into a path without spaces/non-ASCII characters: VSTO
                // manifests with file:/// URIs fail on such paths.
                string appDir = Path.Combine(dataDir, "app");
                if (!Path.GetFullPath(payload).TrimEnd('\\').Equals(Path.GetFullPath(appDir).TrimEnd('\\'), StringComparison.OrdinalIgnoreCase))
                {
                    Write("Copying files to " + appDir + " ...");
                    CopyDirectory(payload, appDir);
                    payload = appDir;
                }

                // Trust the certificate used to sign the VSTO manifest; Word
                // refuses to load a manifest signed by an unknown publisher.
                string cer = Path.Combine(payload, @"assets\cert\WordLatexSuite.cer");
                if (File.Exists(cer))
                {
                    Write("Trusting the add-in certificate ...");
                    Run("certutil.exe", "-addstore -f TrustedPublisher \"" + cer + "\"");
                    bool certOk = false;
                    try
                    {
                        using (var store = new System.Security.Cryptography.X509Certificates.X509Store("TrustedPublisher", System.Security.Cryptography.X509Certificates.StoreLocation.LocalMachine))
                        {
                            store.Open(System.Security.Cryptography.X509Certificates.OpenFlags.ReadOnly);
                            certOk = store.Certificates.Find(System.Security.Cryptography.X509Certificates.X509FindType.FindBySubjectDistinguishedName, "CN=WordLatexVsto", false).Count > 0;
                        }
                    }
                    catch { }
                    if (!certOk) Write("  [warn] TrustedPublisher check failed; VSTO may refuse to load the add-in.");
                    
                }

                bool hasVsto = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\v4R") != null
                    || Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\v4") != null
                    || Registry.LocalMachine.OpenSubKey(@"SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R") != null
                    || Registry.LocalMachine.OpenSubKey(@"SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4") != null;
                if (!hasVsto)
                {
                    Write("Warning: VSTO runtime not found (checked 32/64-bit registry); Word may not load the add-in.");
                    Write("Install vstor_redist.exe and run this setup again.");
                }
                else
                {
                    Write("  VSTO runtime detected");
                }

                Write("Configuring language ...");
                Directory.CreateDirectory(dataDir);

                // 64-bit Office requires the 64-bit VSTO runtime; the official
                // redistributable is bundled so this works offline.
                bool hasVsto64 = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\v4R") != null
                    || Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\v4") != null;
                if (IsOffice32Bit())
                {
                    string redist32 = Path.Combine(payload, @"assets\vsto\vstor_redist.exe");
                    if (File.Exists(redist32)) RunLong(redist32, "/quiet /norestart");
                }
                if (!hasVsto64 && Environment.Is64BitOperatingSystem && !IsOffice32Bit())
                {
                    string msi = Path.Combine(payload, @"assets\vsto\x64\vstor40_x64.MSI");
                    if (File.Exists(msi))
                    {
                        Write("Installing the 64-bit VSTO runtime (MSI) ...");
                        RunLong("msiexec.exe", "/i \"" + msi + "\" /quiet /norestart");
                    }
                    string lp = Path.Combine(payload, @"assets\vsto\x64\vstor40_lp_x64_chs.msi");
                    if (File.Exists(lp)) RunLong("msiexec.exe", "/i \"" + lp + "\" /quiet /norestart");
                    string redist = Path.Combine(payload, @"assets\vsto\vstor_redist.exe");
                    if (File.Exists(redist)) RunLong(redist, "/quiet /norestart");
                }
                string roaming = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordLatexVsto");
                Directory.CreateDirectory(roaming);
                File.WriteAllText(Path.Combine(roaming, "config.json"),
                    "{\n  \"language\": \"en\",\n  \"displayTrigger\": \"dm\",\n  \"inlineTrigger\": \"mk\"\n}\n");

                Write("Registering Word add-in ...");
                RegisterAddin();
                WriteArpEntry();
                SchedulePerUserMigration();

                string node = null;
                try
                {
                    Write("Checking Node.js (optional, pane no longer needs it) ...");
                    node = null; // Node/server no longer needed
                }
                catch (Exception ex)
                {
                    Write("  [warn] Node setup skipped: " + ex.Message);
                }

                Write("Installing math fonts ...");
                InstallFonts();
                IntPtr ignored;
                SendMessageTimeout(new IntPtr(0xffff), 0x001D, IntPtr.Zero, IntPtr.Zero, 0x0002, 1000, out ignored);

                if (!string.IsNullOrEmpty(node))
                {
                    Write("Creating logon task and starting the pane server ...");
                    StartServer(node);
                }

                Write("");
                Write("Done. Restart Word and type mk or dm in the document.");
            }
            catch (Exception ex)
            {
                Write("Installation failed: " + ex.Message);
            }
            finally
            {
                install.Enabled = true;
            }
        }

        private string FindOrInstallNode()
        {
            try
            {
                var probe = Process.Start(new ProcessStartInfo("node", "-v")
                {
                    UseShellExecute = false,
                    RedirectStandardOutput = true,
                    CreateNoWindow = true,
                });
                probe.WaitForExit(5000);
                if (probe.ExitCode == 0)
                {
                    Write("  Found Node.js: " + probe.StandardOutput.ReadToEnd().Trim());
                    return "node";
                }
            }
            catch { }

            string nodeDir = Path.Combine(dataDir, "node");
            string nodeExe = Path.Combine(nodeDir, "node.exe");
            if (!File.Exists(nodeExe))
            {
                string zip = Path.Combine(Path.GetTempPath(), "node-win-x64.zip");
                string url = "https://nodejs.org/dist/v20.18.0/node-v20.18.0-win-x64.zip";
                Write("  Node.js not found, downloading from nodejs.org ...");
                Write("  " + url);
                using (var client = new WebClient()) { client.DownloadFile(url, zip); }
                Write("  Extracting Node.js ...");
                string tmp = Path.Combine(Path.GetTempPath(), "word-latex-node");
                if (Directory.Exists(tmp)) Directory.Delete(tmp, true);
                ZipFile.ExtractToDirectory(zip, tmp);
                Directory.CreateDirectory(nodeDir);
                foreach (var file in Directory.GetFiles(Path.Combine(tmp, "node-v20.18.0-win-x64")))
                {
                    File.Copy(file, Path.Combine(nodeDir, Path.GetFileName(file)), true);
                }
            }
            Write("  Node.js: " + nodeExe);
            return nodeExe;
        }

        private static bool IsOffice32Bit()
        {
            try
            {
                using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"))
                {
                    if (key != null && Convert.ToString(key.GetValue("Platform")) == "x86") return true;
                }
                using (var root = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Office\16.0\Word\InstallRoot"))
                {
                    string installPath = root == null ? "" : Convert.ToString(root.GetValue("Path"));
                    if (!string.IsNullOrEmpty(installPath) && installPath.IndexOf("Program Files (x86)", StringComparison.OrdinalIgnoreCase) >= 0) return true;
                }
                string x86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
                return File.Exists(Path.Combine(x86, @"Microsoft Office\root\Office16\WINWORD.EXE"));
            }
            catch { return false; }
        }
        private void SchedulePerUserMigration()
        {
            try
            {
                using (var runOnce = Registry.LocalMachine.CreateSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\RunOnce"))
                {
                    runOnce.SetValue("WordLatexSuiteMigration",
                        "cmd /c reg delete \"HKCU\\Software\\Microsoft\\Office\\Word\\Addins\\WordLatexVsto\" /f >nul 2>&1 & rmdir /s /q \"%LOCALAPPDATA%\\WordLatexSuite\" >nul 2>&1");
                }
            }
            catch { }
        }
        private void WriteArpEntry()
        {
            try
            {
                string sourceUninstaller = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Uninstall.exe");
                if (File.Exists(sourceUninstaller))
                {
                    Directory.CreateDirectory(dataDir);
                    File.Copy(sourceUninstaller, Path.Combine(dataDir, "Uninstall.exe"), true);
                }
                using (var key = Registry.LocalMachine.CreateSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\WordLatexSuite"))
                {
                    key.SetValue("DisplayName", "Word LaTeX Suite");
                    key.SetValue("DisplayVersion", "0.7.1");
                    key.SetValue("EstimatedSize", 95000, RegistryValueKind.DWord);
                    key.SetValue("Publisher", "Doge-Popcat");
                    key.SetValue("InstallLocation", dataDir);
                    string uninstaller = Path.Combine(dataDir, "Uninstall.exe");
                    key.SetValue("DisplayIcon", uninstaller);
                    key.SetValue("UninstallString", "\"" + uninstaller + "\"");
                    key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                    key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                }
                string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Uninstall.exe");
                if (File.Exists(source) && !Path.GetFullPath(source).Equals(Path.GetFullPath(Path.Combine(dataDir, "Uninstall.exe")), StringComparison.OrdinalIgnoreCase))
                {
                    Directory.CreateDirectory(dataDir);
                    File.Copy(source, Path.Combine(dataDir, "Uninstall.exe"), true);
                }
            }
            catch { }
        }
        private void RegisterAddin()
        {
            string vsto = Path.Combine(payload, @"native-vsto\WordLatexVsto\bin\Debug\WordLatexVsto.vsto");
            if (!File.Exists(vsto)) throw new FileNotFoundException("missing VSTO manifest", vsto);
            try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\Microsoft\Office\Word\Addins\WordLatexVsto", false); } catch { }
            try
            {
                string oldDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordLatexSuite");
                if (Directory.Exists(oldDir)) Directory.Delete(oldDir, true);
            }
            catch { }
            const string key = @"Software\Microsoft\Office\Word\Addins\WordLatexVsto";
            foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                using (var root = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                using (var k = root.CreateSubKey(key))
                {
                    k.SetValue("Description", "Word LaTeX Suite");
                    k.SetValue("FriendlyName", "Word LaTeX Suite");
                    k.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                    k.SetValue("Manifest", new Uri(vsto).AbsoluteUri + "|vstolocal");
                }
            }
            Write("  Registered HKCU\\" + key);

            // A failed first load can leave the add-in on Word's disabled list.
            foreach (var version in new[] { "16.0", "15.0" })
            {
                try
                {
                    using (var resiliency = Registry.CurrentUser.OpenSubKey(
                        @"Software\Microsoft\Office\" + version + @"\Word\Resiliency", true))
                    {
                        if (resiliency != null) resiliency.DeleteValue("DisabledItems", false);
                    }
                }
                catch { }
            }
        }

        private void InstallFonts()
        {
            string dir = Path.Combine(payload, "assets", "fonts");
            if (!Directory.Exists(dir)) return;
            string fonts = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
            using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts", true))
            {
                foreach (var file in Directory.GetFiles(dir, "*.otf"))
                {
                    try
                    {
                        File.Copy(file, Path.Combine(fonts, Path.GetFileName(file)), true);
                        if (key != null) key.SetValue(Path.GetFileNameWithoutExtension(file) + " (OpenType)", Path.GetFileName(file));
                    }
                    catch (Exception ex) { Write("  skipped " + Path.GetFileName(file) + ": " + ex.Message); }
                }
            }
        }

        private static void RunLong(string exe, string args)
        {
            try
            {
                Process.Start(new ProcessStartInfo(exe, args) { UseShellExecute = false, CreateNoWindow = true }).WaitForExit(600000);
            }
            catch { }
        }

        private static void Run(string exe, string args)
        {
            try
            {
                Process.Start(new ProcessStartInfo(exe, args) { UseShellExecute = false, CreateNoWindow = true }).WaitForExit(15000);
            }
            catch { }
        }

        private static void CopyDirectory(string source, string target)
        {
            Directory.CreateDirectory(target);
            foreach (var file in Directory.GetFiles(source))
            {
                File.Copy(file, Path.Combine(target, Path.GetFileName(file)), true);
            }
            foreach (var dir in Directory.GetDirectories(source))
            {
                CopyDirectory(dir, Path.Combine(target, Path.GetFileName(dir)));
            }
        }

        private void StartServer(string node)
        {
            string serve = Path.Combine(payload, "tools", "serve.mjs");
            string command = "\"" + node + "\" \"" + serve + "\" 3001";
            try
            {
                Process.Start(new ProcessStartInfo("schtasks",
                    "/Create /SC ONLOGON /TN WordLatexSuiteServer /TR \"" + command.Replace("\"", "\\\"") + "\" /RL LIMITED /F")
                { UseShellExecute = false, CreateNoWindow = true }).WaitForExit(8000);
                Write("  Logon task WordLatexSuiteServer created");
            }
            catch (Exception ex) { Write("  could not create logon task: " + ex.Message); }

            try
            {
                Process.Start(new ProcessStartInfo(node, "\"" + serve + "\" 3001")
                {
                    WorkingDirectory = payload,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                });
                Write("  Pane server started on port 3001");
            }
            catch (Exception ex) { Write("  could not start server: " + ex.Message); }
        }
    }

    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new SetupForm());
        }
    }
}
