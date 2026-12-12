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

namespace WordLatexSuiteSetup
{
    public class SetupForm : Form
    {
        private readonly TextBox log = new TextBox();
        private readonly Button install = new Button();
        private string payload;
        private readonly string dataDir;

        public SetupForm()
        {
            Text = "Word LaTeX Suite 安装程序";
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
            hint.Text = "安装 VSTO 加载项、面板服务器与数学字体（需要管理员权限）。";
            hint.SetBounds(20, 55, 600, 24);
            Controls.Add(hint);

            log.Multiline = true;
            log.ReadOnly = true;
            log.ScrollBars = ScrollBars.Vertical;
            log.SetBounds(20, 90, 600, 260);
            log.Font = new Font("Consolas", 9);
            Controls.Add(log);

            install.Text = "开始安装";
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
                if (!Directory.Exists(payload))
                {
                    Write("找不到 payload 目录，请完整解压压缩包。");
                    return;
                }

                // Copy into a path without spaces/Chinese characters: Word's
                // VSTO manifest URI cannot always resolve such paths.
                string appDir = Path.Combine(dataDir, "app");
                if (!Path.GetFullPath(payload).TrimEnd('\\').Equals(Path.GetFullPath(appDir).TrimEnd('\\'), StringComparison.OrdinalIgnoreCase))
                {
                    Write("复制程序文件到 " + appDir + " ...");
                    CopyDirectory(payload, appDir);
                    payload = appDir;
                }

                // 信任签名证书，否则 Word 会拒绝加载 VSTO 清单
                string cer = Path.Combine(payload, @"assets\cert\WordLatexSuite.cer");
                if (File.Exists(cer))
                {
                    Write("安装加载项签名证书 ...");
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

                using (var vstoKey = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\v4R")
                    ?? Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\v4")
                    ?? Registry.LocalMachine.OpenSubKey(@"SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R")
                    ?? Registry.LocalMachine.OpenSubKey(@"SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4"))
                {
                    if (vstoKey == null)
                    {
                        Write("警告：未检测到 VSTO 运行时（v4R），Word 可能不会加载此插件。");
                        Write("请安装 vstor_redist.exe 后重新运行本安装程序。");
                    }
                }

                // 64 位 Office 需要 64 位 VSTO 运行时；随包附带官方安装程序，可离线安装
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
                        Write("安装 VSTO 运行时（64 位 MSI）...");
                        RunLong("msiexec.exe", "/i \"" + msi + "\" /quiet /norestart");
                    }
                    string lp = Path.Combine(payload, @"assets\vsto\x64\vstor40_lp_x64_chs.msi");
                    if (File.Exists(lp)) RunLong("msiexec.exe", "/i \"" + lp + "\" /quiet /norestart");
                    string redist = Path.Combine(payload, @"assets\vsto\vstor_redist.exe");
                    if (File.Exists(redist)) RunLong(redist, "/quiet /norestart");
                }

                Write("注册 Word 加载项 ...");
                RegisterAddin();
                WriteArpEntry();
                SchedulePerUserMigration();

                string node = null;
                try
                {
                    Write("检查 Node.js（可选，面板已不需要）...");
                    node = null; // Node/server no longer needed
                }
                catch (Exception ex)
                {
                    Write("  [warn] Node setup skipped: " + ex.Message);
                }

                Write("安装数学字体 ...");
                InstallFonts();
                IntPtr ignored;
                SendMessageTimeout(new IntPtr(0xffff), 0x001D, IntPtr.Zero, IntPtr.Zero, 0x0002, 1000, out ignored);

                if (!string.IsNullOrEmpty(node))
                {
                    Write("创建开机启动任务并启动面板服务器 ...");
                    StartServer(node);
                }

                Write("");
                Write("完成。请重启 Word，然后在正文输入 mk 或 dm。");
            }
            catch (Exception ex)
            {
                Write("安装失败：" + ex.Message);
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
                    Write("  已找到 Node.js: " + probe.StandardOutput.ReadToEnd().Trim());
                    return "node";
                }
            }
            catch { }

            string nodeDir = Path.Combine(dataDir, "node");
            string nodeExe = Path.Combine(nodeDir, "node.exe");
            if (!File.Exists(nodeExe))
            {
                string zip = Path.Combine(Path.GetTempPath(), "node-win-x64.zip");
                string url = "https://npmmirror.com/mirrors/node/v20.18.0/node-v20.18.0-win-x64.zip";
                Write("  未检测到 Node.js，正在从国内镜像下载 ...");
                Write("  " + url);
                using (var client = new WebClient())
                {
                    client.DownloadFile(url, zip);
                }
                Write("  解压 Node.js ...");
                string tmp = Path.Combine(Path.GetTempPath(), "word-latex-node");
                if (Directory.Exists(tmp)) Directory.Delete(tmp, true);
                ZipFile.ExtractToDirectory(zip, tmp);
                Directory.CreateDirectory(nodeDir);
                string inner = Path.Combine(tmp, "node-v20.18.0-win-x64");
                foreach (var file in Directory.GetFiles(inner))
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
                    key.SetValue("DisplayVersion", "0.6.7");
                    key.SetValue("EstimatedSize", 80000, RegistryValueKind.DWord);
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
            if (!File.Exists(vsto)) throw new FileNotFoundException("缺少 VSTO 清单", vsto);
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
            Write("  已注册到 HKCU\\" + key);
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
                    string target = Path.Combine(fonts, Path.GetFileName(file));
                    try
                    {
                        File.Copy(file, target, true);
                        try { AddFontResource(target); } catch { }
                        if (key != null)
                        {
                            key.SetValue(Path.GetFileNameWithoutExtension(file) + " (OpenType)", Path.GetFileName(file));
                        }
                    }
                    catch (Exception ex)
                    {
                        Write("  跳过 " + Path.GetFileName(file) + ": " + ex.Message);
                    }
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
                var psi = new ProcessStartInfo("schtasks",
                    "/Create /SC ONLOGON /TN WordLatexSuiteServer /TR \"" + command.Replace("\"", "\\\"") + "\" /RL LIMITED /F")
                {
                    UseShellExecute = false,
                    CreateNoWindow = true,
                };
                Process.Start(psi).WaitForExit(8000);
                Write("  已创建登录启动任务 WordLatexSuiteServer");
            }
            catch (Exception ex)
            {
                Write("  创建启动任务失败（可手动运行 node tools\\serve.mjs 3001）: " + ex.Message);
            }

            try
            {
                Process.Start(new ProcessStartInfo(node, "\"" + serve + "\" 3001")
                {
                    WorkingDirectory = payload,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                });
                Write("  面板服务器已在 3001 端口启动");
            }
            catch (Exception ex)
            {
                Write("  启动服务器失败: " + ex.Message);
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
            Application.Run(new SetupForm());
        }
    }
}
