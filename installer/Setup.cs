using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Net;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

namespace WordLatexSuiteSetup
{
    public class SetupForm : Form
    {
        private readonly TextBox log = new TextBox();
        private readonly Button install = new Button();
        private readonly string payload;
        private readonly string dataDir;

        public SetupForm()
        {
            Text = "Word LaTeX Suite 瀹夎绋嬪簭";
            ClientSize = new Size(640, 420);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;

            payload = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "payload");
            dataDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordLatexSuite");

            var title = new Label();
            title.Text = "Word LaTeX Suite";
            title.Font = new Font("Segoe UI", 16, FontStyle.Bold);
            title.SetBounds(20, 15, 400, 40);
            Controls.Add(title);

            var hint = new Label();
            hint.Text = "瀹夎 VSTO 鍔犺浇椤广€侀潰鏉挎湇鍔″櫒涓庢暟瀛﹀瓧浣擄紙闇€瑕佺鐞嗗憳鏉冮檺锛夈€?;
            hint.SetBounds(20, 55, 600, 24);
            Controls.Add(hint);

            log.Multiline = true;
            log.ReadOnly = true;
            log.ScrollBars = ScrollBars.Vertical;
            log.SetBounds(20, 90, 600, 260);
            log.Font = new Font("Consolas", 9);
            Controls.Add(log);

            install.Text = "寮€濮嬪畨瑁?;
            install.SetBounds(430, 365, 190, 36);
            install.Click += async delegate { await InstallAsync(); };
            Controls.Add(install);
        }

        private void Write(string message)
        {
            log.AppendText(message + Environment.NewLine);
        }

        private async Task InstallAsync()
        {
            install.Enabled = false;
            try
            {
                if (!Directory.Exists(payload))
                {
                    Write("鎵句笉鍒?payload 鐩綍锛岃瀹屾暣瑙ｅ帇鍘嬬缉鍖呫€?);
                    return;
                }

                Write("妫€鏌?Node.js ...");
                string node = FindOrInstallNode();

                Write("娉ㄥ唽 Word 鍔犺浇椤?...");
                RegisterAddin();

                Write("瀹夎鏁板瀛椾綋 ...");
                InstallFonts();

                Write("鍒涘缓寮€鏈哄惎鍔ㄤ换鍔″苟鍚姩闈㈡澘鏈嶅姟鍣?...");
                StartServer(node);

                Write("");
                Write("瀹屾垚銆傝閲嶅惎 Word锛岀劧鍚庡湪姝ｆ枃杈撳叆 mk 鎴?dm銆?);
            }
            catch (Exception ex)
            {
                Write("瀹夎澶辫触锛? + ex.Message);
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
                    Write("  宸叉壘鍒?Node.js: " + probe.StandardOutput.ReadToEnd().Trim());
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
                Write("  鏈娴嬪埌 Node.js锛屾鍦ㄤ粠鍥藉唴闀滃儚涓嬭浇 ...");
                Write("  " + url);
                using (var client = new WebClient())
                {
                    client.DownloadFile(url, zip);
                }
                Write("  瑙ｅ帇 Node.js ...");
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

        private void RegisterAddin()
        {
            string vsto = Path.Combine(payload, @"native-vsto\WordLatexVsto\bin\Debug\WordLatexVsto.vsto");
            if (!File.Exists(vsto)) throw new FileNotFoundException("缂哄皯 VSTO 娓呭崟", vsto);
            const string key = @"Software\Microsoft\Office\Word\Addins\WordLatexVsto";
            using (var k = Registry.CurrentUser.CreateSubKey(key))
            {
                k.SetValue("Description", "Word LaTeX Suite");
                k.SetValue("FriendlyName", "Word LaTeX Suite");
                k.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                k.SetValue("Manifest", "file:///" + vsto.Replace('\\', '/') + "|vstolocal");
            }
            Write("  宸叉敞鍐屽埌 HKCU\\" + key);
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
                        if (key != null)
                        {
                            key.SetValue(Path.GetFileNameWithoutExtension(file) + " (TrueType)", Path.GetFileName(file));
                        }
                    }
                    catch (Exception ex)
                    {
                        Write("  璺宠繃 " + Path.GetFileName(file) + ": " + ex.Message);
                    }
                }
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
                Write("  宸插垱寤虹櫥褰曞惎鍔ㄤ换鍔?WordLatexSuiteServer");
            }
            catch (Exception ex)
            {
                Write("  鍒涘缓鍚姩浠诲姟澶辫触锛堝彲鎵嬪姩杩愯 node tools\\serve.mjs 3001锛? " + ex.Message);
            }

            try
            {
                Process.Start(new ProcessStartInfo(node, "\"" + serve + "\" 3001")
                {
                    WorkingDirectory = payload,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                });
                Write("  闈㈡澘鏈嶅姟鍣ㄥ凡鍦?3001 绔彛鍚姩");
            }
            catch (Exception ex)
            {
                Write("  鍚姩鏈嶅姟鍣ㄥけ璐? " + ex.Message);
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

