using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;

namespace WordLatexVsto
{
    /// <summary>WinForms host for the existing WebView2-based formula pane.</summary>
    public sealed class WebViewHost : UserControl
    {
        private CoreWebView2Controller controller;

        protected override void Dispose(bool disposing)
        {
            try
            {
                if (controller != null)
                {
                    controller.Close();
                    controller = null;
                }
            }
            catch { }
            base.Dispose(disposing);
        }

        public event Action<string> Message;

        public async void Initialize(string url)
        {
            try
            {
                string dataDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "WordLatexVsto", "WebView2");
                Directory.CreateDirectory(dataDir);
                try
                {
                    // 32-bit Office needs the x86 WebView2Loader; 64-bit needs
                    // x64. Both ship under assets/webview2 in the package.
                    string arch = IntPtr.Size == 4 ? "x86" : "x64";
                    string root = Path.GetFullPath(Path.Combine(
                        AppDomain.CurrentDomain.BaseDirectory, @"..\..\..\..\assets\webview2", arch));
                    if (Directory.Exists(root))
                    {
                        CoreWebView2Environment.SetLoaderDllFolderPath(root);
                    }
                }
                catch { }
                var environment = await CoreWebView2Environment.CreateAsync(null, dataDir, null);
                controller = await environment.CreateCoreWebView2ControllerAsync(Handle);
                controller.Bounds = ClientRectangle;
                controller.CoreWebView2.ServerCertificateErrorDetected += delegate(object sender, CoreWebView2ServerCertificateErrorDetectedEventArgs args)
                {
                    args.Action = CoreWebView2ServerCertificateErrorAction.AlwaysAllow;
                };
                controller.CoreWebView2.WebMessageReceived += delegate(object sender, CoreWebView2WebMessageReceivedEventArgs args)
                {
                    var handler = Message;
                    if (handler != null) handler(args.WebMessageAsJson);
                };
                controller.CoreWebView2.NavigationCompleted += delegate(object sender, CoreWebView2NavigationCompletedEventArgs args)
                {
                    Log("navigation completed ok=" + args.IsSuccess + " error=" + args.WebErrorStatus);
                };

                // Serve the pane from the local dist folder instead of an HTTP
                // server: no Node.js, no port, works offline after a reboot.
                try
                {
                    string distDir = Path.GetFullPath(Path.Combine(
                        AppDomain.CurrentDomain.BaseDirectory, @"..\..\..\..\dist"));
                    if (Directory.Exists(distDir) && url.StartsWith("http://localhost:3001", StringComparison.OrdinalIgnoreCase))
                    {
                        controller.CoreWebView2.SetVirtualHostNameToFolderMapping(
                            "wordlatex.app", distDir, CoreWebView2HostResourceAccessKind.Allow);
                        url = "https://wordlatex.app" + url.Substring("http://localhost:3001".Length);
                        Log("virtual host mapped: " + distDir);
                    }
                }
                catch (Exception ex)
                {
                    Log("virtual host failed: " + ex.Message);
                }

                controller.CoreWebView2.Navigate(url);
            }
            catch (Exception ex)
            {
                Log("init failed: " + ex);
                MessageBox.Show("WebView2 initialization failed. Install Microsoft Edge WebView2 Runtime. " + ex.Message, "Word LaTeX");
            }
        }

        private static void Log(string message)
        {
            try
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordLatexVsto");
                Directory.CreateDirectory(dir);
                File.AppendAllText(Path.Combine(dir, "addin.log"),
                    DateTime.Now.ToString("HH:mm:ss.fff") + " wv2 " + message + Environment.NewLine);
            }
            catch { }
        }

        public void UpdateBounds()
        {
            if (controller != null)
            {
                controller.Bounds = ClientRectangle;
                controller.IsVisible = true;
            }
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (controller != null) controller.Bounds = ClientRectangle;
        }

        public void Post(string json)
        {
            if (controller != null && controller.CoreWebView2 != null)
                controller.CoreWebView2.PostWebMessageAsJson(json);
        }

        public void FocusContent()
        {
            if (controller == null) return;
            Focus();
            controller.MoveFocus(CoreWebView2MoveFocusReason.Programmatic);
        }

        public void ExecuteScript(string script)
        {
            if (controller != null && controller.CoreWebView2 != null)
                controller.CoreWebView2.ExecuteScriptAsync(script);
        }
    }
}

