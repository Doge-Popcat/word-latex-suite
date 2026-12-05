using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Text;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace WordLatexVsto
{
    public partial class ThisAddIn
    {
        private Timer timer;
        private bool mathMode;
        private bool suppress;
        private bool displayMode;
        private int mathStart;
        private Word.Document mathDocument;

        private string displayTrigger = "dm";
        private string inlineTrigger = "mk";
        private string serverUrl = "https://localhost:3000/omml";

        private static void Log(string message)
        {
            try
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordLatexVsto");
                Directory.CreateDirectory(dir);
                File.AppendAllText(Path.Combine(dir, "addin.log"),
                    DateTime.Now.ToString("HH:mm:ss.fff") + " " + message + Environment.NewLine);
            }
            catch { }
        }

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            try
            {
                LoadConfig();
                ServicePointManager.SecurityProtocol =
                    SecurityProtocolType.Tls12 | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls;
                ServicePointManager.ServerCertificateValidationCallback = delegate { return true; };
                timer = new Timer { Interval = 150 };
                timer.Tick += delegate { Poll(); };
                timer.Start();
                Log("startup ok");
            }
            catch (Exception ex)
            {
                Log("startup: " + ex);
            }
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            try
            {
                if (timer != null) timer.Stop();
            }
            catch { }
        }

        private void LoadConfig()
        {
            try
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordLatexVsto");
                string path = Path.Combine(dir, "config.json");
                if (!File.Exists(path))
                {
                    Directory.CreateDirectory(dir);
                    File.WriteAllText(path,
                        "{\n  \"displayTrigger\": \"dm\",\n  \"inlineTrigger\": \"mk\",\n  \"server\": \"https://localhost:3000/omml\"\n}\n",
                        new UTF8Encoding(false));
                    return;
                }
                var json = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(File.ReadAllText(path));
                if (json.ContainsKey("displayTrigger")) displayTrigger = Convert.ToString(json["displayTrigger"]);
                if (json.ContainsKey("inlineTrigger")) inlineTrigger = Convert.ToString(json["inlineTrigger"]);
                if (json.ContainsKey("server")) serverUrl = Convert.ToString(json["server"]);
            }
            catch (Exception ex)
            {
                Log("config: " + ex.Message);
            }
        }

        private void Poll()
        {
            if (suppress) return;
            if (mathMode)
            {
                CheckCommit();
                return;
            }

            try
            {
                if (!IsWordForeground()) return;
                Word.Selection selection = Application.Selection;
                if (selection == null) return;
                int caret = selection.Start;
                if (caret < 3) return;
                Word.Document document = selection.Document;
                if (document == null) return;

                int from = Math.Max(0, caret - 64);
                string window = document.Range(from, caret).Text.ToLowerInvariant();

                int displayAt = window.LastIndexOf(displayTrigger + " ");
                int inlineAt = window.LastIndexOf(inlineTrigger + " ");
                if (displayAt < 0 && inlineAt < 0) return;

                bool display = displayAt >= inlineAt;
                int at = display ? displayAt : inlineAt;
                int length = (display ? displayTrigger.Length : inlineTrigger.Length) + 1;

                // Do not convert if a lot of text has been typed after the trigger.
                if (window.Length - (at + length) > 40) return;

                BeginMath(document, from + at + length, display);
            }
            catch (Exception ex)
            {
                Log("poll: " + ex.Message);
            }
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

        private static bool IsWordForeground()
        {
            uint pid;
            GetWindowThreadProcessId(GetForegroundWindow(), out pid);
            return pid == (uint)System.Diagnostics.Process.GetCurrentProcess().Id;
        }

        private void BeginMath(Word.Document document, int caret, bool display)
        {
            suppress = true;
            try
            {
                int length = (display ? displayTrigger.Length : inlineTrigger.Length) + 1;
                if (caret - length < 0) return;
                Word.Range range = document.Range(caret - length, caret);
                range.Delete();
                mathStart = caret - length;
                mathDocument = document;
                displayMode = display;
                mathMode = true;
                Application.StatusBar = display
                    ? "LaTeX: 行间公式，输入后按 Enter 插入，Esc 取消"
                    : "LaTeX: 行内公式，输入后按 Enter 插入，Esc 取消";
                Log("math start display=" + display + " at " + mathStart);
            }
            catch (Exception ex)
            {
                Log("begin: " + ex.Message);
            }
            finally
            {
                suppress = false;
            }
        }

        private void CheckCommit()
        {
            if (!mathMode || mathDocument == null) return;
            try
            {
                Word.Selection selection = Application.Selection;
                int caret = selection.Start;
                if (caret <= mathStart)
                {
                    CancelMath();
                    return;
                }
                string text = mathDocument.Range(mathStart, caret).Text;
                if (!text.EndsWith("\r")) return;

                string source = text.Substring(0, text.Length - 1);
                mathMode = false;
                Commit(mathStart, caret, source);
            }
            catch (Exception ex)
            {
                Log("tick: " + ex.Message);
            }
        }

        private void CancelMath()
        {
            mathMode = false;
            Application.StatusBar = "LaTeX: 已取消";
        }

        private void Commit(int start, int end, string source)
        {
            if (string.IsNullOrWhiteSpace(source))
            {
                CancelMath();
                return;
            }

            string linear = LatexLinear.Convert(source);
            if (string.IsNullOrWhiteSpace(linear))
            {
                CancelMath();
                return;
            }

            suppress = true;
            try
            {
                Word.Range range = mathDocument.Range(start, end - 1);
                Word.UndoRecord undo = Application.UndoRecord;
                undo.StartCustomRecord("Word LaTeX 公式");
                try
                {
                    // Replace the typed LaTeX with linear (UnicodeMath) text, then
                    // let Word convert it into a native equation and build it up.
                    range.Text = linear;
                    mathDocument.OMaths.Add(range);
                    Word.OMath math = mathDocument.OMaths[mathDocument.OMaths.Count];
                    math.BuildUp();
                    math = mathDocument.OMaths[mathDocument.OMaths.Count];
                    math.Type = displayMode ? Word.WdOMathType.wdOMathDisplay : Word.WdOMathType.wdOMathInline;
                }
                finally
                {
                    undo.EndCustomRecord();
                }
                Application.StatusBar = "LaTeX: 已插入公式";
                Log("committed: " + source + " -> " + linear);
            }
            catch (Exception ex)
            {
                Log("commit: " + ex);
                Application.StatusBar = "LaTeX: 插入失败 - " + ex.Message;
            }
            finally
            {
                suppress = false;
            }
        }

        private string RequestOmml(string source, bool display)
        {
            try
            {
                var request = (HttpWebRequest)WebRequest.Create(serverUrl);
                request.Method = "POST";
                request.ContentType = "application/json";
                request.Timeout = 4000;
                string json = "{\"latex\":" + JsonEscape(source) + ",\"display\":" + (display ? "true" : "false") + "}";
                byte[] bytes = Encoding.UTF8.GetBytes(json);
                request.ContentLength = bytes.Length;
                using (var stream = request.GetRequestStream())
                {
                    stream.Write(bytes, 0, bytes.Length);
                }
                using (var response = (HttpWebResponse)request.GetResponse())
                using (var reader = new StreamReader(response.GetResponseStream(), Encoding.UTF8))
                {
                    string body = reader.ReadToEnd();
                    var parsed = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(body);
                    if (parsed != null && parsed.ContainsKey("omml") && parsed["omml"] != null)
                        return Convert.ToString(parsed["omml"]);
                }
            }
            catch (Exception ex)
            {
                Log("omml: " + ex.Message);
            }
            return null;
        }

        private static string JsonEscape(string value)
        {
            var sb = new StringBuilder("\"");
            foreach (char c in value)
            {
                switch (c)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default:
                        if (c < 32) sb.Append("\\u").Append(((int)c).ToString("x4"));
                        else sb.Append(c);
                        break;
                }
            }
            return sb.Append("\"").ToString();
        }

        private void InternalStartup()
        {
            this.Startup += new EventHandler(ThisAddIn_Startup);
            this.Shutdown += new EventHandler(ThisAddIn_Shutdown);
        }
    }
}
