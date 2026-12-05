using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

[ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IDTExtensibility2
{
    void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application, int connectMode, [MarshalAs(UnmanagedType.IDispatch)] object addInInst, ref Array custom);
    void OnDisconnection(int removeMode, ref Array custom);
    void OnAddInsUpdate(ref Array custom);
    void OnStartupComplete(ref Array custom);
    void OnBeginShutdown(ref Array custom);
}

namespace WordLatexNative
{
    [ComVisible(true)]
    [Guid("6F2E7A54-3C1B-4F9A-9E7D-2B5C8A1D4E30")]
    [ProgId("WordLatexNative.Connect")]
    [ClassInterface(ClassInterfaceType.None)]
    public class Connect : IDTExtensibility2
    {
        private Word.Application app;
        private Timer timer;

        private bool mathMode;
        private bool suppress;
        private bool displayMode;
        private int mathStart;
        private Word.Document mathDocument;

        private string displayTrigger = "dm";
        private string inlineTrigger = "mk";
        private string serverUrl = "https://localhost:3000/omml";

        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom)
        {
            Log("OnConnection enter");
            try
            {
                app = (Word.Application)application;
                LoadConfig();
                ServicePointManager.ServerCertificateValidationCallback = delegate { return true; };
                timer = new Timer { Interval = 120 };
                timer.Tick += delegate { CheckCommit(); };
                Log("connected (events deferred)");
            }
            catch (Exception ex)
            {
                Log("OnConnection: " + ex);
            }
        }

        public void OnStartupComplete(ref Array custom)
        {
            try
            {
                if (app != null)
                {
                    app.WindowSelectionChange += OnSelectionChange;
                    Log("events subscribed");
                }
            }
            catch (Exception ex)
            {
                Log("startup: " + ex);
            }
        }

        public void OnDisconnection(int removeMode, ref Array custom)
        {
            try
            {
                if (timer != null) timer.Stop();
                if (app != null) app.WindowSelectionChange -= OnSelectionChange;
            }
            catch { }
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        private static void Log(string message)
        {
            try
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordLatexNative");
                Directory.CreateDirectory(dir);
                File.AppendAllText(Path.Combine(dir, "hook.log"),
                    DateTime.Now.ToString("HH:mm:ss.fff") + " " + message + Environment.NewLine);
            }
            catch { }
        }

        private void LoadConfig()
        {
            try
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordLatexNative");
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

        private void OnSelectionChange(Word.Selection selection)
        {
            if (suppress || mathMode) return;
            try
            {
                int caret = selection.Start;
                if (caret < 2) return;
                Word.Document document = selection.Document;
                int from = Math.Max(0, caret - 8);
                string before = document.Range(from, caret).Text.ToLowerInvariant();

                if (before.EndsWith(displayTrigger + " "))
                    BeginMath(document, caret, true);
                else if (before.EndsWith(inlineTrigger + " "))
                    BeginMath(document, caret, false);
            }
            catch (Exception ex)
            {
                Log("selection: " + ex.Message);
            }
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
                timer.Start();
                app.StatusBar = display
                    ? "LaTeX: 行间公式，Enter 插入，Esc 取消"
                    : "LaTeX: 行内公式，Enter 插入，Esc 取消";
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
                Word.Selection selection = app.Selection;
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
                timer.Stop();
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
            if (timer != null) timer.Stop();
            app.StatusBar = "LaTeX: 已取消";
        }

        private void Commit(int start, int end, string source)
        {
            if (string.IsNullOrWhiteSpace(source))
            {
                CancelMath();
                return;
            }

            string omml = RequestOmml(source, displayMode);
            if (omml == null)
            {
                app.StatusBar = "LaTeX: 无法连接公式服务（请确认本地服务已启动）";
                return;
            }

            suppress = true;
            try
            {
                Word.Range range = mathDocument.Range(start, end - 1);
                Word.UndoRecord undo = app.UndoRecord;
                undo.StartCustomRecord("Word LaTeX 公式");
                try
                {
                    range.InsertXML(omml);
                }
                finally
                {
                    undo.EndCustomRecord();
                }
                app.StatusBar = "LaTeX: 已插入公式";
                Log("committed: " + source);
            }
            catch (Exception ex)
            {
                Log("commit: " + ex);
                app.StatusBar = "LaTeX: 插入失败 - " + ex.Message;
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
    }
}
