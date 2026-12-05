using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace WordLatexVsto
{
    public partial class ThisAddIn
    {
        private Timer timer;
        private WebViewHost host;
        private Microsoft.Office.Tools.CustomTaskPane pane;

        private bool suppress;
        private bool paneOpen;
        private bool paneReady;
        private bool pendingOpen;
        private string pendingMode = "inline";
        private int pendingPosition;
        private bool pendingDisplay;

        private string displayTrigger = "dm";
        private string inlineTrigger = "mk";

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr SetFocus(IntPtr hWnd);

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

                host = new WebViewHost { Dock = DockStyle.Fill };
                host.Message += OnHostMessage;
                pane = this.CustomTaskPanes.Add(host, "LaTeX 鍏紡杈撳叆");
                pane.Width = 480;
                pane.Visible = false;
                // Plain HTTP avoids the self-signed certificate in the embedded browser.
                host.Initialize("http://localhost:3001/src/taskpane/index.html?host=webview2&v=34");
                pane.VisibleChanged += delegate
                {
                    if (pane.Visible) host.UpdateBounds();
                };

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
                        "{\n  \"displayTrigger\": \"dm\",\n  \"inlineTrigger\": \"mk\"\n}\n",
                        new UTF8Encoding(false));
                    return;
                }
                var json = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(File.ReadAllText(path));
                if (json.ContainsKey("displayTrigger")) displayTrigger = Convert.ToString(json["displayTrigger"]);
                if (json.ContainsKey("inlineTrigger")) inlineTrigger = Convert.ToString(json["inlineTrigger"]);
            }
            catch (Exception ex)
            {
                Log("config: " + ex.Message);
            }
        }

        private void Poll()
        {
            if (suppress || paneOpen) return;
            try
            {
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
                if (window.Length - (at + length) > 8) return;

                BeginFormula(document, from + at + length, display);
            }
            catch (Exception ex)
            {
                Log("poll: " + ex.Message);
            }
        }

        private void BeginFormula(Word.Document document, int caret, bool display)
        {
            suppress = true;
            paneOpen = true;
            try
            {
                int length = (display ? displayTrigger.Length : inlineTrigger.Length) + 1;
                if (caret - length < 0) return;
                document.Range(caret - length, caret).Delete();

                pendingPosition = caret - length;
                pendingDisplay = display;

                pane.Visible = true;
                string openJson = "{\"type\":\"open\",\"mode\":\"" + (display ? "display" : "inline") + "\"}";
                if (paneReady)
                {
                    host.Post(openJson);
                }
                else
                {
                    pendingOpen = true;
                    pendingMode = display ? "display" : "inline";
                }
                host.FocusContent();
                host.ExecuteScript("(function(){var i=document.getElementById('input');if(i){i.focus();i.select();}})()");
                Log("pane opened display=" + display + " pos=" + pendingPosition);
            }
            catch (Exception ex)
            {
                Log("begin: " + ex);
            }
            finally
            {
                suppress = false;
            }
        }

        private void OnHostMessage(string json)
        {
            try
            {
                var data = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(json);
                if (data == null || !data.ContainsKey("type")) return;
                string type = Convert.ToString(data["type"]);
                if (type == "ready")
                {
                    paneReady = true;
                    Log("pane ready");
                    if (pendingOpen)
                    {
                        pendingOpen = false;
                        host.Post("{\"type\":\"open\",\"mode\":\"" + pendingMode + "\"}");
                        host.FocusContent();
                        host.ExecuteScript("(function(){var i=document.getElementById('input');if(i){i.focus();i.select();}})()");
                    }
                    return;
                }
                if (type != "insert") return;

                bool display = data.ContainsKey("display") && Convert.ToBoolean(data["display"]);
                string docx = data.ContainsKey("docx") ? Convert.ToString(data["docx"]) : null;
                string latex = data.ContainsKey("latex") ? Convert.ToString(data["latex"]) : "";
                string linear = data.ContainsKey("linear") ? Convert.ToString(data["linear"]) : LatexLinear.Convert(latex);

                paneOpen = false;
                suppress = true;
                try
                {
                    pane.Visible = false;
                    InsertFormula(docx, linear, display, pendingPosition);
                }
                finally
                {
                    suppress = false;
                }
            }
            catch (Exception ex)
            {
                Log("message: " + ex);
            }
        }

        private void InsertFormula(string docxBase64, string linear, bool display, int position)
        {
            Word.Document document = Application.ActiveDocument;
            Word.UndoRecord undo = Application.UndoRecord;
            undo.StartCustomRecord("Word LaTeX 鍏紡");
            try
            {
                if (!display && !string.IsNullOrWhiteSpace(linear))
                {
                    // Inline: type the linear form at the caret, convert it to an
                    // equation and leave the caret after the trailing space.
                    Word.Range inline = document.Range(position, position);
                    inline.Text = linear + " ";
                    Word.Range equation = document.Range(position, position + linear.Length);
                    document.OMaths.Add(equation);
                    Word.OMath math = document.OMaths[document.OMaths.Count];
                    math.BuildUp();
                    math.Type = Word.WdOMathType.wdOMathInline;
                    Word.Range inlineParagraph = math.Range.Paragraphs[1].Range;
                    Application.Selection.SetRange(inlineParagraph.End, inlineParagraph.End);
                }
                else if (!string.IsNullOrEmpty(docxBase64))
                {
                    string dir = Path.Combine(Path.GetTempPath(), "WordLatexVsto");
                    Directory.CreateDirectory(dir);
                    string path = Path.Combine(dir, "formula.docx");
                    File.WriteAllBytes(path, Convert.FromBase64String(docxBase64));

                    Word.Range range = document.Range(position, position);
                    range.InsertFile(path, Type.Missing, Type.Missing, Type.Missing);

                    // Fix the equation type and put the caret after its paragraph,
                    // outside the math zone.
                    if (document.OMaths.Count > 0)
                    {
                        Word.OMath math = document.OMaths[document.OMaths.Count];
                        math.Type = display ? Word.WdOMathType.wdOMathDisplay : Word.WdOMathType.wdOMathInline;

                        if (display)
                        {
                            Word.Range paragraph = math.Range.Paragraphs[1].Range;
                            Application.Selection.SetRange(paragraph.End, paragraph.End);
                        }
                        else
                        {
                            // InsertFile is block-level: drop the paragraph mark
                            // before the equation so it joins the current line.
                            Word.Range equationParagraph = math.Range.Paragraphs[1].Range;
                            if (equationParagraph.Start > 0)
                            {
                                document.Range(equationParagraph.Start - 1, equationParagraph.Start).Delete();
                            }
                            Application.Selection.SetRange(math.Range.End, math.Range.End);
                        }
                    }
                }
                else if (!string.IsNullOrWhiteSpace(linear))
                {
                    Word.Range range = document.Range(position, position);
                    range.Text = linear;
                    document.OMaths.Add(range);
                    Word.OMath math = document.OMaths[document.OMaths.Count];
                    math.BuildUp();
                    math.Type = display ? Word.WdOMathType.wdOMathDisplay : Word.WdOMathType.wdOMathInline;
                }

                Application.Activate();
                try
                {
                    Application.ActiveWindow.Activate();
                    Application.ScreenRefresh();
                    // The hidden WebView2 pane can keep keyboard focus; push it
                    // back to the document window.
                    IntPtr hwnd = (IntPtr)Application.ActiveWindow.Hwnd;
                    SetForegroundWindow(hwnd);
                    SetFocus(hwnd);
                    Application.Selection.SetRange(Application.Selection.Start, Application.Selection.End);
                }
                catch { }
                Log("inserted display=" + display + " docx=" + !string.IsNullOrEmpty(docxBase64));
            }
            catch (Exception ex)
            {
                Log("insert: " + ex);
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }

        private void InternalStartup()
        {
            this.Startup += new EventHandler(ThisAddIn_Startup);
            this.Shutdown += new EventHandler(ThisAddIn_Shutdown);
        }
    }
}

