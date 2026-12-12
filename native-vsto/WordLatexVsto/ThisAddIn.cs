using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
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
        private string lastPollTail;
        private bool tailInit;
        private int pendingPosition;
        private bool pendingDisplay;
        private bool manualPane;
        private bool pendingSettings;
        private bool editingExisting;
        private int editStart;
        private int editEnd;
        private Word.Range editRange;
        private DateTime lastInsertUtc = DateTime.MinValue;
        private bool pendingValid;
        private Word.Document pendingDocument;

        private string displayTrigger = "dm";
        private string inlineTrigger = "mk";
        private string chemistryFont = "Cambria Math";
        private string language = "zh";
        private string mathFont = "Cambria Math";
        private bool triggersEnabled = true;

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr SetFocus(IntPtr hWnd);


        internal static void LogRibbon(string message) { Log(message); }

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
                pane = this.CustomTaskPanes.Add(host, language == "en" ? "LaTeX Formula Input" : "LaTeX 公式输入");
                pane.Width = 480;
                pane.Visible = false;
                AddToolbar();
                host.Initialize("http://localhost:3001/src/taskpane/index." + (language == "en" ? "en." : "") + "html?host=webview2&lang=" + language + "&v=" + DateTime.Now.Ticks);
                pane.VisibleChanged += delegate
                {
                    if (pane.Visible)
                    {
                        host.UpdateBounds();
                        // Pane opened manually (ribbon button): remember the
                        // document caret so Enter still has a valid target.
                        if (!pendingValid)
                        {
                            try
                            {
                                pendingPosition = Application.Selection.Start;
                                pendingValid = true;
                            }
                            catch
                            {
                                /* no document yet */
                            }
                        }
                    }
                    else
                    {
                        paneOpen = false;
                        pendingValid = false;
                    }
                };

                Application.WindowActivate += delegate
                {
                    // mk/dm panes are transient; a manually opened pane stays
                    // open so the user can insert several formulas.
                    try
                    {
                        if (!manualPane && pane != null && pane.Visible) pane.Visible = false;
                    }
                    catch { }
                    pendingValid = false;
                };
                Application.WindowSelectionChange += OnSelectionChange;
                timer = new Timer { Interval = 150 };
                timer.Tick += delegate { Poll(); };
                timer.Start();
                KeyboardWatcher.Start();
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
                KeyboardWatcher.Stop();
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
                if (json.ContainsKey("language")) language = Convert.ToString(json["language"]);
            if (json.ContainsKey("displayTrigger")) displayTrigger = Convert.ToString(json["displayTrigger"]);
                if (json.ContainsKey("inlineTrigger")) inlineTrigger = Convert.ToString(json["inlineTrigger"]);
                if (json.ContainsKey("chemistryFont")) chemistryFont = Convert.ToString(json["chemistryFont"]);
                if (json.ContainsKey("triggersEnabled")) triggersEnabled = Convert.ToBoolean(json["triggersEnabled"]);

                if (!IsValidTrigger(displayTrigger)) displayTrigger = "dm";
                if (!IsValidTrigger(inlineTrigger)) inlineTrigger = "mk";
            }
            catch (Exception ex)
            {
                Log("config: " + ex.Message);
            }
        }

        private void SaveTriggersEnabled(bool value)
        {
            try
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordLatexVsto");
                string path = Path.Combine(dir, "config.json");
                var json = File.Exists(path)
                    ? new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(File.ReadAllText(path))
                    : new Dictionary<string, object>();
                json["triggersEnabled"] = value;
                Directory.CreateDirectory(dir);
                File.WriteAllText(path, new JavaScriptSerializer().Serialize(json), new UTF8Encoding(false));
            }
            catch { }
        }
        private static bool IsValidTrigger(string trigger)
        {
            if (string.IsNullOrWhiteSpace(trigger)) return false;
            if (trigger.Length > 8) return false;
            foreach (char c in trigger)
            {
                if (!char.IsLetter(c)) return false;
            }
            return true;
        }

        private static bool BoundaryOk(Word.Document document, int caret, int length)
        {
            try
            {
                int start = caret - length;
                if (start <= 0) return true;
                string previous = document.Range(start - 1, start).Text;
                if (previous.Length == 0) return true;
                return !(char.IsLetterOrDigit(previous[0]) || previous[0] == '_');
            }
            catch
            {
                return false;
            }
        }

        private static bool EndsWithTrigger(string text, string trigger, out int length)
        {
            length = 0;
            if (text.Length >= trigger.Length + 1 &&
                text.EndsWith(trigger + " ", StringComparison.OrdinalIgnoreCase))
            {
                length = trigger.Length + 1;
                return true;
            }
            if (text.EndsWith(trigger, StringComparison.OrdinalIgnoreCase))
            {
                length = trigger.Length;
                return true;
            }
            return false;
        }

        private void Poll()
        {
            if (suppress || !triggersEnabled) return;
            try
            {
                Word.Selection selection = Application.Selection;
                if (selection == null) return;
                try { if (selection.OMaths.Count > 0) return; } catch { }
                int caret = selection.Start;
                if (caret < 2) return;
                Word.Document document = selection.Document;
                if (document == null) return;

                if (pane == null || !pane.Visible)
                {
                    if (MarkdownFormatter.TryFormat(Application)) return;
                }

                int from = Math.Max(0, caret - 64);
                // Use the original text: ToLowerInvariant can change the length
                // for some characters and would delete the wrong range.
                string text = document.Range(from, caret).Text;
                bool newTail = !tailInit || !string.Equals(text, lastPollTail, StringComparison.Ordinal);
                lastPollTail = text;
                tailInit = true;
                int actualStart = caret - text.Length;
                if (actualStart < 0) actualStart = 0;

                int displayLength;
                int inlineLength;
                bool display = EndsWithTrigger(text, displayTrigger, out displayLength);
                bool inline = EndsWithTrigger(text, inlineTrigger, out inlineLength);
                if (!display && !inline) return;

                // Prefer the physical keyboard hook; fall back to a word
                // boundary so a failed hook never disables mk/dm entirely.
                bool typedDisplay = display && KeyboardWatcher.ConsumeDm();
                bool typedInline = inline && KeyboardWatcher.ConsumeMk();
                // Text fallback: only on freshly changed text (never on text
                // that was already in the document), so a broken keyboard hook
                // cannot make mk/dm stop working entirely.
                if (newTail)
                {
                    if (display && !typedDisplay && BoundaryOk(document, caret, displayLength)) typedDisplay = true;
                    if (inline && !typedInline && BoundaryOk(document, caret, inlineLength)) typedInline = true;
                }
                if (!typedDisplay && !typedInline) return;
                bool useDisplay = typedDisplay;
                int length = useDisplay ? displayLength : inlineLength;
                BeginFormula(document, caret, useDisplay, length);
            }
            catch (Exception ex)
            {
                Log("poll: " + ex.Message);
            }
        }

        private void BeginFormula(Word.Document document, int caret, bool display, int deleteLength)
        {
            manualPane = false;
            editingExisting = false;
            suppress = true;
            paneOpen = true;
            try
            {
                if (caret - deleteLength < 0) return;
                Word.Range target = document.Range(caret - deleteLength, caret);
                string written = target.Text.TrimEnd();
                string expected = display ? displayTrigger : inlineTrigger;
                if (!written.EndsWith(expected, StringComparison.OrdinalIgnoreCase))
                {
                    Log("trigger mismatch, skip: [" + written + "]");
                    return;
                }
                target.Delete();

                pendingDocument = document;
                pendingPosition = caret - deleteLength;
                pendingDisplay = display;
                pendingValid = true;

                EnsurePane();
                if (pane != null) pane.Visible = true;
                string openJson = "{\"type\":\"open\",\"mode\":\"" + (display ? "display" : "inline") +
                    "\",\"chemFont\":\"" + chemistryFont.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"}";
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
                    if (pendingSettings)
                    {
                        pendingSettings = false;
                        host.Post("{\"type\":\"settings\"}");
                    }
                    return;
                }
                if (type == "convert")
                {
                    ConvertSelectionToMath();
                    return;
                }
                if (type == "settings")
                {
                    if (data.ContainsKey("mathFont")) mathFont = Convert.ToString(data["mathFont"]);
                if (data.ContainsKey("triggersEnabled"))
                {
                    triggersEnabled = Convert.ToBoolean(data["triggersEnabled"]);
                    SaveTriggersEnabled(triggersEnabled);
                }
                    var md = data.ContainsKey("markdown") ? data["markdown"] as Dictionary<string, object> : null;
                    if (md != null)
                    {
                        Func<string, bool> flag = key => !md.ContainsKey(key) || Convert.ToBoolean(md[key]);
                        MarkdownFormatter.Options.Enabled = flag("enabled");
                        MarkdownFormatter.Options.Bold = flag("bold");
                        MarkdownFormatter.Options.Italic = flag("italic");
                        MarkdownFormatter.Options.Highlight = flag("highlight");
                        MarkdownFormatter.Options.Strike = flag("strike");
                    }
                    return;
                }
                if (type != "insert") return;

                bool display = data.ContainsKey("display") && Convert.ToBoolean(data["display"]);
                string docx = data.ContainsKey("docx") ? Convert.ToString(data["docx"]) : null;
                string latex = data.ContainsKey("latex") ? Convert.ToString(data["latex"]) : "";
                string linear = data.ContainsKey("linear") ? Convert.ToString(data["linear"]) : LatexLinear.Convert(latex);
                if (string.IsNullOrWhiteSpace(latex))
                {
                    // Empty input: insert nothing (and keep any formula being edited).
                    editingExisting = false;
                    pendingValid = false;
                    if (pane != null)
                    {
                        pane.Visible = manualPane;
                    }
                    return;
                }
                Log("insert msg latex=[" + latex + "] linear=[" + linear + "]");

                int position = pendingValid ? pendingPosition : Application.Selection.Start;
                if (manualPane)
                {
                    // The manual pane stays open: always use the current Word
                    // caret, not the position where the pane was first opened.
                    try { position = Application.Selection.Start; } catch { }
                }
                try
                {
                    Word.Document active = Application.ActiveDocument;
                    if (active != null && pendingDocument != active) pendingDocument = active;
                }
                catch { }
                if (editingExisting)
                {
                    bool stillThere = false;
                    try
                    {
                        Word.Document targetDoc = pendingDocument ?? Application.ActiveDocument;
                        if (targetDoc != null && editRange != null)
                        {
                            foreach (Word.OMath candidate in targetDoc.OMaths)
                            {
                                if (candidate.Range.Start == editRange.Start &&
                                    candidate.Range.End == editRange.End)
                                {
                                    stillThere = true;
                                    break;
                                }
                            }
                        }
                    }
                    catch { }
                    if (stillThere)
                    {
                        try { editRange.Delete(); } catch (Exception ex) { Log("edit delete: " + ex.Message); }
                        position = editStart;
                    }
                    else
                    {
                        // The equation moved/was edited: never delete a stale
                        // range; fall back to the current caret.
                        try { position = Application.Selection.Start; } catch { }
                    }
                    editingExisting = false;
                    editRange = null;
                }
                pendingValid = false;

                paneOpen = false;
                suppress = true;
                try
                {
                    if (!manualPane) pane.Visible = false;
                    InsertFormula(docx, linear, display, position);
                    lastInsertUtc = DateTime.UtcNow;
                    if (manualPane)
                    {
                        // Keep the manual pane open for repeated insertions.
                        try
                        {
                            pendingPosition = Application.Selection.Start;
                            pendingValid = true;
                        }
                        catch { }
                        pane.Visible = true;
                    }
                }
                finally
                {
                    suppress = false;
                    pendingDocument = null;
                }
            }
            catch (Exception ex)
            {
                Log("message: " + ex);
            }
        }

        private static Word.OMath FindMath(Word.Document document, int start, int end)
        {
            try
            {
                foreach (Word.OMath candidate in document.OMaths)
                {
                    if (candidate.Range.Start <= start && candidate.Range.End >= end)
                    {
                        return candidate;
                    }
                }
            }
            catch { }
            return null;
        }

        private void InsertFormula(string docxBase64, string linear, bool display, int position)
        {
            Word.Document document = pendingDocument != null ? pendingDocument : Application.ActiveDocument;
            Word.UndoRecord undo = Application.UndoRecord;
            undo.StartCustomRecord("Word LaTeX 鍏紡");
            try
            {
                try
                {
                    foreach (Word.OMath existing in document.OMaths)
                    {
                        if (position > existing.Range.Start && position < existing.Range.End)
                        {
                            position = existing.Range.End;
                        }
                    }
                }
                catch { }

                if (!display && !string.IsNullOrWhiteSpace(linear))
                {
                    // Word fails to build an equation that touches a full-width
                    // bracket; give it a clean space boundary first.
                    try
                    {
                        string previous = position > 0 ? document.Range(position - 1, position).Text : "";
                        if (previous.Length > 0 && "（）()【】《》「」“”".IndexOf(previous[0]) >= 0)
                        {
                            document.Range(position, position).Text = " ";
                            position++;
                        }
                    }
                    catch { }

                    // Inline: type the linear form at the caret, convert it to an
                    // equation and leave the caret after the trailing space.
                    Word.Range inline = document.Range(position, position);
                    inline.Text = linear + " ";
                    Word.Range equation = document.Range(position, position + linear.Length);
                    document.OMaths.Add(equation);
                    Word.OMath math = null;
                    foreach (Word.OMath candidate in document.OMaths)
                    {
                        if (candidate.Range.Start <= equation.Start && candidate.Range.End >= equation.End)
                        {
                            math = candidate;
                            break;
                        }
                    }
                    if (math == null)
                    {
                        Log("inline: new OMath not found");
                        return;
                    }
                    math.BuildUp();
                    try { Log("built sSub=" + math.Range.WordOpenXML.Contains("<m:sSub>") + " text=[" + math.Range.Text.Replace("\r", "|").Replace("\n", "|") + "]"); } catch { }
                    try { math.Range.Font.Name = mathFont; } catch { }
                    math.Type = Word.WdOMathType.wdOMathInline;
                    if (linear.IndexOf('"') >= 0)
                    {
                        math.Range.Font.Name = chemistryFont;
                    }
                    // Put the caret after the trailing space, outside the Word
                    // equation editing box; only skip it when it really exists.
                    int after = math.Range.End;
                    try
                    {
                        if (after < document.Content.End && document.Range(after, after + 1).Text == " ") after++;
                    }
                    catch { }
                    if (after > document.Content.End) after = math.Range.End;
                    Application.Selection.SetRange(after, after);
                }
                else if (!string.IsNullOrEmpty(docxBase64))
                {
                    string dir = Path.Combine(Path.GetTempPath(), "WordLatexVsto");
                    Directory.CreateDirectory(dir);
                    string path = Path.Combine(dir, "formula.docx");
                    File.WriteAllBytes(path, Convert.FromBase64String(docxBase64));

                    Word.Range range = document.Range(position, position);
                    range.InsertFile(path, Type.Missing, Type.Missing, Type.Missing);

                    if (document.OMaths.Count > 0)
                    {
                        Word.OMath math = FindMath(document, position, range.End);
                        if (math != null)
                        {
                            math.Type = display ? Word.WdOMathType.wdOMathDisplay : Word.WdOMathType.wdOMathInline;
                            Word.Range paragraph = math.Range.Paragraphs[1].Range;
                            if (display)
                            {
                                // InsertFile leaves an extra empty paragraph after
                                // the display equation; remove it once.
                                try
                                {
                                    Word.Range next = paragraph.Next();
                                    if (next != null && next.Text != null && next.Text.Trim().Length == 0)
                                    {
                                        next.Delete();
                                        paragraph = math.Range.Paragraphs[1].Range;
                                    }
                                }
                                catch { }
                            }
                            Application.Selection.SetRange(paragraph.End, paragraph.End);
                        }
                        else
                        {
                            Log("docx: new OMath not found");
                        }
                    }
                }
                else if (!string.IsNullOrWhiteSpace(linear))
                {
                    Word.Range range = document.Range(position, position);
                    range.Text = linear;
                    document.OMaths.Add(range);
                    Word.OMath math = FindMath(document, range.Start, range.End);
                    if (math == null)
                    {
                        Log("linear: new OMath not found");
                        return;
                    }
                    math.BuildUp();
                    try { Log("built sSub=" + math.Range.WordOpenXML.Contains("<m:sSub>") + " text=[" + math.Range.Text.Replace("\r", "|").Replace("\n", "|") + "]"); } catch { }
                    try { math.Range.Font.Name = mathFont; } catch { }
                    math.Type = display ? Word.WdOMathType.wdOMathDisplay : Word.WdOMathType.wdOMathInline;
                }

                Application.Activate();
                try
                {
                    Application.ActiveWindow.Activate();
                    Application.ScreenRefresh();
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

        private Office.CommandBarButton toolbarOpen;
        private Office.CommandBarButton toolbarConvert;

        private void EnsurePane()
        {
            try
            {
                if (pane != null)
                {
                    try
                    {
                        if (Application.ActiveWindow != null && pane.Window == Application.ActiveWindow) return;
                    }
                    catch { }
                    try { this.CustomTaskPanes.Remove(pane); } catch { }
                    try { if (host != null) host.Dispose(); } catch { }
                    paneReady = false;
                    pendingOpen = false;
                    pane = null;
                }
                host = new WebViewHost { Dock = DockStyle.Fill };
                host.Message += OnHostMessage;
                string title = language == "en" ? "LaTeX Formula Input" : "LaTeX \u516C\u5F0F\u8F93\u5165";
                pane = this.CustomTaskPanes.Add(host, title, Application.ActiveWindow);
                pane.Width = 480;
                pane.Visible = false;
                host.Initialize("http://localhost:3001/src/taskpane/index." + (language == "en" ? "en." : "") +
                    "html?host=webview2&lang=" + language + "&v=" + DateTime.Now.Ticks);
                pane.VisibleChanged += delegate
                {
                    if (pane.Visible) { host.UpdateBounds(); }
                    else { paneOpen = false; pendingValid = false; }
                };
            }
            catch (Exception ex)
            {
                Log("ensure pane: " + ex);
            }
        }

        private void AddToolbar()
        {
            try
            {
                Office.CommandBar bar;
                try
                {
                    bar = Application.CommandBars["LaTeX Suite"];
                }
                catch
                {
                    bar = Application.CommandBars.Add(language == "en" ? "LaTeX Suite" : "LaTeX Suite", Office.MsoBarPosition.msoBarTop, false, true);
                }
                bar.Visible = true;
                if (bar.Controls.Count == 0)
                {
                    toolbarOpen = (Office.CommandBarButton)bar.Controls.Add(
                        Office.MsoControlType.msoControlButton, Type.Missing, Type.Missing, Type.Missing, true);
                    toolbarOpen.Caption = language == "en" ? "Formula Input" : "公式输入";
                    toolbarOpen.Tag = "open";
                    toolbarOpen.Click += OnToolbarOpen;
                }
                Log("toolbar ok");
            }
            catch (Exception ex)
            {
                Log("toolbar: " + ex);
            }
        }

        private void OnToolbarOpen(Office.CommandBarButton ctrl, ref bool cancelDefault)
        {
            OpenPaneManual();
        }

        private void OnToolbarConvert(Office.CommandBarButton ctrl, ref bool cancelDefault)
        {
            ConvertSelectionToMath();
        }

        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new Ribbon1();
        }

        private void OnSelectionChange(Word.Selection selection)
        {
            try
            {
                if (suppress || !paneReady) return;
                if (pane == null || !pane.Visible) return;
                if ((DateTime.UtcNow - lastInsertUtc).TotalMilliseconds < 1200) return;
                if (selection == null) return;
                if (selection.OMaths.Count == 0)
                {
                    // Moved out of the equation: never reuse the old range.
                    editingExisting = false;
                    editRange = null;
                    return;
                }
                // Only a click (collapsed caret) inside the equation opens the
                // editor; dragging a selection must stay in Word so Backspace
                // can delete it.
                if (selection.Type != Word.WdSelectionType.wdSelectionIP) return;
                Word.OMath math = selection.OMaths[1];
                editStart = math.Range.Start;
                editEnd = math.Range.End;
                editRange = math.Range.Duplicate;
                editingExisting = true;
                pendingDocument = selection.Document;
                pendingPosition = editStart;
                pendingValid = true;
                pendingDisplay = math.Type == Word.WdOMathType.wdOMathDisplay;
                string latex = "";
                try { latex = OmmlToLatex.Convert(math.Range.WordOpenXML); } catch { }
                if (string.IsNullOrWhiteSpace(latex)) latex = math.Range.Text;
                string text = latex.Replace("\r", " ").Replace("\n", " ");
                string json = "{\"type\":\"edit\",\"text\":\"" + EscapeJson(text) +
                    "\",\"display\":" + (pendingDisplay ? "true" : "false") + "}";
                EnsurePane();
                if (pane != null) pane.Visible = true;
                host.Post(json);
                host.FocusContent();
            }
            catch (Exception ex)
            {
                Log("selection: " + ex.Message);
            }
        }

        private static string EscapeJson(string value)
        {
            if (value == null) return "";
            return value.Replace("\\", "\\\\").Replace("\"", "\\\"");
        }

        public void ShowSettings()
        {
            try
            {
                if (paneReady) host.Post("{\"type\":\"settings\"}");
                else pendingSettings = true;
            }
            catch (Exception ex)
            {
                Log("show settings: " + ex);
            }
        }

        public void OpenPaneManual()
        {
            try
            {
                manualPane = true;
                editingExisting = false;
                pendingPosition = Application.Selection.Start;
                pendingValid = true;
                pendingMode = "inline";
                pendingDisplay = false;
                if (pane == null) return;
                EnsurePane();
                if (pane != null) pane.Visible = true;
                if (paneReady)
                {
                    string json = "{\"type\":\"open\",\"mode\":\"inline\",\"chemFont\":\"" +
                        chemistryFont.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"}";
                    host.Post(json);
                }
                else
                {
                    pendingOpen = true;
                }
                host.FocusContent();
                Log("manual open at " + pendingPosition);
            }
            catch (Exception ex)
            {
                Log("manual open: " + ex);
            }
        }

        public void ConvertSelectionToMath()
        {
            try
            {
                Word.Document document = Application.ActiveDocument;
                Word.Range selection = Application.Selection.Range;
                string text = selection.Text;
                if (string.IsNullOrWhiteSpace(text)) return;
                if (text.IndexOf('\r') >= 0 || text.IndexOf('\a') >= 0)
                {
                    Log("convert: multi-paragraph/cell selection skipped");
                    return;
                }
                string latex = text.Trim();
                string linear = LatexLinear.Convert(latex);
                selection.Text = linear;
                Word.Range equation = document.Range(selection.Start, selection.Start + linear.Length);
                document.OMaths.Add(equation);
                Word.OMath math = FindMath(document, equation.Start, equation.End);
                if (math == null)
                {
                    Log("convert: new OMath not found");
                    return;
                }
                math.BuildUp();
                math.Type = Word.WdOMathType.wdOMathInline;
                Log("converted selection: " + latex);
            }
            catch (Exception ex)
            {
                Log("convert selection: " + ex);
            }
        }

        private void InternalStartup()
        {
            this.Startup += new EventHandler(ThisAddIn_Startup);
            this.Shutdown += new EventHandler(ThisAddIn_Shutdown);
        }
    }
}







