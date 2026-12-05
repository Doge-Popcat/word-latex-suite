using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace WordLatexVsto
{
    public partial class ThisAddIn
    {
        private Timer timer;
        private bool suppress;
        private bool formOpen;

        private string displayTrigger = "dm";
        private string inlineTrigger = "mk";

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
                var json = new System.Web.Script.Serialization.JavaScriptSerializer()
                    .Deserialize<Dictionary<string, object>>(File.ReadAllText(path));
                if (json.ContainsKey("displayTrigger")) displayTrigger = Convert.ToString(json["displayTrigger"]);
                if (json.ContainsKey("inlineTrigger")) inlineTrigger = Convert.ToString(json["inlineTrigger"]);
            }
            catch (Exception ex)
            {
                Log("config: " + ex.Message);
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

        private void Poll()
        {
            if (suppress || formOpen) return;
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
                if (window.Contains("dm") || window.Contains("mk"))
                    Log("poll window=[" + window + "] caret=" + caret);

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
            formOpen = true;
            try
            {
                int length = (display ? displayTrigger.Length : inlineTrigger.Length) + 1;
                if (caret - length < 0) return;
                Word.Range range = document.Range(caret - length, caret);
                range.Delete();
                int position = caret - length;

                using (var form = new FormulaForm(display))
                {
                    DialogResult result = form.ShowDialog();
                    if (result == DialogResult.OK && !string.IsNullOrWhiteSpace(form.Latex))
                    {
                        InsertFormula(form.Latex, display, position);
                    }
                }
            }
            catch (Exception ex)
            {
                Log("begin: " + ex);
            }
            finally
            {
                formOpen = false;
                suppress = false;
            }
        }

        private void InsertFormula(string latex, bool display, int position)
        {
            string linear = LatexLinear.Convert(latex);
            if (string.IsNullOrWhiteSpace(linear)) return;

            Word.Document document = Application.ActiveDocument;
            Word.UndoRecord undo = Application.UndoRecord;
            undo.StartCustomRecord("Word LaTeX 公式");
            try
            {
                if (display)
                {
                    Word.Range block = document.Range(position, position);
                    block.Text = "\r" + linear + " \r";
                    int equationStart = position + 1;
                    Word.Range equation = document.Range(equationStart, equationStart + linear.Length);
                    document.OMaths.Add(equation);
                    Word.OMath math = document.OMaths[document.OMaths.Count];
                    math.BuildUp();
                    math.Type = Word.WdOMathType.wdOMathDisplay;
                    // Put the caret at the start of the paragraph after the formula.
                    Word.Range paragraph = math.Range.Paragraphs[1].Range;
                    Application.Selection.SetRange(paragraph.End, paragraph.End);
                }
                else
                {
                    Word.Range inline = document.Range(position, position);
                    inline.Text = linear + " ";
                    Word.Range equation = document.Range(position, position + linear.Length);
                    document.OMaths.Add(equation);
                    Word.OMath math = document.OMaths[document.OMaths.Count];
                    math.BuildUp();
                    math.Type = Word.WdOMathType.wdOMathInline;
                    // The trailing space sits outside the equation, so the caret
                    // after it is in normal text.
                    Application.Selection.SetRange(position + linear.Length + 1, position + linear.Length + 1);
                }

                Application.Activate();
                Log("inserted display=" + display + " source=" + latex + " linear=" + linear);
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
