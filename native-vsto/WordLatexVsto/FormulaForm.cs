using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace WordLatexVsto
{
    /// <summary>Small formula input window with LaTeX Suite style expansion.</summary>
    public sealed class FormulaForm : Form
    {
        private readonly TextBox box;
        private readonly List<SnippetDef> snippets = SnippetEngine.Sorted();
        private bool expanding;

        public FormulaForm(bool display)
        {
            Text = display ? "行间公式（Enter 插入，Esc 取消）" : "行内公式（Enter 插入，Esc 取消）";
            FormBorderStyle = FormBorderStyle.FixedToolWindow;
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;
            Width = 760;
            Height = 130;
            MinimizeBox = false;
            MaximizeBox = false;

            box = new TextBox
            {
                Dock = DockStyle.Fill,
                Font = new Font("Consolas", 14f),
                Multiline = false,
            };
            Controls.Add(box);
            box.KeyDown += OnKeyDown;
            box.TextChanged += OnTextChanged;
            Shown += delegate { box.Focus(); };
        }

        public string Latex
        {
            get { return box.Text; }
        }

        private static bool IsAuto(SnippetDef def)
        {
            return !string.IsNullOrEmpty(def.Action) || (def.Options ?? "").IndexOf('A') >= 0;
        }

        private static bool TriggerEndsWith(SnippetDef def, char last)
        {
            if (def.IsRegex) return true;
            string trigger = def.Trigger ?? "";
            return trigger.Length > 0 && trigger[trigger.Length - 1] == last;
        }

        private void OnTextChanged(object sender, EventArgs e)
        {
            if (expanding) return;
            string value = box.Text;
            int caret = box.SelectionStart;
            if (caret <= 0) return;

            char last = value[caret - 1];
            if (last == ' ')
            {
                string before = value.Substring(0, caret - 1);
                var exp = SnippetEngine.ExpandAtCaret(before, before.Length, snippets);
                if (exp != null && IsAuto(exp.Snippet))
                {
                    Apply(exp.Text + value.Substring(caret), exp.Caret);
                }
            }
            else if (!char.IsLetterOrDigit(last) && last != '_')
            {
                var exp = SnippetEngine.ExpandAtCaret(value, caret, snippets);
                if (exp != null && IsAuto(exp.Snippet) && TriggerEndsWith(exp.Snippet, last))
                {
                    Apply(exp.Text, exp.Caret);
                }
            }
        }

        private void Apply(string text, int caret)
        {
            expanding = true;
            try
            {
                box.Text = text;
                box.SelectionStart = Math.Max(0, Math.Min(caret, box.Text.Length));
            }
            finally
            {
                expanding = false;
            }
        }

        private void OnKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                DialogResult = DialogResult.OK;
                Close();
            }
            else if (e.KeyCode == Keys.Escape)
            {
                e.SuppressKeyPress = true;
                DialogResult = DialogResult.Cancel;
                Close();
            }
        }
    }
}
