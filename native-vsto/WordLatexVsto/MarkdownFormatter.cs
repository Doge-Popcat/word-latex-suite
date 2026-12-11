using System;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace WordLatexVsto
{
    internal static class MarkdownFormatter
    {
        public static class Options
        {
            public static bool Enabled = true;
            public static bool Bold = true;
            public static bool Highlight = true;
            public static bool Italic = true;
            public static bool Strike = true;
        }

        private static readonly Regex Bold = new Regex(@"\*\*(\S(?:[^*\r\n]*?\S)?)\*\*$");
        private static readonly Regex Highlight = new Regex(@"==(\S(?:[^=\r\n]*?\S)?)==$");
        private static readonly Regex Strike = new Regex(@"~~(\S(?:[^~\r\n]*?\S)?)~~$");
        private static readonly Regex Italic = new Regex(@"(?<!\*)\*(\S(?:[^*\r\n]*?\S)?)\*(?!\*)$");
        private static readonly Regex ItalicUnder = new Regex(@"(?<!_)_(\S(?:[^_\r\n]*?\S)?)_(?!_)$");

        public static bool TryFormat(Word.Application app)
        {
            try
            {
                Word.Selection selection = app.Selection;
                if (selection == null) return false;
                Word.Range paragraph = selection.Paragraphs[1].Range;
                int start = paragraph.Start;
                int caret = selection.Start;
                if (caret <= start) return false;
                string text = paragraph.Text ?? "";
                if (text.EndsWith("\r")) text = text.Substring(0, text.Length - 1);
                int offset = Math.Min(caret - start, text.Length);
                string before = text.Substring(0, offset);
                if (!Options.Enabled) return false;
                return (Options.Bold && Apply(app, start, before, Bold, "bold"))
                    || (Options.Highlight && Apply(app, start, before, Highlight, "highlight"))
                    || (Options.Strike && Apply(app, start, before, Strike, "strike"))
                    || (Options.Italic && Apply(app, start, before, Italic, "italic"))
                    || (Options.Italic && Apply(app, start, before, ItalicUnder, "italic"));

            }
            catch { return false; }
        }

        private static bool Apply(Word.Application app, int start, string before, Regex pattern, string kind)
        {
            Match match = pattern.Match(before);
            if (!match.Success) return false;
            string content = match.Groups[1].Value;
            if (content.Length == 0) return false;
            int marker = (match.Length - content.Length) / 2;
            int innerStart = start + match.Index + marker;
            int innerEnd = innerStart + content.Length;
            Word.Range inner = app.ActiveDocument.Range(innerStart, innerEnd);
            if (kind == "bold") inner.Font.Bold = 1;
            else if (kind == "highlight") inner.HighlightColorIndex = Word.WdColorIndex.wdYellow;
            else if (kind == "strike") inner.Font.StrikeThrough = 1;
            else inner.Font.Italic = 1;
            app.ActiveDocument.Range(innerEnd, innerEnd + marker).Delete();
            app.ActiveDocument.Range(start + match.Index, start + match.Index + marker).Delete();
            return true;
        }
    }
}


