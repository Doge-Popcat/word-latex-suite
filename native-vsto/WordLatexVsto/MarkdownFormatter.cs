using System;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace WordLatexVsto
{
    /// <summary>
    /// Markdown-ish shorthand for plain Word text: **bold**, ==highlight==,
    /// ~~strike~~, `code`, # headings, - bullets and 1. numbered lists.
    /// Runs from the polling timer and only reacts to completed markers.
    /// </summary>
    internal static class MarkdownFormatter
    {
        private static readonly Regex Bold = new Regex(@"\*\*(\S(?:[^*\r\n]*?\S)?)\*\*$");
        private static readonly Regex Highlight = new Regex(@"==(\S(?:[^=\r\n]*?\S)?)==$");
        private static readonly Regex Strike = new Regex(@"~~(\S(?:[^~\r\n]*?\S)?)~~$");
        private static readonly Regex Code = new Regex(@"`(\S(?:[^`\r\n]*?\S)?)`$");
        private static readonly Regex Italic = new Regex(@"(?<!\*)\*(\S(?:[^*\r\n]*?\S)?)\*(?!\*)");
        private static readonly Regex ItalicUnder = new Regex(@"(?<!_)_(\S(?:[^_\r\n]*?\S)?)_(?!_)");
        private static readonly Regex Heading = new Regex(@"^(#{1,6})\s");
        private static readonly Regex Bullet = new Regex(@"^[-*]\s");
        private static readonly Regex Numbered = new Regex(@"^\d+\.\s");
        private static readonly Regex Quote = new Regex(@"^>\s");

        public static bool TryFormat(Word.Application app)
        {
            try
            {
                Word.Selection selection = app.Selection;
                if (selection == null) return false;
                if (selection.Type == Word.WdSelectionType.wdSelectionNormal)
                {
                    try
                    {
                        if (selection.OMaths.Count > 0) return false;
                    }
                    catch { }
                }

                Word.Range paragraph = selection.Paragraphs[1].Range;
                int caret = selection.Start;
                int start = paragraph.Start;
                int offset = caret - start;
                if (offset <= 0) return false;

                string text = paragraph.Text ?? "";
                if (text.EndsWith("\r")) text = text.Substring(0, text.Length - 1);
                if (offset > text.Length) offset = text.Length;
                string before = text.Substring(0, offset).TrimEnd();

                // Paragraph-level markers, applied right after the space.
                Match heading = Heading.Match(before);
                if (heading.Success) return ApplyHeading(app, paragraph, start, heading.Length, heading.Groups[1].Length);

                // Unordered lists are disabled for now: Word's own bullet
                // handling takes precedence and fights the formatter.
                Match numbered = Numbered.Match(before);
                if (numbered.Success) return ApplyList(app, paragraph, start, numbered.Length, false);
                Match quote = Quote.Match(before);
                if (quote.Success) return ApplyQuote(app, paragraph, start, quote.Length);

                // Inline markers, applied when the closing marker is typed.
                return ApplyInline(app, paragraph, start, before, Bold, "bold")
                    || ApplyInline(app, paragraph, start, before, Highlight, "highlight")
                    || ApplyInline(app, paragraph, start, before, Strike, "strike")
                    || ApplyInline(app, paragraph, start, before, Code, "code")
                    || ApplyInline(app, paragraph, start, before, Italic, "italic")
                    || ApplyInline(app, paragraph, start, before, ItalicUnder, "italic");
            }
            catch
            {
                return false;
            }
        }

        private static bool ApplyHeading(Word.Application app, Word.Range paragraph, int start, int markerLength, int level)
        {
            Word.WdBuiltinStyle style = level <= 1 ? Word.WdBuiltinStyle.wdStyleHeading1
                : level == 2 ? Word.WdBuiltinStyle.wdStyleHeading2
                : level == 3 ? Word.WdBuiltinStyle.wdStyleHeading3
                : Word.WdBuiltinStyle.wdStyleHeading4;
            object styleObject = style;
            paragraph.set_Style(ref styleObject);
            app.ActiveDocument.Range(start, start + markerLength).Delete();
            return true;
        }

        private static bool ApplyList(Word.Application app, Word.Range paragraph, int start, int markerLength, bool bullet)
        {
            if (bullet) paragraph.ListFormat.ApplyBulletDefault();
            else paragraph.ListFormat.ApplyNumberDefault();
            app.ActiveDocument.Range(start, start + markerLength).Delete();
            return true;
        }

        private static bool ApplyQuote(Word.Application app, Word.Range paragraph, int start, int markerLength)
        {
            object quoteStyle = Word.WdBuiltinStyle.wdStyleQuote;
            paragraph.set_Style(ref quoteStyle);
            app.ActiveDocument.Range(start, start + markerLength).Delete();
            return true;
        }

        private static bool ApplyInline(Word.Application app, Word.Range paragraph, int start,
            string before, Regex pattern, string kind)
        {
            Match match = pattern.Match(before);
            if (!match.Success) return false;
            string content = match.Groups[1].Value;
            if (content.Length == 0) return false;

            int markerLength = match.Length - content.Length; // opening + closing
            int opening = match.Index;
            int innerStart = start + opening + markerLength / 2;
            int innerEnd = innerStart + content.Length;

            Word.Range inner = app.ActiveDocument.Range(innerStart, innerEnd);
            switch (kind)
            {
                case "bold":
                    inner.Font.Bold = 1;
                    break;
                case "highlight":
                    inner.HighlightColorIndex = Word.WdColorIndex.wdYellow;
                    break;
                case "strike":
                    inner.Font.StrikeThrough = 1;
                    break;
                case "code":
                    inner.Font.Name = "Consolas";
                    break;
                case "italic":
                    inner.Font.Italic = 1;
                    break;
            }

            // Remove the closing marker first, then the opening one.
            app.ActiveDocument.Range(innerEnd, innerEnd + markerLength / 2).Delete();
            app.ActiveDocument.Range(start + opening, start + opening + markerLength / 2).Delete();
            return true;
        }
    }
}







