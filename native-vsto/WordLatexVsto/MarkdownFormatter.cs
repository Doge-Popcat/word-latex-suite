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
        private static readonly Regex Bold = new Regex(@"\*\*(\S(?:[^*
]*?\S)?)\*\*$");
        private static readonly Regex Highlight = new Regex(@"==(\S(?:[^=
]*?\S)?)==$");
        private static readonly Regex Strike = new Regex(@"~~(\S(?:[^~
]*?\S)?)~~$");
        private static readonly Regex Code = new Regex(@"`(\S(?:[^`
]*?\S)?)`$");
        private static readonly Regex Italic = new Regex(@"(?<!\*)\*(\S(?:[^*
]*?\S)?)\*(?!\*)");
        private static readonly Regex ItalicUnder = new Regex(@"(?<!_)_(\S(?:[^_
]*?\S)?)_(?!_)");
        private static readonly Regex Heading = new Regex(@"^(#{1,6})\s");
        private static readonly Regex Bullet = new Regex(@"^[-*]\s");
        private static readonly Regex Numbered = new Regex(@"^\d+\.\s");
        private static readonly Regex Quote = new Regex(@"^>>\s");
        private static readonly Regex Link = new Regex(@"\[([^\]
]+)\]\(([^)
]+)\)$");
        private static readonly Regex Rule = new Regex(@"^(-{3,}|\*{3,}|_{3,})$");
        private static bool inCodeBlock;

        public static class Options
        {
            public static bool Enabled = true;
            public static bool Bold = true;
            public static bool Highlight = true;
            public static bool Italic = true;
            public static bool Strike = true;
            public static bool Code = true;
            public static bool CodeBlock = true;
            public static bool Link = true;
            public static bool Rule = true;
            public static bool Quote = true;
            public static bool Heading = true;
            public static bool List = true;
        }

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
                string rawBefore = text.Substring(0, offset);
                string before = rawBefore.TrimEnd();
                if (!Options.Enabled) return false;

                // Fenced code: a paragraph holding only ``` toggles the mode.
                string trimmed = rawBefore.Trim();
                if (Options.CodeBlock && trimmed == "```")
                {
                    inCodeBlock = !inCodeBlock;
                    paragraph.Text = "";
                    paragraph.Font.Name = "Consolas";
                    return true;
                }
                if (inCodeBlock)
                {
                    paragraph.Font.Name = "Consolas";
                    return false;
                }

                // Paragraph-level markers, applied right after the space.
                if (Options.Heading)
                {
                    Match heading = Heading.Match(rawBefore);
                    if (heading.Success) return ApplyHeading(app, paragraph, start, heading.Length, heading.Groups[1].Length);
                }

                if (Options.Rule && Rule.IsMatch(trimmed)) return ApplyRule(app, paragraph);

                // Unordered lists are disabled for now: Word's own bullet
                // handling takes precedence and fights the formatter.
                if (Options.List)
                {
                    Match numbered = Numbered.Match(rawBefore);
                    if (numbered.Success) return ApplyList(app, paragraph, start, numbered.Length, false);
                }
                if (Options.Quote)
                {
                    Match quote = Quote.Match(rawBefore);
                    if (quote.Success) return ApplyQuote(app, paragraph, start, quote.Length);
                }

                // Inline markers, applied when the closing marker is typed.
                return (Options.Bold && ApplyInline(app, paragraph, start, before, Bold, "bold"))
                    || (Options.Highlight && ApplyInline(app, paragraph, start, before, Highlight, "highlight"))
                    || (Options.Strike && ApplyInline(app, paragraph, start, before, Strike, "strike"))
                    || (Options.Code && ApplyInline(app, paragraph, start, before, Code, "code"))
                    || (Options.Italic && ApplyInline(app, paragraph, start, before, Italic, "italic"))
                    || (Options.Italic && ApplyInline(app, paragraph, start, before, ItalicUnder, "italic"))
                    || (Options.Link && ApplyLink(app, paragraph, start, before));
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
            paragraph.ParagraphFormat.LeftIndent = 18f;
            paragraph.Borders[Word.WdBorderType.wdBorderTop].LineStyle = Word.WdLineStyle.wdLineStyleNone;
            paragraph.Borders[Word.WdBorderType.wdBorderBottom].LineStyle = Word.WdLineStyle.wdLineStyleNone;
            Word.Border border = paragraph.Borders[Word.WdBorderType.wdBorderLeft];
            border.LineStyle = Word.WdLineStyle.wdLineStyleSingle;
            border.LineWidth = Word.WdLineWidth.wdLineWidth300pt;
            app.ActiveDocument.Range(start, start + markerLength).Delete();
            return true;
        }

        private static bool ApplyRule(Word.Application app, Word.Range paragraph)
        {
            paragraph.Text = new string((char)0x2014, 40);
            paragraph.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            return true;
        }

        private static bool ApplyLink(Word.Application app, Word.Range paragraph, int start, string before)
        {
            Match match = Link.Match(before);
            if (!match.Success) return false;
            string text = match.Groups[1].Value;
            string url = match.Groups[2].Value;
            if (text.Length == 0 || url.Length == 0) return false;
            Word.Document document = app.ActiveDocument;
            int begin = start + match.Index;
            document.Range(begin, begin + match.Length).Text = text;
            Word.Range anchor = document.Range(begin, begin + text.Length);
            object address = url;
            object display = text;
            object missing = Type.Missing;
            document.Hyperlinks.Add(anchor, ref address, ref missing, ref missing, ref display);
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















