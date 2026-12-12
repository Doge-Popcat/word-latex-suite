using System;
using System.Text;
using System.Xml;

namespace WordLatexVsto
{
    /// <summary>
    /// Minimal OMML -> LaTeX converter used when the user clicks an existing
    /// Word equation. It covers the structures the pane can emit; unknown
    /// elements fall back to their text content.
    /// </summary>
    public static class OmmlToLatex
    {
        private const string M = "http://schemas.openxmlformats.org/officeDocument/2006/math";

        public static string Convert(string wordOpenXml)
        {
            if (string.IsNullOrEmpty(wordOpenXml)) return "";
            try
            {
                var doc = new XmlDocument();
                doc.LoadXml(wordOpenXml);
                XmlElement math = FindFirst(doc.DocumentElement, "oMath");
                if (math == null) return "";
                string latex = Children(math);
                return latex.Trim();
            }
            catch
            {
                return "";
            }
        }

        private static XmlElement FindFirst(XmlElement root, string localName)
        {
            if (root == null) return null;
            if (root.LocalName == localName && root.NamespaceURI == M) return root;
            foreach (XmlNode node in root.ChildNodes)
            {
                var element = node as XmlElement;
                if (element == null) continue;
                XmlElement found = FindFirst(element, localName);
                if (found != null) return found;
            }
            return null;
        }

        private static string Children(XmlElement parent)
        {
            if (parent == null) return "";
            var builder = new StringBuilder();
            foreach (XmlNode node in parent.ChildNodes)
            {
                var element = node as XmlElement;
                if (element != null && element.NamespaceURI == M)
                {
                    builder.Append(ConvertElement(element));
                }
            }
            return builder.ToString();
        }

        private static string Child(XmlElement parent, string name)
        {
            if (parent == null) return "";
            foreach (XmlNode node in parent.ChildNodes)
            {
                var element = node as XmlElement;
                if (element != null && element.LocalName == name && element.NamespaceURI == M)
                {
                    return Children(element);
                }
            }
            return "";
        }

        private static string Property(XmlElement parent, string container, string property)
        {
            XmlElement box = FindChild(parent, container);
            if (box == null) return "";
            XmlElement value = FindChild(box, property);
            if (value == null) return "";
            foreach (XmlAttribute attr in value.Attributes)
            {
                if (attr.LocalName == "val") return attr.Value;
            }
            return "";
        }

        private static XmlElement FindChild(XmlElement parent, string name)
        {
            if (parent == null) return null;
            foreach (XmlNode node in parent.ChildNodes)
            {
                var element = node as XmlElement;
                if (element != null && element.LocalName == name && element.NamespaceURI == M)
                {
                    return element;
                }
            }
            return null;
        }

        private static string ConvertElement(XmlElement element)
        {
            switch (element.LocalName)
            {
                case "r":
                    return ConvertRun(element);
                case "f":
                    return "\\frac{" + Child(element, "num") + "}{" + Child(element, "den") + "}";
                case "sSup":
                    return "{" + Child(element, "e") + "}^{" + Child(element, "sup") + "}";
                case "sSub":
                    return "{" + Child(element, "e") + "}_{" + Child(element, "sub") + "}";
                case "sSubSup":
                    return "{" + Child(element, "e") + "}_{" + Child(element, "sub") + "}^{" + Child(element, "sup") + "}";
                case "rad":
                {
                    string degree = Child(element, "deg");
                    string body = Child(element, "e");
                    return string.IsNullOrWhiteSpace(degree) ? "\\sqrt{" + body + "}" : "\\sqrt[" + degree + "]{" + body + "}";
                }
                case "d":
                    return "\\left" + Delim(Property(element, "dPr", "begChr"), "(") + Children(element) +
                        "\\right" + Delim(Property(element, "dPr", "endChr"), ")");
                case "func":
                    return Child(element, "fName") + "\\left(" + Child(element, "e") + "\\right)";
                case "nary":
                    return ConvertNary(element);
                case "acc":
                    return ConvertAccent(element);
                case "bar":
                    return (Property(element, "barPr", "pos") == "top" ? "\\overline{" : "\\underline{") + Child(element, "e") + "}";
                case "limLow":
                {
                    XmlElement body = FindChild(element, "e");
                    XmlElement group = body == null ? null : FindFirst(body, "groupChr");
                    if (group != null)
                    {
                        string chr = Property(group, "groupChrPr", "chr");
                        if (chr == "⏟")
                            return "\\underbrace{" + Child(group, "e") + "}_{" + Child(element, "lim") + "}";
                        if (chr == "⏞")
                            return "\\overbrace{" + Child(group, "e") + "}_{" + Child(element, "lim") + "}";
                    }
                    return "\\underset{" + Child(element, "lim") + "}{" + Child(element, "e") + "}";
                }
                case "limUpp":
                {
                    XmlElement body = FindChild(element, "e");
                    XmlElement group = body == null ? null : FindFirst(body, "groupChr");
                    if (group != null)
                    {
                        string chr = Property(group, "groupChrPr", "chr");
                        if (chr == "⏞")
                            return "\\overbrace{" + Child(group, "e") + "}^{" + Child(element, "lim") + "}";
                        if (chr == "⏟")
                            return "\\underbrace{" + Child(group, "e") + "}^{" + Child(element, "lim") + "}";
                    }
                    return "\\overset{" + Child(element, "lim") + "}{" + Child(element, "e") + "}";
                }
                case "groupChr":
                {
                    string chr = Property(element, "groupChrPr", "chr");
                    string body = Child(element, "e");
                    if (chr == "⏟") return "\\underbrace{" + body + "}";
                    if (chr == "⏞") return "\\overbrace{" + body + "}";
                    return body;
                }
                case "m":
                    return "\\begin{matrix}" + ConvertMatrix(element) + "\\end{matrix}";
                case "eqArr":
                    return Children(element);
                case "box":
                case "borderBox":
                    return "\\boxed{" + Child(element, "e") + "}";
                case "phant":
                    return Child(element, "e");
                case "oMath":
                    return Children(element);
                default:
                    return Children(element);
            }
        }

        private static string ConvertRun(XmlElement element)
        {
            var builder = new StringBuilder();
            foreach (XmlNode node in element.ChildNodes)
            {
                var text = node as XmlElement;
                if (text != null && text.LocalName == "t" && text.NamespaceURI == M)
                {
                    builder.Append(Escape(text.InnerText));
                }
            }
            return builder.ToString();
        }

        private static string ConvertNary(XmlElement element)
        {
            string chr = Property(element, "naryPr", "chr");
            string command;
            switch (chr)
            {
                case "∫": command = "\\int"; break;
                case "∬": command = "\\iint"; break;
                case "∭": command = "\\iiint"; break;
                case "∮": command = "\\oint"; break;
                case "∑": command = "\\sum"; break;
                case "∏": command = "\\prod"; break;
                default: command = "\\int"; break;
            }
            string sub = Child(element, "sub");
            string sup = Child(element, "sup");
            string body = Child(element, "e");
            return command +
                (string.IsNullOrWhiteSpace(sub) ? "" : "_{" + sub + "}") +
                (string.IsNullOrWhiteSpace(sup) ? "" : "^{" + sup + "}") +
                " " + body;
        }

        private static string ConvertAccent(XmlElement element)
        {
            string chr = Property(element, "accPr", "chr");
            string body = Child(element, "e");
            switch (chr)
            {
                case "̂": return "\\hat{" + body + "}";
                case "̅": return "\\bar{" + body + "}";
                case "̃": return "\\tilde{" + body + "}";
                case "̇": return "\\dot{" + body + "}";
                case "̈": return "\\ddot{" + body + "}";
                case "⃗": return "\\vec{" + body + "}";
                default: return body;
            }
        }

        private static string ConvertMatrix(XmlElement element)
        {
            var builder = new StringBuilder();
            foreach (XmlNode node in element.ChildNodes)
            {
                var row = node as XmlElement;
                if (row == null || row.LocalName != "mr") continue;
                var cells = new System.Collections.Generic.List<string>();
                foreach (XmlNode cellNode in row.ChildNodes)
                {
                    var cell = cellNode as XmlElement;
                    if (cell != null && cell.LocalName == "e") cells.Add(Children(cell));
                }
                if (builder.Length > 0) builder.Append(" \\\\ ");
                builder.Append(string.Join(" & ", cells));
            }
            return builder.ToString();
        }

        private static string Delim(string value, string fallback)
        {
            if (string.IsNullOrEmpty(value) || value == "") return fallback;
            switch (value)
            {
                case "{": return "\\{";
                case "}": return "\\}";
                case "⟨": return "\\langle";
                case "⟩": return "\\rangle";
                default: return value;
            }
        }

        private static string Escape(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return text.Replace("\\", "\\backslash ")
                .Replace("{", "\\{").Replace("}", "\\}")
                .Replace("_", "\\_").Replace("^", "\\^{}")
                .Replace("&", "\\&").Replace("%", "\\%").Replace("#", "\\#");
        }
    }
}
