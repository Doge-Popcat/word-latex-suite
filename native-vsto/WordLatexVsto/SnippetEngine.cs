using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace WordLatexVsto
{
    internal sealed class SnippetDef
    {
        public string Trigger;
        public bool IsRegex;
        public string Replacement;
        public string Options;
        public int Priority;
        public string Action;
    }

    internal sealed class Expansion
    {
        public string Text;
        public int Caret;
        public SnippetDef Snippet;
        public int MatchStart;
        public int MatchLength;
    }

    /// <summary>
    /// Port of the TypeScript snippet engine: literal and regex triggers,
    /// priority, longest-match, word boundary and macro guards.
    /// </summary>
    internal static class SnippetEngine
    {
        public static List<SnippetDef> Sorted()
        {
            var list = new List<SnippetDef>(Snippets.All);
            // Stable insertion sort: priority desc, original order otherwise.
            for (int i = 1; i < list.Count; i++)
            {
                var current = list[i];
                int j = i - 1;
                while (j >= 0 && list[j].Priority < current.Priority)
                {
                    list[j + 1] = list[j];
                    j--;
                }
                list[j + 1] = current;
            }
            return list;
        }

        public static Expansion ExpandAtCaret(string input, int caret, List<SnippetDef> defs)
        {
            if (caret < 0 || caret > input.Length) return null;
            string before = input.Substring(0, caret);
            Expansion best = null;

            foreach (var def in defs)
            {
                int length;
                string[] captures;
                if (!Match(def, before, out length, out captures)) continue;
                int start = caret - length;
                if (InsideMacro(before, start)) continue;

                if (best == null ||
                    def.Priority > best.Snippet.Priority ||
                    (def.Priority == best.Snippet.Priority && length > best.MatchLength))
                {
                    string replacement = Build(def.Replacement, captures);
                    best = new Expansion
                    {
                        Snippet = def,
                        MatchStart = start,
                        MatchLength = length,
                        Text = input.Substring(0, start) + replacement + input.Substring(caret),
                        Caret = start + replacement.Length,
                    };
                }
            }

            return best;
        }

        private static bool Match(SnippetDef def, string before, out int length, out string[] captures)
        {
            length = 0;
            captures = new string[0];

            if (def.IsRegex)
            {
                try
                {
                    var regex = new Regex("(?:" + def.Trigger + ")$");
                    var match = regex.Match(before);
                    if (!match.Success) return false;
                    length = match.Length;
                    captures = new string[match.Groups.Count - 1];
                    for (int i = 1; i < match.Groups.Count; i++) captures[i - 1] = match.Groups[i].Value;
                    return true;
                }
                catch
                {
                    return false;
                }
            }

            string trigger = def.Trigger ?? "";
            if (trigger.Length == 0 || before.Length < trigger.Length) return false;
            if (!before.EndsWith(trigger, StringComparison.Ordinal)) return false;

            if (before.Length > trigger.Length)
            {
                char prev = before[before.Length - trigger.Length - 1];
                if ((def.Options ?? "").IndexOf('w') >= 0 && (char.IsLetterOrDigit(prev) || prev == '_'))
                    return false;
            }

            length = trigger.Length;
            return true;
        }

        private static bool InsideMacro(string text, int start)
        {
            int i = start - 1;
            while (i >= 0 && char.IsLetter(text[i])) i--;
            return i >= 0 && text[i] == '\\';
        }

        private static string Build(string replacement, string[] captures)
        {
            if (string.IsNullOrEmpty(replacement)) return "";
            var sb = new StringBuilder();
            int i = 0;
            while (i < replacement.Length)
            {
                char c = replacement[i];
                if (c == '[' && i + 1 < replacement.Length && replacement[i + 1] == '[')
                {
                    int close = replacement.IndexOf("]]", i + 2, StringComparison.Ordinal);
                    if (close > 0)
                    {
                        int index;
                        if (int.TryParse(replacement.Substring(i + 2, close - i - 2), out index))
                        {
                            sb.Append(index >= 0 && index < captures.Length ? captures[index] : "");
                            i = close + 2;
                            continue;
                        }
                    }
                }
                else if (c == '$')
                {
                    // $0, $1, ${0:default}, \$ escapes
                    if (i + 1 < replacement.Length && replacement[i + 1] == '$')
                    {
                        sb.Append('$');
                        i += 2;
                        continue;
                    }
                    if (i + 1 < replacement.Length && replacement[i + 1] == '{')
                    {
                        int close = replacement.IndexOf('}', i + 2);
                        if (close > 0)
                        {
                            string body = replacement.Substring(i + 2, close - i - 2);
                            int colon = body.IndexOf(':');
                            if (colon >= 0) sb.Append(body.Substring(colon + 1));
                            i = close + 1;
                            continue;
                        }
                    }
                    if (i + 1 < replacement.Length && char.IsDigit(replacement[i + 1]))
                    {
                        i += 2;
                        continue;
                    }
                }
                sb.Append(c);
                i++;
            }
            return sb.ToString();
        }
    }
}
