using System;
using System.Collections.Generic;
using System.Text;

namespace WordLatexVsto
{
    /// <summary>
    /// Small LaTeX -> UnicodeMath (linear format) converter. Word's OMath.BuildUp
    /// understands UnicodeMath, not LaTeX, so this bridges the two for the
    /// constructs the snippet engine produces most often.
    /// </summary>
    internal static class LatexLinear
    {
        private static readonly Dictionary<string, string> Symbols = new Dictionary<string, string>
        {
            { "alpha", "α" }, { "beta", "β" }, { "gamma", "γ" }, { "delta", "δ" },
            { "epsilon", "ε" }, { "varepsilon", "ε" }, { "zeta", "ζ" }, { "eta", "η" },
            { "theta", "θ" }, { "vartheta", "ϑ" }, { "iota", "ι" }, { "kappa", "κ" },
            { "lambda", "λ" }, { "mu", "μ" }, { "nu", "ν" }, { "xi", "ξ" },
            { "pi", "π" }, { "varpi", "ϖ" }, { "rho", "ρ" }, { "varrho", "ϱ" },
            { "sigma", "σ" }, { "varsigma", "ς" }, { "tau", "τ" }, { "upsilon", "υ" },
            { "phi", "φ" }, { "varphi", "φ" }, { "chi", "χ" }, { "psi", "ψ" }, { "omega", "ω" },
            { "Gamma", "Γ" }, { "Delta", "Δ" }, { "Theta", "Θ" }, { "Lambda", "Λ" },
            { "Xi", "Ξ" }, { "Pi", "Π" }, { "Sigma", "Σ" }, { "Upsilon", "Υ" },
            { "Phi", "Φ" }, { "Psi", "Ψ" }, { "Omega", "Ω" },
            { "int", "∫" }, { "iint", "∬" }, { "iiint", "∭" }, { "oint", "∮" },
            { "sum", "∑" }, { "prod", "∏" }, { "coprod", "∐" },
            { "infty", "∞" }, { "partial", "∂" }, { "nabla", "∇" },
            { "pm", "±" }, { "mp", "∓" }, { "times", "×" }, { "div", "÷" },
            { "cdot", "·" }, { "cdots", "⋯" }, { "ldots", "…" }, { "dots", "…" },
            { "le", "≤" }, { "leq", "≤" }, { "ge", "≥" }, { "geq", "≥" },
            { "ne", "≠" }, { "neq", "≠" }, { "approx", "≈" }, { "equiv", "≡" },
            { "sim", "∼" }, { "simeq", "≃" }, { "propto", "∝" }, { "ll", "≪" }, { "gg", "≫" },
            { "in", "∈" }, { "notin", "∉" }, { "subset", "⊂" }, { "subseteq", "⊆" },
            { "supset", "⊃" }, { "supseteq", "⊇" }, { "cup", "∪" }, { "cap", "∩" },
            { "emptyset", "∅" }, { "varnothing", "∅" }, { "forall", "∀" }, { "exists", "∃" },
            { "neg", "¬" }, { "land", "∧" }, { "lor", "∨" }, { "to", "→" }, { "rightarrow", "→" },
            { "leftarrow", "←" }, { "leftrightarrow", "↔" }, { "Rightarrow", "⇒" },
            { "Leftarrow", "⇐" }, { "Leftrightarrow", "⇔" }, { "mapsto", "↦" },
            { "uparrow", "↑" }, { "downarrow", "↓" },
            { "hbar", "ℏ" }, { "ell", "ℓ" }, { "Re", "ℜ" }, { "Im", "ℑ" }, { "aleph", "ℵ" },
            { "angle", "∠" }, { "perp", "⊥" }, { "parallel", "∥" }, { "degree", "°" },
            { "circ", "∘" }, { "prime", "′" }, { "star", "⋆" }, { "ast", "∗" },
            { "langle", "⟨" }, { "rangle", "⟩" }, { "lceil", "⌈" }, { "rceil", "⌉" },
            { "lfloor", "⌊" }, { "rfloor", "⌋" }, { "vert", "|" }, { "Vert", "‖" },
            { "quad", " " }, { "qquad", "  " }, { ",", " " }, { ";", " " }, { ":", " " }, { "!", "" },
        };

        private static readonly Dictionary<string, string> Functions = new Dictionary<string, string>
        {
            { "sin", "sin" }, { "cos", "cos" }, { "tan", "tan" }, { "cot", "cot" },
            { "sec", "sec" }, { "csc", "csc" }, { "arcsin", "arcsin" }, { "arccos", "arccos" },
            { "arctan", "arctan" }, { "sinh", "sinh" }, { "cosh", "cosh" }, { "tanh", "tanh" },
            { "log", "log" }, { "ln", "ln" }, { "lg", "lg" }, { "exp", "exp" },
            { "lim", "lim" }, { "max", "max" }, { "min", "min" }, { "sup", "sup" }, { "inf", "inf" },
            { "det", "det" }, { "gcd", "gcd" }, { "dim", "dim" }, { "ker", "ker" },
        };

        public static string Convert(string latex)
        {
            try
            {
                int i = 0;
                return ConvertSequence(latex, ref i, '\0');
            }
            catch
            {
                return latex;
            }
        }

        private static string ConvertSequence(string s, ref int i, char terminator)
        {
            var sb = new StringBuilder();
            while (i < s.Length)
            {
                char c = s[i];
                if (terminator != '\0' && c == terminator) { i++; break; }
                if (c == '\\')
                {
                    sb.Append(ConvertCommand(s, ref i));
                }
                else if (c == '{')
                {
                    i++;
                    sb.Append(ConvertSequence(s, ref i, '}'));
                }
                else if (c == '}' || c == '&')
                {
                    i++;
                    sb.Append(c == '&' ? "&" : "}");
                }
                else if (c == '^' || c == '_')
                {
                    i++;
                    string arg = ReadArgument(s, ref i);
                    sb.Append(c).Append(Wrap(arg));
                }
                else
                {
                    sb.Append(c);
                    i++;
                }
            }
            return sb.ToString();
        }

        private static string ReadRawGroup(string s, ref int i)
        {
            while (i < s.Length && s[i] == ' ') i++;
            if (i >= s.Length) return "";
            if (s[i] != '{')
            {
                char single = s[i];
                i++;
                return single.ToString();
            }
            int depth = 0;
            int start = i + 1;
            while (i < s.Length)
            {
                if (s[i] == '{') depth++;
                else if (s[i] == '}')
                {
                    depth--;
                    if (depth == 0)
                    {
                        string inner = s.Substring(start, i - start);
                        i++;
                        return inner;
                    }
                }
                i++;
            }
            return s.Substring(start);
        }

        private static string ReadArgument(string s, ref int i)
        {
            while (i < s.Length && s[i] == ' ') i++;
            if (i >= s.Length) return "";
            if (s[i] == '{')
            {
                i++;
                return ConvertSequence(s, ref i, '}');
            }
            if (s[i] == '\\')
                return ConvertCommand(s, ref i);
            char c = s[i];
            i++;
            return c.ToString();
        }

        private static string Wrap(string arg)
        {
            if (arg.Length <= 1) return arg;
            return "(" + arg + ")";
        }

        private static string ConvertCommand(string s, ref int i)
        {
            i++; // backslash
            if (i >= s.Length) return "";
            if (s[i] == '\\') { i++; return "\n"; }
            if (!char.IsLetter(s[i]))
            {
                char sym = s[i];
                i++;
                if (Symbols.ContainsKey(sym.ToString())) return Symbols[sym.ToString()];
                return sym.ToString();
            }

            int start = i;
            while (i < s.Length && char.IsLetter(s[i])) i++;
            string name = s.Substring(start, i - start);

            if (Functions.ContainsKey(name))
            {
                string arg = ReadArgument(s, ref i);
                return Functions[name] + Wrap(arg);
            }
            if (name == "frac")
            {
                string a = ReadArgument(s, ref i);
                string b = ReadArgument(s, ref i);
                return "(" + a + ")/(" + b + ")";
            }
            if (name == "sqrt")
            {
                string a = ReadArgument(s, ref i);
                return "√(" + a + ")";
            }
            if (name == "text" || name == "mathrm" || name == "operatorname")
            {
                string a = ReadArgument(s, ref i);
                return "\"" + a + "\"";
            }
            if (name == "pu" || name == "ce")
            {
                // mhchem: keep the raw content as upright text.
                string raw = ReadRawGroup(s, ref i);
                return "\"" + raw + "\"";
            }
            if (name == "mathbf" || name == "boldsymbol" || name == "bm")
            {
                return ReadArgument(s, ref i);
            }
            if (name == "mathbb" || name == "mathcal" || name == "mathscr" || name == "mathfrak")
            {
                return ReadArgument(s, ref i);
            }
            if (name == "left" || name == "right")
            {
                if (i < s.Length && s[i] == '\\') return ConvertCommand(s, ref i);
                if (i < s.Length) { char d = s[i]; i++; return d.ToString(); }
                return "";
            }
            if (name == "begin" || name == "end")
            {
                // Skip environment name; matrices fall back to plain parentheses.
                ReadArgument(s, ref i);
                return name == "begin" ? "(" : ")";
            }
            if (Symbols.ContainsKey(name)) return Symbols[name];
            return name;
        }
    }
}
