using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace MoreMarkdown
{
    // This prototype supports a deliberate subset. A caller can preserve and
    // expose the original source when a construct has no supported translation.
    internal static class MathBridge
    {
        private static readonly XNamespace M = "http://www.w3.org/1998/Math/MathML";
        private static readonly Dictionary<string, string> Symbols = new Dictionary<string, string>
        {
            { "alpha", "α" }, { "beta", "β" }, { "gamma", "γ" }, { "delta", "δ" },
            { "epsilon", "ϵ" }, { "varepsilon", "ε" }, { "zeta", "ζ" }, { "eta", "η" },
            { "theta", "θ" }, { "iota", "ι" }, { "kappa", "κ" }, { "lambda", "λ" },
            { "mu", "μ" }, { "nu", "ν" }, { "xi", "ξ" }, { "pi", "π" },
            { "rho", "ρ" }, { "sigma", "σ" }, { "tau", "τ" }, { "upsilon", "υ" },
            { "phi", "ϕ" }, { "varphi", "φ" }, { "chi", "χ" }, { "psi", "ψ" }, { "omega", "ω" },
            { "Gamma", "Γ" }, { "Delta", "Δ" }, { "Theta", "Θ" }, { "Lambda", "Λ" },
            { "Xi", "Ξ" }, { "Pi", "Π" }, { "Sigma", "Σ" }, { "Phi", "Φ" }, { "Psi", "Ψ" },
            { "Omega", "Ω" }, { "sum", "∑" }, { "prod", "∏" }, { "int", "∫" }, { "oint", "∮" },
            { "infty", "∞" }, { "partial", "∂" }, { "nabla", "∇" }, { "times", "×" },
            { "div", "÷" }, { "cdot", "⋅" }, { "pm", "±" }, { "mp", "∓" },
            { "leq", "≤" }, { "geq", "≥" }, { "neq", "≠" }, { "approx", "≈" }, { "equiv", "≡" },
            { "in", "∈" }, { "notin", "∉" }, { "to", "→" }, { "leftarrow", "←" },
            { "langle", "⟨" }, { "rangle", "⟩" }, { "cup", "∪" }, { "cap", "∩" },
            { "ldots", "…" }, { "cdots", "⋯" }, { "mid", "∣" }
        };
        private static readonly Dictionary<string, string> Commands =
            Symbols.ToDictionary(pair => pair.Value, pair => pair.Key);
        private static readonly HashSet<string> Functions = new HashSet<string>
        {
            "sin", "cos", "tan", "cot", "sec", "csc", "sinh", "cosh", "tanh", "arcsin",
            "arccos", "arctan", "log", "ln", "exp", "lim", "min", "max", "det", "gcd"
        };

        internal static string ToMathML(string latex, bool display)
        {
            if (String.IsNullOrWhiteSpace(latex)) throw new FormatException("Empty equation.");
            if (latex.Length > 32768) throw new NotSupportedException("Equation is too large.");
            var parser = new LatexParser(latex);
            var root = new XElement(M + "math", new XAttribute("display", display ? "block" : "inline"),
                parser.Sequence('\0', 0));
            return root.ToString(SaveOptions.DisableFormatting);
        }

        internal static string ToLatex(string mathml)
        {
            return ToLatex(ParseMathML(mathml));
        }

        internal static string ToLatex(XElement math)
        {
            return Write(math, 0);
        }

        // Desktop OneNote writes &nbsp; in embedded MathML. Keep literal text in CDATA,
        // comments and processing instructions intact, and leave XML entity decoding to the reader.
        private static readonly Regex OneNoteSpace = new Regex(
            @"<!\[CDATA\[.*?(?:\]\]>|$)|<!--.*?(?:-->|$)|<\?.*?(?:\?>|$)|&nbsp;", RegexOptions.Singleline);

        internal static XElement ParseMathML(string mathml)
        {
            if (String.IsNullOrWhiteSpace(mathml)) throw new FormatException("Empty MathML.");
            if (mathml.Length > 262144) throw new NotSupportedException("Equation is too large.");
            if (mathml.IndexOf("&nbsp;", StringComparison.Ordinal) >= 0)
                mathml = OneNoteSpace.Replace(mathml, match => match.Value == "&nbsp;" ? "&#160;" : match.Value);
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
            XElement root;
            try
            {
                using (var input = new System.IO.StringReader(mathml))
                using (var xml = XmlReader.Create(input, settings))
                    root = XDocument.Load(xml, LoadOptions.PreserveWhitespace).Root;
            }
            catch (XmlException error) { throw new FormatException("Invalid MathML.", error); }
            if (root == null || root.Name != M + "math") throw new FormatException("Expected a MathML math element.");
            return root;
        }

        private sealed class LatexParser
        {
            private readonly string text;
            private int pos;
            private const char RightFence = '\u0001';
            internal LatexParser(string text) { this.text = text; }
            private char Peek { get { return pos < text.Length ? text[pos] : '\0'; } }
            private void SkipSpace() { while (pos < text.Length && Char.IsWhiteSpace(text[pos])) pos++; }
            private static bool Letter(char ch) { return (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z'); }

            internal XElement Sequence(char stop, int depth)
            {
                CheckDepth(depth);
                var terms = new List<XElement>();
                SkipSpace();
                while (pos < text.Length && (stop == '\0' || Peek != stop))
                {
                    if (stop == RightFence && AtRightFence()) break;
                    XElement term = Atom(depth + 1, false);
                    XElement sub = null, sup = null;
                    SkipSpace();
                    while (Peek == '_' || Peek == '^')
                    {
                        bool lower = text[pos++] == '_';
                        if ((lower ? sub : sup) != null) throw new FormatException("Repeated script.");
                        var arg = Argument(depth + 1);
                        if (lower) sub = arg; else sup = arg;
                        SkipSpace();
                    }
                    if (sub != null || sup != null)
                    {
                        bool movable = term.Name == M + "mo" &&
                            (term.Value == "∑" || term.Value == "∏" || term.Value == "lim");
                        string kind = sub == null ? (movable ? "mover" : "msup") :
                            sup == null ? (movable ? "munder" : "msub") : (movable ? "munderover" : "msubsup");
                        if (movable) term.SetAttributeValue("movablelimits", "true");
                        term = new XElement(M + kind, term, sub, sup);
                    }
                    terms.Add(term);
                }
                if (stop == RightFence)
                {
                    if (!AtRightFence()) throw new FormatException("Missing right delimiter.");
                    pos += 6;
                }
                else if (stop != '\0')
                {
                    if (Peek != stop) throw new FormatException("Unclosed equation group.");
                    pos++;
                }
                return terms.Count == 1 ? terms[0] : new XElement(M + "mrow", terms);
            }

            private bool AtRightFence()
            {
                return pos + 6 <= text.Length && String.CompareOrdinal(text, pos, "\\right", 0, 6) == 0 &&
                    (pos + 6 == text.Length || !Letter(text[pos + 6]));
            }

            private XElement Delimiter(string form, int depth)
            {
                SkipSpace();
                if (Peek == '.') { pos++; return null; }
                var delimiter = Argument(depth);
                if (delimiter.Name != M + "mo" || !"(){}[]|⟨⟩".Contains(delimiter.Value))
                    throw new NotSupportedException("Unsupported scalable delimiter.");
                delimiter.SetAttributeValue("fence", "true");
                delimiter.SetAttributeValue("stretchy", "true");
                delimiter.SetAttributeValue("form", form);
                return delimiter;
            }

            private XElement Argument(int depth)
            {
                SkipSpace();
                if (pos >= text.Length) throw new FormatException("Missing equation argument.");
                return Atom(depth, true);
            }

            private XElement Atom(int depth, bool single)
            {
                CheckDepth(depth);
                char ch = text[pos++];
                if (ch == '{') return Sequence('}', depth + 1);
                if (ch == '\\') return Command(depth + 1);
                if (Char.IsDigit(ch))
                {
                    int start = pos - 1;
                    if (!single) while (pos < text.Length && Char.IsDigit(Peek)) pos++;
                    return new XElement(M + "mn", text.Substring(start, pos - start));
                }
                if (Char.IsLetter(ch)) return new XElement(M + "mi", ch);
                if ("+-=<>*/(),.|![]:;".IndexOf(ch) >= 0)
                    return new XElement(M + "mo", ch == '-' ? "−" : ch.ToString());
                if (Commands.ContainsKey(ch.ToString())) return Symbol(ch.ToString());
                throw new NotSupportedException("Unsupported LaTeX token: " + ch);
            }

            private XElement Command(int depth)
            {
                CheckDepth(depth);
                int start = pos;
                while (pos < text.Length && Letter(Peek)) pos++;
                if (pos == start)
                {
                    if (pos == text.Length) throw new FormatException("Unfinished LaTeX command.");
                    char escaped = text[pos++];
                    if ("{}_%$&#".IndexOf(escaped) >= 0) return new XElement(M + "mo", escaped);
                    if (escaped == ',') return new XElement(M + "mspace", new XAttribute("width", "0.167em"));
                    throw new NotSupportedException("Unsupported LaTeX escape: " + escaped);
                }
                string name = text.Substring(start, pos - start);
                switch (name)
                {
                    case "frac": return new XElement(M + "mfrac", Argument(depth), Argument(depth));
                    case "sqrt":
                        SkipSpace();
                        if (Peek != '[') return new XElement(M + "msqrt", Argument(depth));
                        pos++;
                        var index = Sequence(']', depth);
                        return new XElement(M + "mroot", Argument(depth), index);
                    case "text": return new XElement(M + "mtext", TextArgument());
                    case "operatorname": return new XElement(M + "mi", new XAttribute("mathvariant", "normal"), TextArgument());
                    case "lim": return new XElement(M + "mo", "lim");
                    case "left":
                        var opening = Delimiter("prefix", depth);
                        var inner = Sequence(RightFence, depth);
                        var closing = Delimiter("postfix", depth);
                        return new XElement(M + "mrow", opening, inner, closing);
                    case "quad": return new XElement(M + "mspace", new XAttribute("width", "1em"));
                    case "qquad": return new XElement(M + "mspace", new XAttribute("width", "2em"));
                    case "le": name = "leq"; break;
                    case "ge": name = "geq"; break;
                    case "ne": name = "neq"; break;
                    case "rightarrow": name = "to"; break;
                }
                if (Functions.Contains(name)) return new XElement(M + "mi", new XAttribute("mathvariant", "normal"), name);
                string symbol;
                if (Symbols.TryGetValue(name, out symbol)) return Symbol(symbol);
                throw new NotSupportedException("Unsupported LaTeX command: " + name);
            }

            private string TextArgument()
            {
                SkipSpace();
                if (Peek != '{') throw new FormatException("Expected a braced text argument.");
                pos++;
                var result = new StringBuilder();
                while (pos < text.Length)
                {
                    char ch = text[pos++];
                    if (ch == '}') return result.ToString();
                    if (ch == '\\' && pos < text.Length && "{}_%$&#".IndexOf(Peek) >= 0)
                        ch = text[pos++];
                    else if ("\\{#$%&_^~".IndexOf(ch) >= 0)
                        throw new NotSupportedException("Unsupported formatting in a text argument.");
                    result.Append(ch);
                }
                throw new FormatException("Unclosed text argument.");
            }
        }

        private static XElement Symbol(string symbol)
        {
            return new XElement(M + (Char.IsLetter(symbol[0]) ? "mi" : "mo"), symbol);
        }

        private static void CheckDepth(int depth)
        {
            if (depth > 96) throw new NotSupportedException("Equation nesting is too deep.");
        }

        private static string EscapeText(string value)
        {
            var output = new StringBuilder();
            foreach (char ch in value)
            {
                if ("\\^~".IndexOf(ch) >= 0) throw new NotSupportedException("Unsupported special character in math text.");
                if ("{}_%$&#".IndexOf(ch) >= 0) output.Append('\\');
                output.Append(ch);
            }
            return output.ToString();
        }

        private static string Join(IEnumerable<string> parts)
        {
            var output = new StringBuilder();
            bool controlWord = false;
            foreach (string part in parts)
            {
                if (part.Length == 0) continue;
                if (controlWord && Char.IsLetter(part[0])) output.Append(' ');
                output.Append(part);
                int i = part.Length - 1;
                while (i >= 0 && Char.IsLetter(part[i])) i--;
                controlWord = i >= 0 && part[i] == '\\' && i < part.Length - 1;
            }
            return output.ToString();
        }

        private static string Write(XElement e, int depth)
        {
            CheckDepth(depth);
            if (e.Name.Namespace != M) throw new NotSupportedException("Foreign MathML element " + e.Name);
            var kids = e.Elements().ToList();
            string kind = e.Name.LocalName;
            string variant = (string)e.Attribute("mathvariant");
            if (kind != "mi" && kind != "mn" && kind != "mo" && kind != "mtext" &&
                e.Nodes().OfType<XText>().Any(t => !String.IsNullOrWhiteSpace(t.Value)))
                throw new FormatException("Unexpected text inside MathML element: " + kind);
            if (variant != null && !(kind == "mi" && variant == "normal"))
                throw new NotSupportedException("Unsupported MathML mathvariant: " + variant);
            switch (kind)
            {
                case "math": case "mrow":
                    if (kids.Count > 0 && (IsFence(kids[0], "prefix") || IsFence(kids[kids.Count - 1], "postfix")))
                    {
                        bool left = IsFence(kids[0], "prefix");
                        bool right = IsFence(kids[kids.Count - 1], "postfix");
                        var fenced = new List<string> { "\\left" + (left ? Write(kids[0], depth + 1) : ".") };
                        fenced.AddRange(kids.Skip(left ? 1 : 0).Take(kids.Count - (left ? 1 : 0) - (right ? 1 : 0))
                            .Select(child => Write(child, depth + 1)));
                        fenced.Add("\\right" + (right ? Write(kids[kids.Count - 1], depth + 1) : "."));
                        return Join(fenced);
                    }
                    return Join(kids.Select(child => Write(child, depth + 1)));
                case "semantics":
                    if (kids.Count == 0) throw new FormatException("Empty MathML semantics.");
                    return Write(kids[0], depth + 1);
                case "mi": case "mn": case "mo": case "mtext":
                    if (kids.Count != 0) throw new FormatException("Expected a MathML token.");
                    return WriteToken(kind, e.Value, variant);
                case "mfrac":
                    Require(kids, 2);
                    if (e.Attribute("linethickness") != null || (string)e.Attribute("bevelled") == "true")
                        throw new NotSupportedException("Unsupported fraction style.");
                    return "\\frac" + Brace(kids[0], depth) + Brace(kids[1], depth);
                case "msqrt": return "\\sqrt{" + Join(kids.Select(child => Write(child, depth + 1))) + "}";
                case "mroot":
                    Require(kids, 2);
                    return "\\sqrt[" + Write(kids[1], depth + 1) + "]" + Brace(kids[0], depth);
                case "msub": case "msup": case "msubsup":
                case "munder": case "mover": case "munderover":
                    bool both = kind == "msubsup" || kind == "munderover";
                    Require(kids, both ? 3 : 2);
                    if ((kind == "munder" || kind == "mover" || kind == "munderover") &&
                        !(new[] { "∑", "∏", "∫", "∮", "lim", "max", "min" }.Contains(kids[0].Value)))
                        throw new NotSupportedException("Unsupported over/under decoration.");
                    string baseText = Write(kids[0], depth + 1);
                    if (kids[0].Name == M + "mrow" || kids[0].Name.LocalName.StartsWith("msub") ||
                        kids[0].Name.LocalName.StartsWith("msup")) baseText = "{" + baseText + "}";
                    string marker = kind == "msup" || kind == "mover" ? "^" : "_";
                    return baseText + marker + Brace(kids[1], depth) + (both ? "^" + Brace(kids[2], depth) : "");
                case "mfenced":
                    string separators = new string(((string)e.Attribute("separators") ?? ",").Where(c => !Char.IsWhiteSpace(c)).ToArray());
                    var pieces = new List<string> { "\\left" + Fence((string)e.Attribute("open") ?? "(") };
                    for (int i = 0; i < kids.Count; i++)
                    {
                        if (i > 0 && separators.Length > 0)
                            pieces.Add(WriteToken("mo", separators[Math.Min(i - 1, separators.Length - 1)].ToString(), null));
                        pieces.Add(Write(kids[i], depth + 1));
                    }
                    pieces.Add("\\right" + Fence((string)e.Attribute("close") ?? ")"));
                    return Join(pieces);
                case "mspace":
                    switch ((string)e.Attribute("width"))
                    {
                        case "0.167em": case "thinmathspace": return "\\,";
                        case "1em": return "\\quad";
                        case "2em": return "\\qquad";
                        default: throw new NotSupportedException("Unsupported math space.");
                    }
                default: throw new NotSupportedException("Unsupported MathML element: " + kind);
            }
        }

        private static void Require(List<XElement> children, int count)
        {
            if (children.Count != count) throw new FormatException("Unexpected number of MathML children.");
        }

        private static string Brace(XElement child, int depth) { return "{" + Write(child, depth + 1) + "}"; }
        private static bool IsFence(XElement item, string form)
        {
            return item.Name == M + "mo" && (string)item.Attribute("fence") == "true" &&
                (string)item.Attribute("form") == form;
        }

        private static string Fence(string fence) { return fence.Length == 0 ? "." : WriteToken("mo", fence, null); }

        private static string WriteToken(string kind, string val, string variant)
        {
            if (kind == "mtext") return "\\text{" + EscapeText(val.Replace('\u00a0', ' ')) + "}";
            if (kind == "mi" && val.Length > 0)
            {
                // Native Office math can emit mathematical italic identifiers
                // instead of ordinary letters. TeX already italicizes variables.
                int cp = Char.ConvertToUtf32(val, 0);
                if ((cp >= 0x1D434 && cp <= 0x1D467) || (cp >= 0x1D6E2 && cp <= 0x1D71B) || cp == 0x210E)
                    val = val.Normalize(NormalizationForm.FormKC);
            }
            if ((kind == "mi" || kind == "mo") && Functions.Contains(val)) return "\\" + val;
            if (kind == "mi" && (variant == "normal" || val.Length > 1) && val.All(Char.IsLetter))
                return "\\operatorname{" + EscapeText(val) + "}";
            string command;
            if (Commands.TryGetValue(val, out command)) return "\\" + command;
            if (val == "−") return "-";
            if (val == "⁡") return "";  // ApplyFunction is implicit in TeX.
            if (val == "⁢") return "{}";  // InvisibleTimes separates adjacent factors.
            if (val.Length == 1 && "{}_%$&#".IndexOf(val[0]) >= 0) return "\\" + val;
            if (kind == "mn" && val.Length > 0 && val.All(c => Char.IsDigit(c) || c == '.')) return val;
            if (val.Length == 1 && (Char.IsLetterOrDigit(val[0]) || "+-=<>*/(),.|![]:;".IndexOf(val[0]) >= 0)) return val;
            throw new NotSupportedException("Unsupported MathML token: " + val);
        }
    }
}
