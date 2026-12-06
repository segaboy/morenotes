using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace MoreMarkdown
{
    internal static class InlineMarkup
    {
        // Tokenize special forms before formatting so that code and equation bodies stay literal.
        private static readonly Regex Markers = new Regex(@"(?<hard> {2,}\n|\\\n)|(?<escape>\\[!-/:-@\[-`{-~])|(?<code>`+)|(?<math>\$)|(?<format>\*{1,3}|_{1,3}|~~|==)|(?<link>\[)|(?<auto><(?:https?://[^\s<>]+|(?:mailto:)?[\w.!#$%&'*+/=?^_`{|}~-]+@[\w.-]+)>)|(?<html><(?:sup|sub|del)>)|(?<entity>&(?:#[0-9]{1,7}|#x[0-9a-f]{1,6}|[a-z][a-z0-9]+);)|(?<soft>\n)", RegexOptions.IgnoreCase);
        private static readonly Regex Link = new Regex(@"\G\[(?<label>(?:\\.|[^\]\\\n])+)\]\(\s*(?:<(?<url>(?:https?://|mailto:|#)[^<>\n]*)>|(?<url>(?:https?://|mailto:|#)(?:[^\s()<>]|\([^()\s]*\))*))(?:[ \t]+(?:""(?<title>(?:\\.|[^""\\\n])*)""|'(?<title>(?:\\.|[^'\\\n])*)'|\((?<title>[^)\n]*)\)))?[ \t]*\)", RegexOptions.IgnoreCase);
        private static readonly Regex HtmlTokens = new Regex(@"<!--[\s\S]*?-->|</?[a-z][\w:-]*\b(?:[^>""']|""[^""]*""|'[^']*')*>", RegexOptions.IgnoreCase);
        private static readonly Regex MathComment = new Regex(@"^<!--\s*\[if\s+mathML\]>\s*([\s\S]+?)\s*<!\[endif\]\s*-->$", RegexOptions.IgnoreCase);
        private static readonly Regex TagName = new Regex(@"^<(/?)([\w:-]+)", RegexOptions.IgnoreCase);
        private static readonly Regex Href = new Regex(@"\bhref\s*=\s*(?:""([^""]*)""|'([^']*)'|([^\s>]+))", RegexOptions.IgnoreCase);
        private static readonly Regex Title = new Regex(@"\btitle\s*=\s*(?:""([^""]*)""|'([^']*)'|([^\s>]+))", RegexOptions.IgnoreCase);
        private static readonly Regex PlainMarkdown = new Regex(@"(?<formula>(?<d>\${1,2})(?!\s)(?:\\.|[^\\$\n])+?(?<!\s)\k<d>)|[\\*`]|(?<![\p{L}\p{N}])_|_(?![\p{L}\p{N}])|~(?=~)|=(?==)");

        internal static List<string> SplitHardLines(string markup)
        {
            var lines = new List<string>();
            var open = new List<KeyValuePair<string, string>>();
            var line = new StringBuilder();
            int start = 0;
            foreach (Match token in HtmlTokens.Matches(markup))
            {
                Match tag = TagName.Match(token.Value);
                if (!tag.Success) continue; // Conditional MathML comments remain whole.
                string name = tag.Groups[2].Value.ToLowerInvariant();
                if (name == "br")
                {
                    line.Append(markup, start, token.Index - start);
                    for (int i = open.Count - 1; i >= 0; i--) line.Append("</").Append(open[i].Key).Append('>');
                    lines.Add(line.ToString());
                    line.Length = 0;
                    foreach (var item in open) line.Append(item.Value);
                    start = token.Index + token.Length;
                }
                else if (tag.Groups[1].Value == "/")
                {
                    if (open.Count > 0 && open[open.Count - 1].Key == name) open.RemoveAt(open.Count - 1);
                }
                else if (!token.Value.EndsWith("/>") && name != "img" && name != "hr")
                    open.Add(new KeyValuePair<string, string>(name, token.Value));
            }
            lines.Add(start == 0 ? markup : line.Append(markup, start, markup.Length - start).ToString());
            return lines;
        }

        internal static string Import(string text)
        {
            return Import(text, 0);
        }

        private static string Import(string text, int depth)
        {
            if (depth >= 16) return Encode(text);
            var result = new StringBuilder();
            for (int pos = 0; pos < text.Length;)
            {
                Match m = Markers.Match(text, pos);
                if (!m.Success) { result.Append(Encode(text.Substring(pos))); break; }
                result.Append(Encode(text.Substring(pos, m.Index - pos)));
                pos = m.Index + m.Length;
                if (m.Groups["escape"].Success) { result.Append(Encode(m.Value.Substring(1))); continue; }
                if (m.Groups["hard"].Success) { result.Append("<br />"); continue; }
                if (m.Groups["soft"].Success) { result.Append(' '); continue; }
                if (m.Groups["entity"].Success) { result.Append(Encode(WebUtility.HtmlDecode(m.Value))); continue; }
                if (m.Groups["code"].Success)
                {
                    int end = EndCode(text, pos, m.Length);
                    if (end >= 0)
                    {
                        string value = text.Substring(pos, end - pos).Replace("\n", " ");
                        if (value.Length > 2 && value[0] == ' ' && value[value.Length - 1] == ' ' && value.Trim().Length > 0)
                            value = value.Substring(1, value.Length - 2);
                        result.Append("<span style='font-family:Consolas'>").Append(Encode(value)).Append("</span>");
                        pos = end + m.Length;
                        continue;
                    }
                }
                else if (m.Groups["math"].Success && pos < text.Length && !Char.IsWhiteSpace(text[pos]) && text[pos] != '$')
                {
                    int end = pos;
                    while ((end = text.IndexOf('$', end)) >= 0)
                    {
                        if (!Escaped(text, end) && end > pos && !Char.IsWhiteSpace(text[end - 1])
                            && (end + 1 == text.Length || !Char.IsDigit(text[end + 1]))) break;
                        end++;
                    }
                    if (end >= 0 && text.IndexOf('\n', pos, end - pos) == -1)
                    {
                        result.Append(Equation(text.Substring(pos, end - pos), false));
                        pos = end + 1;
                        continue;
                    }
                }
                else if (m.Groups["format"].Success && CanOpen(text, m.Index, m.Length))
                {
                    int end = EndFormat(text, pos, m.Value);
                    if (end > pos)
                    {
                        string body = Import(text.Substring(pos, end - pos), depth + 1);
                        if (m.Value == "==") result.Append("<span style='background-color:#ffff00'>").Append(body).Append("</span>");
                        else if (m.Value == "~~") result.Append("<s>").Append(body).Append("</s>");
                        else if (m.Length == 3) result.Append("<b><i>").Append(body).Append("</i></b>");
                        else if (m.Length == 2) result.Append("<b>").Append(body).Append("</b>");
                        else result.Append("<i>").Append(body).Append("</i>");
                        pos = end + m.Length;
                        continue;
                    }
                }
                else if (m.Groups["auto"].Success)
                {
                    string address = WebUtility.HtmlDecode(m.Value.Substring(1, m.Length - 2));
                    string href = address.IndexOf(':') < 0 ? "mailto:" + address : address;
                    result.Append("<a href=\"").Append(WebUtility.HtmlEncode(href)).Append("\">").Append(Encode(address)).Append("</a>");
                    continue;
                }
                else if (m.Groups["html"].Success)
                {
                    string name = m.Value.Substring(1, m.Length - 2).ToLowerInvariant();
                    string close = "</" + name + ">";
                    int end = text.IndexOf(close, pos, StringComparison.OrdinalIgnoreCase);
                    if (end >= 0)
                    {
                        string tag = name == "del" ? "s" : name;
                        result.Append('<').Append(tag).Append('>').Append(Import(text.Substring(pos, end - pos), depth + 1))
                            .Append("</").Append(tag).Append('>');
                        pos = end + close.Length;
                        continue;
                    }
                }
                else if (m.Groups["link"].Success && (m.Index == 0 || text[m.Index - 1] != '!'))
                {
                    Match link = Link.Match(text, m.Index);
                    if (link.Success)
                    {
                        result.Append("<a href=\"").Append(WebUtility.HtmlEncode(WebUtility.HtmlDecode(link.Groups["url"].Value))).Append('"');
                        if (link.Groups["title"].Success)
                        {
                            string title = Regex.Replace(link.Groups["title"].Value, @"\\([!-/:-@\[-`{-~])", "$1");
                            result.Append(" title=\"").Append(WebUtility.HtmlEncode(WebUtility.HtmlDecode(title))).Append('"');
                        }
                        result.Append('>').Append(Import(link.Groups["label"].Value, depth + 1)).Append("</a>");
                        pos = link.Index + link.Length;
                        continue;
                    }
                }
                result.Append(Encode(m.Value));
            }
            return result.ToString();
        }

        private static int EndCode(string text, int pos, int length)
        {
            while ((pos = text.IndexOf('`', pos)) >= 0)
            {
                int end = pos + 1;
                while (end < text.Length && text[end] == '`') end++;
                if (end - pos == length) return pos;
                pos = end;
            }
            return -1;
        }

        private static bool CanOpen(string text, int index, int length)
        {
            int next = index + length;
            return next < text.Length && !Char.IsWhiteSpace(text[next]) &&
                (text[index] != '_' || index == 0 || !Char.IsLetterOrDigit(text[index - 1]) || !Char.IsLetterOrDigit(text[next]));
        }

        private static int EndFormat(string text, int pos, string delimiter)
        {
            char marker = delimiter[0];
            var nested = new Stack<int>();
            while (pos < text.Length)
            {
                char c = text[pos];
                if (c == '\\') { pos += 2; continue; }
                if (c != marker && c != '`') { pos++; continue; }
                int end = pos + 1;
                while (end < text.Length && text[end] == c) end++;
                int length = end - pos;
                if (c == '`')
                {
                    int close = EndCode(text, end, length);
                    pos = close < 0 ? end : close + length;
                    continue;
                }
                bool canClose = !Char.IsWhiteSpace(text[pos - 1]) && (marker != '_' || end == text.Length ||
                    !Char.IsLetterOrDigit(text[end]) || !Char.IsLetterOrDigit(text[pos - 1]));
                int remaining = length;
                if (canClose)
                {
                    while (nested.Count > 0 && nested.Peek() <= remaining) remaining -= nested.Pop();
                    if (nested.Count == 0 && remaining >= delimiter.Length) return end - remaining;
                }
                if (remaining > 0 && CanOpen(text, pos, length) && ((marker == '*' || marker == '_') || remaining >= 2))
                    nested.Push(remaining);
                pos = end;
            }
            return -1;
        }

        private static bool Escaped(string text, int index)
        {
            int slashes = 0;
            while (--index >= 0 && text[index] == '\\') slashes++;
            return (slashes & 1) != 0;
        }

        private static string Encode(string text)
        {
            return WebUtility.HtmlEncode(text).Replace("\n", "<br />");
        }

        internal static string Equation(string formula, bool display)
        {
            try { return "<!--[if mathML]>" + MathBridge.ToMathML(formula, display) + "<![endif]-->"; }
            catch (FormatException) { }
            catch (NotSupportedException) { }
            string delimiter = display ? "$$" : "$";
            return Encode(delimiter + formula + delimiter);
        }

        [Flags]
        private enum Decoration { None = 0, Bold = 1, Italic = 2, Strike = 4, Highlight = 8, Sup = 16, Sub = 32, Code = 64 }

        private sealed class InlineTag
        {
            internal string Name, Open, Close;
            internal Decoration Formatting;
            internal int Start;
        }

        internal static string Export(string markup, bool code = false, bool suppressBold = false)
        {
            var result = new StringBuilder();
            var html = new Stack<InlineTag>();
            var output = new List<InlineTag>();
            int pos = 0;
            foreach (Match token in HtmlTokens.Matches(markup))
            {
                WriteRun(result, output, html, Decode(markup.Substring(pos, token.Index - pos)), !code);
                pos = token.Index + token.Length;
                Match math = MathComment.Match(token.Value);
                if (math.Success)
                {
                    string xml = math.Groups[1].Value;
                    string markdown;
                    try
                    {
                        XElement root = MathBridge.ParseMathML(xml);
                        string latex = MathBridge.ToLatex(root);
                        bool display = String.Equals((string)root.Attribute("display"), "block", StringComparison.OrdinalIgnoreCase);
                        markdown = display ? "$$\n" + latex + "\n$$" : "$" + latex + "$";
                    }
                    catch (Exception ex)
                    {
                        if (!(ex is FormatException || ex is NotSupportedException || ex is System.Xml.XmlException)) throw;
                        markdown = xml; // Preserve unsupported MathML as raw markup.
                    }
                    WriteRun(result, output, html, markdown, false);
                    continue;
                }
                Match tag = TagName.Match(token.Value);
                if (!tag.Success) continue;
                string name = tag.Groups[2].Value.ToLowerInvariant();
                if (name == "br") { WriteRun(result, output, html, code ? "\n" : "  \n", false); continue; }
                if (tag.Groups[1].Value == "/")
                {
                    if (html.Count > 0 && html.Peek().Name == name) html.Pop();
                    continue;
                }
                if (token.Value.EndsWith("/>") || name == "img" || name == "hr") continue;
                html.Push(code ? new InlineTag { Name = name } : ReadTag(name, token.Value, suppressBold));
            }
            WriteRun(result, output, html, Decode(markup.Substring(pos)), !code);
            for (int i = output.Count - 1; i >= 0; i--) Finish(result, output[i]);
            return result.ToString();
        }

        private static InlineTag ReadTag(string name, string raw, bool suppressBold)
        {
            var tag = new InlineTag { Name = name };
            if (!suppressBold && (name == "b" || name == "strong" || Regex.IsMatch(raw, @"font-weight:\s*(bold|[7-9]00)", RegexOptions.IgnoreCase)))
                tag.Formatting |= Decoration.Bold;
            if (name == "i" || name == "em" || Regex.IsMatch(raw, @"font-style:\s*italic", RegexOptions.IgnoreCase))
                tag.Formatting |= Decoration.Italic;
            if (name == "s" || name == "del" || name == "strike" || Regex.IsMatch(raw, @"text-decoration:[^;>'""]*line-through", RegexOptions.IgnoreCase))
                tag.Formatting |= Decoration.Strike;
            if (name == "mark" || Regex.IsMatch(raw, @"(?:background(?:-color)?|mso-highlight):\s*(?!transparent|inherit|initial|none)[#a-z0-9]", RegexOptions.IgnoreCase))
                tag.Formatting |= Decoration.Highlight;
            if (name == "sup" || Regex.IsMatch(raw, @"vertical-align:\s*super\b", RegexOptions.IgnoreCase))
                tag.Formatting |= Decoration.Sup;
            if (name == "sub" || Regex.IsMatch(raw, @"vertical-align:\s*sub\b", RegexOptions.IgnoreCase))
                tag.Formatting |= Decoration.Sub;
            if (name == "code" || Regex.IsMatch(raw, @"font-family:\s*['""]?(Consolas|Courier(?: New)?|monospace)\b", RegexOptions.IgnoreCase))
                tag.Formatting |= Decoration.Code;
            if (name == "a")
            {
                Match href = Href.Match(raw);
                if (href.Success)
                {
                    string value = AttributeText(href);
                    Match title = Title.Match(raw);
                    string suffix = title.Success ? " \"" + AttributeText(title).Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"" : "";
                    tag.Open = "[";
                    tag.Close = "](" + value.Replace(" ", "%20").Replace("(", "%28").Replace(")", "%29") + suffix + ")";
                }
            }
            return tag;
        }

        private static readonly InlineTag[] MarkdownStyles = {
            new InlineTag { Formatting = Decoration.Bold, Open = "**", Close = "**" },
            new InlineTag { Formatting = Decoration.Italic, Open = "*", Close = "*" },
            new InlineTag { Formatting = Decoration.Strike, Open = "~~", Close = "~~" },
            new InlineTag { Formatting = Decoration.Highlight, Open = "==", Close = "==" },
            new InlineTag { Formatting = Decoration.Sup, Open = "<sup>", Close = "</sup>" },
            new InlineTag { Formatting = Decoration.Sub, Open = "<sub>", Close = "</sub>" },
            new InlineTag { Formatting = Decoration.Code, Open = "`", Close = "`" }
        };

        private static void WriteRun(StringBuilder text, List<InlineTag> output, Stack<InlineTag> html, string value, bool escape)
        {
            if (value.Length == 0) return;
            Decoration format = Decoration.None;
            InlineTag link = null;
            foreach (var tag in html)
            {
                format |= tag.Formatting;
                if (link == null && tag.Open == "[") link = tag;
            }
            // OneNote flattens nested formatting into adjacent spans. Keep the shared part
            // open when a run changes from bold to bold-and-italic and back to bold.
            var desired = new List<InlineTag>();
            if (link != null) desired.Add(link);
            foreach (var style in MarkdownStyles)
                if ((format & style.Formatting) != 0) desired.Add(style);
            int keep = 0;
            while (keep < output.Count && keep < desired.Count &&
                output[keep].Open == desired[keep].Open && output[keep].Close == desired[keep].Close) keep++;
            for (int i = output.Count - 1; i >= keep; i--)
            {
                Finish(text, output[i]);
                output.RemoveAt(i);
            }
            for (int i = keep; i < desired.Count; i++)
            {
                var style = desired[i];
                output.Add(new InlineTag { Open = style.Open, Close = style.Close, Start = text.Length });
                text.Append(style.Open);
            }
            if (escape && (format & Decoration.Code) == 0)
                value = PlainMarkdown.Replace(value, m => m.Groups["formula"].Success ? m.Value : "\\" + m.Value);
            text.Append(value);
        }

        private static string AttributeText(Match attribute)
        {
            return Decode(attribute.Groups.Cast<Group>().Skip(1).First(g => g.Success).Value);
        }

        private static void Finish(StringBuilder text, InlineTag tag)
        {
            if (text.Length == tag.Start + tag.Open.Length) { text.Length = tag.Start; return; }
            if (tag.Open == "`")
            {
                string body = text.ToString(tag.Start + 1, text.Length - tag.Start - 1);
                int longest = Regex.Matches(body, "`+").Cast<Match>().Select(m => m.Length).DefaultIfEmpty(0).Max();
                if (longest > 0)
                {
                    string marker = new string('`', longest + 1);
                    text.Length = tag.Start;
                    text.Append(marker).Append(' ').Append(body).Append(' ').Append(marker);
                    return;
                }
            }
            else if (tag.Open == "*" || tag.Open == "**" || tag.Open == "~~" || tag.Open == "==")
            {
                // Office includes surrounding whitespace in a style run. Markdown requires
                // non-whitespace just inside its delimiters, so keep that whitespace outside.
                int bodyStart = tag.Start + tag.Open.Length;
                int first = bodyStart, last = text.Length;
                while (first < last && Char.IsWhiteSpace(text[first])) first++;
                if (first == last) { text.Remove(tag.Start, tag.Open.Length); return; }
                while (last > first && Char.IsWhiteSpace(text[last - 1])) last--;
                if (first > bodyStart)
                {
                    text.Remove(tag.Start, tag.Open.Length);
                    text.Insert(first - tag.Open.Length, tag.Open);
                }
                text.Insert(last, tag.Close);
                return;
            }
            text.Append(tag.Close);
        }

        private static string Decode(string text)
        {
            return WebUtility.HtmlDecode(text).Replace('\u00a0', ' ');
        }
    }
}
