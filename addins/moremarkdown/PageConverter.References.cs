using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace MoreMarkdown
{
    internal static partial class PageConverter
    {
        // Resolve document-scoped references before handing individual blocks to the native converters.
        private static readonly Regex ReferenceDefinition = new Regex(
            @"^ {0,3}\[(?!\^)((?:\\.|[^\]\\])+?)\]:[ \t]*(<[^<>\n]+>|\S+?)(?:[ \t]+(?:""([^""]*)""|'([^']*)'|\(([^)]*)\)))?[ \t]*$");
        private static readonly Regex ImageAlt = new Regex(@"^!\[((?:\\.|[^\]\\])*)\]\(");
        private const string ImageTitle = "MoreMarkdown.Image.Title";
        private const string OuterImageLink = "MoreMarkdown.Image.Link";
        private const string ImageAddress = "MoreMarkdown.Image.Address";
        private const string UnusedReference = "MoreMarkdown.Reference";

        private static void ResolveReferences(string[] lines)
        {
            var definitions = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var labels = new Dictionary<int, string>();
            var prose = new bool[lines.Length];
            string fence = null, commentEnd = null;
            bool properties = lines.Length > 1 && lines[0].TrimStart('\uFEFF') == "---"
                && Regex.IsMatch(lines[1], @"^\s*[\w-]+\s*:")
                && Array.FindIndex(lines, 1, s => s == "---" || s == "...") >= 0;
            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];
                if (properties)
                {
                    if (i > 0 && (line == "---" || line == "...")) properties = false;
                    continue;
                }
                if (fence != null)
                {
                    if (ClosesFence(line, fence)) fence = null;
                    continue;
                }
                if (commentEnd != null)
                {
                    if (line.IndexOf(commentEnd, StringComparison.Ordinal) >= 0) commentEnd = null;
                    continue;
                }
                string trimmed = line.TrimStart();
                if (trimmed.StartsWith("<!--") || trimmed.StartsWith("%%"))
                {
                    string end = trimmed.StartsWith("%%") ? "%%" : "-->";
                    if (trimmed.IndexOf(end, end == "%%" ? 2 : 4, StringComparison.Ordinal) < 0) commentEnd = end;
                    continue;
                }
                var marker = Fence.Match(line);
                if (marker.Success) { fence = marker.Groups[1].Value; continue; }
                if (line.StartsWith("    ") || line.StartsWith("\t")) continue;
                var def = ReferenceDefinition.Match(line);
                if (!def.Success) { prose[i] = true; continue; }
                string key = ReferenceKey(def.Groups[1].Value);
                labels[i] = key;
                if (!definitions.ContainsKey(key))
                {
                    string url = def.Groups[2].Value.Trim('<', '>');
                    Group title = def.Groups.Cast<Group>().Skip(3).FirstOrDefault(g => g.Success);
                    definitions.Add(key, LinkDestination(url, title == null ? null : title.Value));
                }
            }
            if (definitions.Count == 0) return;
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < lines.Length; i++)
                if (prose[i] && lines[i].IndexOf('[') >= 0)
                    lines[i] = ExpandReferences(lines[i], definitions, used);
            // An unreferenced definition still belongs to the author. It is kept as hidden metadata.
            foreach (var entry in labels)
                if (used.Contains(entry.Value)) lines[entry.Key] = "";
        }

        private static string ReferenceKey(string label)
        {
            return Regex.Replace(label.Trim(), @"\s+", " ");
        }

        private static string LinkDestination(string url, string title)
        {
            string destination = url.Any(Char.IsWhiteSpace) ? "<" + url + ">" : url;
            return destination + (title == null ? "" : " \"" + title.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"");
        }

        private static int ClosingBracket(string s, int start)
        {
            int depth = 1;
            for (int i = start + 1; i < s.Length; i++)
            {
                if (s[i] == '\\') i++;
                else if (s[i] == '[') depth++;
                else if (s[i] == ']' && --depth == 0) return i;
            }
            return -1;
        }

        private static string ExpandReferences(string line, Dictionary<string, string> defs, HashSet<string> used)
        {
            var result = new StringBuilder(line.Length);
            for (int i = 0; i < line.Length;)
            {
                int start = i;
                char c = line[i++];
                if (c == '\\' && i < line.Length) i++;
                else if (c == '`')
                {
                    while (i < line.Length && line[i] == c) i++;
                    string run = line.Substring(start, i - start);
                    int close = i;
                    while ((close = line.IndexOf(run, close, StringComparison.Ordinal)) >= 0)
                    {
                        int end = close + run.Length;
                        while (end < line.Length && line[end] == c) end++;
                        if (end - close == run.Length) { i = end; break; }
                        close = end;
                    }
                }
                else if (c == '[' && i < line.Length && line[i] != '!')
                {
                    int close = ClosingBracket(line, start);
                    if (close >= 0)
                    {
                        i = close + 1;
                        string title = line.Substring(start + 1, close - start - 1);
                        if (!title.StartsWith("[") && !title.StartsWith("^") && !title.StartsWith("!"))
                        {
                            if (i < line.Length && line[i] == '(')
                            {
                                int end = EndOfDestination(line, i);
                                if (end > i) i = end + 1;
                            }
                            else
                            {
                                string key = title;
                                if (i < line.Length && line[i] == '[')
                                {
                                    int end = ClosingBracket(line, i);
                                    if (end >= 0)
                                    {
                                        if (end > i + 1) key = line.Substring(i + 1, end - i - 1);
                                        i = end + 1;
                                    }
                                }
                                key = ReferenceKey(key);
                                string dest;
                                if (defs.TryGetValue(key, out dest))
                                {
                                    used.Add(key);
                                    result.Append('[').Append(title).Append("](").Append(dest).Append(')');
                                    continue;
                                }
                            }
                        }
                    }
                }
                result.Append(line, start, i - start);
            }
            return result.ToString();
        }

        private static int EndOfDestination(string line, int open)
        {
            int depth = 1;
            char quote = '\0';
            for (int i = open + 1; i < line.Length; i++)
            {
                char c = line[i];
                if (c == '\\') i++;
                else if (quote != '\0') { if (c == quote) quote = '\0'; }
                else if ((c == '"' || c == '\'') && Char.IsWhiteSpace(line[i - 1])) quote = c;
                else if (c == '(') depth++;
                else if (c == ')' && --depth == 0) return i;
            }
            return -1;
        }

        private static bool IsReferenceImage(string line)
        {
            string s = line.TrimStart();
            return line.Length - s.Length <= 3 && !line.StartsWith("\t") &&
                (s.StartsWith("![", StringComparison.Ordinal) && !s.StartsWith("![[", StringComparison.Ordinal)
                 || s.StartsWith("[![", StringComparison.Ordinal) || ReferenceDefinition.IsMatch(line));
        }

        private static bool TryReferenceImage(string line, XNamespace ns, out XElement block)
        {
            block = null;
            if (!IsReferenceImage(line)) return false;
            if (ReferenceDefinition.IsMatch(line))
            {
                if (line.Length > 262144) return false;
                block = TextBlock(ns, "");
                block.AddFirst(Meta(ns, UnusedReference, line));
                return true;
            }
            string s = line.Trim(), outer = null;
            if (s.StartsWith("[![", StringComparison.Ordinal))
            {
                int close = ClosingBracket(s, 0);
                if (close < 0 || close + 1 >= s.Length || s[close + 1] != '('
                    || EndOfDestination(s, close + 1) != s.Length - 1) return false;
                outer = s.Substring(close + 2, s.Length - close - 3).Trim();
                if (!IsWebAddress(outer)) return false;
                s = s.Substring(1, close - 1);
            }
            var alt = ImageAlt.Match(s);
            if (!alt.Success || EndOfDestination(s, alt.Length - 1) != s.Length - 1) return false;
            string label = Regex.Replace(alt.Groups[1].Value, @"\\([\\\[\]])", "$1");
            string destination = s.Substring(alt.Length, s.Length - alt.Length - 1).Trim();
            Match parsed = Regex.Match(destination, @"^(?:<([^>]+)>|(\S+?))(?:\s+(?:""((?:\\.|[^""\\])*)""|'((?:\\.|[^'\\])*)'))?$");
            if (!parsed.Success) return false;
            string url = parsed.Groups[1].Success ? parsed.Groups[1].Value : parsed.Groups[2].Value;
            Group rawTitle = parsed.Groups[3].Success ? parsed.Groups[3] : parsed.Groups[4];
            string title = rawTitle.Success ? Regex.Replace(rawTitle.Value, @"\\([\\'""\(\)])", "$1") : null;
            const string pngPrefix = "data:image/png;base64,";
            const string jpegPrefix = "data:image/jpeg;base64,";
            bool png = url.StartsWith(pngPrefix, StringComparison.OrdinalIgnoreCase);
            if (png || url.StartsWith(jpegPrefix, StringComparison.OrdinalIgnoreCase))
            {
                byte[] data;
                try { data = Convert.FromBase64String(url.Substring(png ? pngPrefix.Length : jpegPrefix.Length)); }
                catch (FormatException) { return false; }
                if (png && (data.Length < 33 || !data.Take(8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 })
                    || Encoding.ASCII.GetString(data, 12, 4) != "IHDR" || data.Skip(16).Take(4).All(b => b == 0)
                    || data.Skip(20).Take(4).All(b => b == 0))) return false;
                if (!png && (data.Length < 4 || data[0] != 255 || data[1] != 216 || data[2] != 255)) return false;
                var image = new XElement(ns + "Image", new XAttribute("format", png ? "png" : "jpg"),
                    new XAttribute("alt", label), new XElement(ns + "Data", Convert.ToBase64String(data)));
                if (png) SetPreviewSize(image, data);
                if (outer != null) image.SetAttributeValue("hyperlink", outer);
                block = new XElement(ns + "OE", image);
            }
            else
            {
                // A clipboard has no trusted vault path. Keep the target, and use a link for remote images.
                if (url.Length > 262144 || url.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) return false;
                string shown = WebUtility.HtmlEncode(label.Length > 0 ? label : url);
                if (IsWebAddress(url)) shown = "<a href=\"" + WebUtility.HtmlEncode(url) + "\">" + shown + "</a>";
                block = TextBlock(ns, shown);
                block.AddFirst(Meta(ns, ImageAddress, url));
                if (outer != null) block.AddFirst(Meta(ns, OuterImageLink, outer));
            }
            if (title != null && title.Length <= 262144) block.AddFirst(Meta(ns, ImageTitle, title));
            return true;
        }

        private static bool IsWebAddress(string text)
        {
            Uri uri;
            return Uri.TryCreate(text, UriKind.Absolute, out uri) && (uri.Scheme == "http" || uri.Scheme == "https");
        }

        private static bool WriteReferenceImage(XElement e, List<string> blocks, string assets, int depth = 0)
        {
            var ns = e.Name.Namespace;
            if (e.Name == ns + "Image")
            {
                string title = e.Parent == null ? null : MetaValue(e.Parent, ImageTitle);
                string outer = (string)e.Attribute("hyperlink");
                if (title == null && String.IsNullOrEmpty(outer)) return false;
                string image = ExportImage(e, assets);
                if (title != null && image.EndsWith(")"))
                    image = image.Substring(0, image.Length - 1) + LinkDestination("", title) + ")";
                blocks.Add(String.IsNullOrEmpty(outer) ? image : "[" + image + "](" + LinkDestination(outer, null) + ")");
                return true;
            }
            if (e.Name != ns + "OE") return false;
            string unused = MetaValue(e, UnusedReference);
            string address = MetaValue(e, ImageAddress);
            if (unused == null && address == null) return false;
            string markup = String.Concat(e.Elements(ns + "T").Select(t => t.Value));
            string label = InlineMarkup.Export(markup, true);
            if (unused != null)
            {
                blocks.Add(unused);
                if (label.Length != 0) blocks.Add(InlineMarkup.Export(markup));
            }
            else
            {
                Match current = Regex.Match(markup, @"<a\b[^>]*?\bhref\s*=\s*(?:""([^""]*)""|'([^']*)')", RegexOptions.IgnoreCase);
                if (current.Success) address = WebUtility.HtmlDecode(current.Groups[1].Success ? current.Groups[1].Value : current.Groups[2].Value);
                string image = "![" + label.Replace("\\", "\\\\").Replace("]", "\\]") + "]("
                    + LinkDestination(address, MetaValue(e, ImageTitle)) + ")";
                string outer = MetaValue(e, OuterImageLink);
                blocks.Add(outer == null ? image : "[" + image + "](" + LinkDestination(outer, null) + ")");
            }
            foreach (var kids in e.Elements(ns + "OEChildren")) WriteElement(kids, blocks, assets, depth + 1);
            return true;
        }
    }
}
