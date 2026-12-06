using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace MoreMarkdown
{
    internal static partial class PageConverter
    {
        private const string ObsidianTarget = "MoreMarkdown.Obsidian.Target";
        private const string WikiTargets = "MoreMarkdown.Obsidian.Links";
        private const string EmbedPreview = "MoreMarkdown.Obsidian.Preview";
        private const string HiddenComment = "MoreMarkdown.Obsidian.Comment";
        private static readonly Regex BlockAnchor = new Regex(@"(?:^|[ \t]+)\^([a-zA-Z0-9-]+)[ \t]*$");
        private static readonly Regex BlockEmbed = new Regex(@"^!\[\[(#\^[a-zA-Z0-9-]+)\]\]$");
        private static readonly Regex FootnoteDef = new Regex(@"^ {0,3}\[\^([^\]\s]+)\]:[ \t]*(.*)$");
        private static readonly Regex Details = new Regex(@"^<details(?<open>\s+open(?:\s*=\s*(?:""open""|'open'))?)?\s*>\s*<summary>(?<title>[^<>]*)</summary>\s*(?<body>(?:<p>[^<>]*</p>\s*)+)</details>$", RegexOptions.Singleline | RegexOptions.IgnoreCase);
        // Match code spans and escapes first, so literal examples never become references.
        private static readonly Regex LocalReference = new Regex(@"(?<code>`+)[\s\S]*?\k<code>|\\[\s\S]|(?<![!\[])\[\[(?<target>#[^|\]\n]+)(?:\|(?<alias>[^\]\n]+))?\]\]|\[\^(?<foot>[^\]\s]+)\]|\^\[(?<inline>[^\]\n]+)\]");

        private static bool IsObsidianBlockStart(string[] lines, int i)
        {
            string s = lines[i].Trim();
            return (i == 0 && s == "---") || s.StartsWith("<details", StringComparison.OrdinalIgnoreCase)
                || s.StartsWith("<!--", StringComparison.Ordinal) || s.StartsWith("%%", StringComparison.Ordinal)
                || BlockEmbed.IsMatch(s) || FootnoteDef.IsMatch(lines[i]);
        }

        private static bool TryObsidianBlock(string[] lines, ref int i, XNamespace ns, out XElement block)
        {
            block = null;
            string s = lines[i].Trim();
            if (i == 0 && s.TrimStart('\uFEFF') == "---")
            {
                int end = Array.FindIndex(lines, i + 1, x => x == "---" || x == "...");
                if (end <= i + 1) return false;
                string firstField = lines.Skip(i + 1).Take(end - i - 1).FirstOrDefault(x => x.Trim().Length != 0 && !x.TrimStart().StartsWith("#", StringComparison.Ordinal));
                if (firstField == null || !Regex.IsMatch(firstField, @"^[^\s#-][^:]*:(?:\s|$)")) return false;
                block = TextBlock(ns, "Properties", "obsidian-yaml");
                block.SetAttributeValue("collapsed", true);
                block.AddFirst(Meta(ns, ObsidianTarget, lines[end]));
                // OneNote normalizes <br> inside a single imported T. YAML line boundaries
                // and leading spaces are semantic, so give every line its own editable OE.
                block.Add(new XElement(ns + "OEChildren", lines.Skip(i + 1).Take(end - i - 1)
                    .Select(line => TextBlock(ns, line.Length == 0 ? "\u200b" : CodeHtml(line)))));
                i = end;
                return true;
            }
            if (s.StartsWith("<!--", StringComparison.Ordinal) || s.StartsWith("%%", StringComparison.Ordinal))
            {
                string close = s.StartsWith("<!--", StringComparison.Ordinal) ? "-->" : "%%";
                int startLength = close == "-->" ? 4 : 2;
                int end = i;
                if (s.Substring(startLength).IndexOf(close, StringComparison.Ordinal) < 0)
                {
                    end = Array.FindIndex(lines, i + 1, x => x.Contains(close));
                    if (end < 0) return false;
                }
                string source = String.Join("\n", lines.Skip(i).Take(end - i + 1));
                int openAt = source.IndexOf(close == "-->" ? "<!--" : "%%", StringComparison.Ordinal);
                int closeAt = source.IndexOf(close, openAt + startLength, StringComparison.Ordinal);
                if (source.Substring(closeAt + close.Length).Trim().Length != 0 || Encoding.UTF8.GetByteCount(source) > 196608) return false;
                // A plain empty OE can be dropped during OneNote normalization. A zero-width
                // character keeps the source-only comment anchored in its original position.
                block = TextBlock(ns, "\u200b", "obsidian-comment");
                block.AddFirst(Meta(ns, HiddenComment, Convert.ToBase64String(Encoding.UTF8.GetBytes(source))));
                i = end;
                return true;
            }
            if (s.StartsWith("<details", StringComparison.OrdinalIgnoreCase))
            {
                int end = Array.FindIndex(lines, i, x => x.TrimEnd().EndsWith("</details>", StringComparison.OrdinalIgnoreCase));
                if (end < 0) return false;
                var details = Details.Match(String.Join("\n", lines.Skip(i).Take(end - i + 1)).Trim());
                if (!details.Success) return false;
                block = TextBlock(ns, WebUtility.HtmlEncode(WebUtility.HtmlDecode(details.Groups["title"].Value)), "obsidian-details");
                bool open = details.Groups["open"].Success;
                block.SetAttributeValue("collapsed", !open);
                block.AddFirst(Meta(ns, ObsidianTarget, open ? "open" : "closed"));
                var paragraphs = Regex.Matches(details.Groups["body"].Value, @"<p>([^<>]*)</p>", RegexOptions.Singleline | RegexOptions.IgnoreCase).Cast<Match>();
                block.Add(new XElement(ns + "OEChildren", paragraphs.Select(p => TextBlock(ns, WebUtility.HtmlEncode(WebUtility.HtmlDecode(p.Groups[1].Value))))));
                i = end;
                return true;
            }
            Match embed = BlockEmbed.Match(s);
            if (embed.Success)
            {
                string target = embed.Groups[1].Value;
                block = TextBlock(ns, WebUtility.HtmlEncode("Embedded block · " + target.Substring(2)), "obsidian-embed");
                block.AddFirst(Meta(ns, ObsidianTarget, target));
                return true;
            }
            Match footnote = FootnoteDef.Match(lines[i]);
            if (!footnote.Success) return false;
            var body = new List<string> { footnote.Groups[2].Value };
            while (i + 1 < lines.Length)
            {
                if (lines[i + 1].StartsWith("    ", StringComparison.Ordinal) || lines[i + 1].StartsWith("\t", StringComparison.Ordinal))
                {
                    string next = lines[++i];
                    body.Add(next.Substring(next[0] == '\t' ? 1 : 4));
                }
                else if (String.IsNullOrWhiteSpace(lines[i + 1]) && i + 2 < lines.Length && (lines[i + 2].StartsWith("    ", StringComparison.Ordinal) || lines[i + 2].StartsWith("\t", StringComparison.Ordinal))) { body.Add(""); i++; }
                else break;
            }
            block = TextBlock(ns, WebUtility.HtmlEncode("Footnote · " + footnote.Groups[1].Value), "obsidian-footnote");
            block.AddFirst(Meta(ns, ObsidianTarget, footnote.Groups[1].Value));
            var children = Parse(String.Join("\n", body), ns);
            if (children.Count != 0) block.Add(new XElement(ns + "OEChildren", children));
            return true;
        }

        private static XElement ObsidianParagraph(XNamespace ns, string markdown)
        {
            Match anchor = BlockAnchor.Match(markdown);
            string body = anchor.Success ? markdown.Substring(0, anchor.Index) : markdown;
            var links = new List<XElement>();
            var replacements = new List<string>();
            var template = new StringBuilder();
            string prefix = "MoreMarkdownLocalRef";
            while (body.IndexOf(prefix, StringComparison.Ordinal) >= 0) prefix += "Q";
            int pos = 0;
            foreach (Match m in LocalReference.Matches(body))
            {
                bool wiki = m.Groups["target"].Success, foot = m.Groups["foot"].Success, inline = m.Groups["inline"].Success;
                if (!wiki && !foot && !inline) continue;
                template.Append(body, pos, m.Index - pos).Append(prefix).Append(replacements.Count).Append("Z");
                if (wiki)
                {
                    string target = m.Groups["target"].Value;
                    string label = m.Groups["alias"].Success ? m.Groups["alias"].Value : target.TrimStart('#', '^');
                    links.Add(new XElement("link", new XAttribute("target", target), new XAttribute("label", label), new XAttribute("alias", m.Groups["alias"].Success)));
                    replacements.Add(WebUtility.HtmlEncode("‹" + label + "›"));
                }
                else if (foot) replacements.Add(WebUtility.HtmlEncode("〔" + m.Groups["foot"].Value + "〕"));
                else replacements.Add("⁽" + InlineMarkup.Import(m.Groups["inline"].Value) + "⁾");
                pos = m.Index + m.Length;
            }
            if (!anchor.Success && pos == 0) return TextBlock(ns, InlineMarkup.Import(markdown));
            template.Append(body, pos, body.Length - pos);
            string html = InlineMarkup.Import(template.ToString());
            html = Regex.Replace(html, prefix + @"(\d+)Z", m => replacements[Int32.Parse(m.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture)]);
            var oe = TextBlock(ns, html, "obsidian-paragraph");
            if (anchor.Success) oe.AddFirst(Meta(ns, ObsidianTarget, anchor.Groups[1].Value));
            if (links.Count > 0)
            {
                string map = new XElement("links", links).ToString(SaveOptions.DisableFormatting);
                if (map.Length > 262144) return TextBlock(ns, InlineMarkup.Import(markdown));
                oe.AddFirst(Meta(ns, WikiTargets, map));
            }
            return oe;
        }

        private static string ReadObsidianText(XElement oe, bool plain)
        {
            return String.Concat(oe.Elements(oe.Name.Namespace + "T").Select(t => InlineMarkup.Export(t.Value, plain)));
        }

        private static void ResolveObsidianEmbeds(List<XElement> blocks)
        {
            if (blocks.Count == 0) return;
            XNamespace ns = blocks[0].Name.Namespace;
            var owners = blocks.SelectMany(b => b.DescendantsAndSelf(ns + "OE")).ToList();
            var anchors = owners.Where(e => MetaValue(e, BlockType) == "obsidian-paragraph" && MetaValue(e, ObsidianTarget) != null)
                .GroupBy(e => MetaValue(e, ObsidianTarget), StringComparer.Ordinal).Where(group => group.Count() == 1)
                .ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal);
            foreach (var embed in owners.Where(e => MetaValue(e, BlockType) == "obsidian-embed"))
            {
                string target = MetaValue(embed, ObsidianTarget);
                XElement owner;
                if (target == null || !target.StartsWith("#^", StringComparison.Ordinal) || !anchors.TryGetValue(target.Substring(2), out owner)) continue;
                string preview = ReadObsidianText(owner, true);
                if (preview.Length > 262144) continue;
                embed.Elements(ns + "T").Remove();
                embed.Add(owner.Elements(ns + "T").Select(t => new XElement(t)));
                var existing = embed.Elements(ns + "Meta").FirstOrDefault(m => (string)m.Attribute("name") == EmbedPreview);
                if (existing == null) embed.AddFirst(Meta(ns, EmbedPreview, preview));
                else existing.SetAttributeValue("content", preview);
            }
        }

        private static bool WriteObsidianBlock(XElement e, List<string> blocks, string assets, int depth)
        {
            if (e.Name.LocalName != "OE") return false;
            string kind = MetaValue(e, BlockType);
            if (kind == null || !kind.StartsWith("obsidian-", StringComparison.Ordinal)) return false;
            var ns = e.Name.Namespace;
            string target = MetaValue(e, ObsidianTarget);
            var children = e.Elements(ns + "OEChildren").ToList();
            string text = ReadObsidianText(e, true);
            switch (kind)
            {
                case "obsidian-yaml":
                    string yaml = String.Join("\n", children.SelectMany(c => c.Descendants(ns + "OE"))
                        .Select(o => ReadObsidianText(o, true)).Select(line => line == "\u200b" ? "" : line));
                    blocks.Add("---\n" + yaml + "\n" + (target == "..." ? "..." : "---"));
                    return true;
                case "obsidian-comment":
                    string stored = MetaValue(e, HiddenComment);
                    if (stored != null)
                    {
                        try { blocks.Add(Encoding.UTF8.GetString(Convert.FromBase64String(stored))); }
                        catch (FormatException) { }
                    }
                    string added = ReadObsidianText(e, false).Replace("\u200b", "");
                    if (added.Length > 0) blocks.Add(added);
                    break;
                case "obsidian-details":
                    var details = new List<string> { target == "open" ? "<details open>" : "<details>", "<summary>" + WebUtility.HtmlEncode(text) + "</summary>" };
                    foreach (var group in children)
                        foreach (var child in group.Descendants(ns + "OE"))
                            details.Add("<p>" + WebUtility.HtmlEncode(ReadObsidianText(child, true)) + "</p>");
                    details.Add("</details>");
                    blocks.Add(String.Join("\n", details));
                    return true;
                case "obsidian-footnote":
                    string label = text.StartsWith("Footnote · ", StringComparison.Ordinal) ? text.Substring("Footnote · ".Length) : text;
                    string definition = ExportFragment(children, assets);
                    blocks.Add("[^" + (String.IsNullOrWhiteSpace(label) ? target : label) + "]: " + definition.Replace("\n", "\n    "));
                    return true;
                case "obsidian-embed":
                    string preview = MetaValue(e, EmbedPreview) ?? (target != null && target.StartsWith("#^", StringComparison.Ordinal) ? "Embedded block · " + target.Substring(2) : "");
                    blocks.Add(text == preview && target != null ? "![[" + target + "]]" : ReadObsidianText(e, false));
                    break;
                default: return false;
            }
            foreach (var group in children) WriteElement(group, blocks, assets, depth + 1);
            return true;
        }

        private static string RestoreObsidianParagraph(XElement e, string paragraph)
        {
            paragraph = RestoreLocalLinks(paragraph, MetaValue(e, WikiTargets));
            paragraph = Regex.Replace(paragraph, @"〔([^〕\s]+)〕", "[^$1]");
            paragraph = Regex.Replace(paragraph, @"⁽([^⁾\n]+)⁾", "^[$1]");
            string target = MetaValue(e, ObsidianTarget);
            return target == null ? paragraph : paragraph + (paragraph.Length == 0 ? "" : " ") + "^" + target;
        }

        private static string RestoreLocalLinks(string text, string map)
        {
            if (map == null) return text;
            XElement[] refs;
            try
            {
                using (var reader = XmlReader.Create(new StringReader(map), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 262144 }))
                    refs = XElement.Load(reader).Elements("link").Where(r => (string)r.Attribute("target") != null).ToArray();
            }
            catch (XmlException) { return text; }
            var labels = Regex.Matches(text, @"‹([^›\n]*)›").Cast<Match>().ToList();
            int index = 0;
            return Regex.Replace(text, @"‹([^›\n]*)›", m => {
                string alias = m.Groups[1].Value;
                XElement link = labels.Count == refs.Length ? refs[index++] : null;
                if (link == null || (string)link.Attribute("label") != alias)
                {
                    var matches = refs.Where(x => (string)x.Attribute("label") == alias).Take(2).ToArray();
                    if (matches.Length == 1) link = matches[0];
                }
                if (link == null) return m.Value;
                string target = (string)link.Attribute("target");
                bool useAlias = (string)link.Attribute("alias") == "true" || (string)link.Attribute("label") != alias;
                return "[[" + target + (useAlias ? "|" + alias : "") + "]]";
            });
        }

        private static string WithPageCaption(string body, string caption, bool fallbackCaption = false)
        {
            if (String.IsNullOrWhiteSpace(caption)) return body.TrimEnd() + "\n";
            string front = "";
            var yaml = Regex.Match(body, @"\A---\n(?:[ \t]*(?:#[^\n]*)?\n)*[^\s#-][^:\n]*:(?=\s|$)[\s\S]*?\n(?:---|\.\.\.)(?:\n\n|\z)");
            if (yaml.Success)
            {
                // For an untitled page, OneNote derives its name from the visible Properties
                // outline. An actual title supplied by the author still belongs in the export.
                if (fallbackCaption && caption == "Properties") return body.TrimEnd() + "\n";
                front = yaml.Value.TrimEnd() + "\n\n";
                body = body.Substring(yaml.Length);
            }
            string heading = "# " + caption;
            if (body != heading && !body.StartsWith(heading + "\n", StringComparison.Ordinal)) body = heading + (body.Length == 0 ? "" : "\n\n" + body);
            return (front + body).TrimEnd() + "\n";
        }
    }
}
