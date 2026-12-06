using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace MoreMarkdown
{
    internal static partial class PageConverter
    {
        private const string DiagramSource = "MoreMarkdown.Mermaid.Source.v1";
        private const string DiagramIdentity = "MoreMarkdown.Mermaid.Id";
        private const string BlockType = "MoreMarkdown.Block";
        private const string HardBreakAfter = "MoreMarkdown.HardBreakAfter";
        private const string EmptyCodeLine = "MoreMarkdown.EmptyCodeLine";
        private const string CodeLabel = "MoreMarkdown.CodeLabel";
        private const string CodeStyle = "font-family:Consolas;font-size:11pt";
        private static readonly Regex Fence = new Regex(@"^ {0,3}(`{3,}|~{3,})[ \t]*(.*)$");
        private static readonly Regex Heading = new Regex(@"^ {0,3}(#{1,6})(?:[ \t]+(.*)|$)");
        private static readonly Regex ListItem = new Regex(@"^( *)(?:([-+*])|(\d{1,9})[.)])[ \t]+(.*)$");

        public static XElement Import(string markdown, XElement page)
        {
            if (page == null || page.Name.LocalName != "Page") throw new ArgumentException("Expected a OneNote Page.", "page");
            var result = new XElement(page);
            var ns = result.Name.Namespace;
            var elements = Parse(markdown, ns);
            BindNoteTags(result, elements);
            if (elements.Count > 0)
                result.Add(new XElement(ns + "Outline", new XElement(ns + "OEChildren", elements)));
            return result;
        }

        public static List<XElement> Parse(string markdown, XNamespace ns)
        {
            if (markdown == null) throw new ArgumentNullException("markdown");
            string[] lines = markdown.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            ResolveReferences(lines);
            var blocks = new List<XElement>();
            var listParents = new List<KeyValuePair<int, XElement>>();
            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i], trimmed = line.Trim();
                if (trimmed.Length == 0) { listParents.Clear(); continue; }
                Match fence = Fence.Match(line), item = ListItem.Match(line);
                if (!item.Success) listParents.Clear();
                XElement richBlock;
                if (TryObsidianBlock(lines, ref i, ns, out richBlock) ||
                    TryRichBlock(lines, ref i, ns, out richBlock) ||
                    TryReferenceImage(line, ns, out richBlock))
                {
                    if (richBlock != null) blocks.Add(richBlock);
                }
                else if (IndentedCodeLine(line) && !(item.Success && listParents.Any(p => p.Key < item.Groups[1].Length)))
                {
                    var code = new List<string> { StripCodeIndent(line) };
                    int last = i;
                    for (int next = i + 1; next < lines.Length; next++)
                    {
                        if (String.IsNullOrWhiteSpace(lines[next])) code.Add("");
                        else if (IndentedCodeLine(lines[next]))
                        {
                            code.Add(StripCodeIndent(lines[next]));
                            last = next;
                        }
                        else break;
                    }
                    blocks.Add(CodeBlock(ns, "", String.Join("\n", code.Take(last - i + 1))));
                    i = last;
                }
                else if (fence.Success)
                {
                    string marker = fence.Groups[1].Value, info = fence.Groups[2].Value.Trim();
                    int end = i + 1;
                    while (end < lines.Length && !ClosesFence(lines[end], marker)) end++;
                    string code = String.Join("\n", lines.Skip(i + 1).Take(end - i - 1));
                    if (end == lines.Length && code.EndsWith("\n", StringComparison.Ordinal)) code = code.Substring(0, code.Length - 1);
                    blocks.Add(info.Equals("mermaid", StringComparison.OrdinalIgnoreCase)
                        ? Mermaid(ns, code) : CodeBlock(ns, info, code));
                    i = end;
                }
                else if (trimmed == "$$")
                {
                    int end = Array.FindIndex(lines, i + 1, s => s.Trim() == "$$");
                    if (end < 0) blocks.Add(TextBlock(ns, "$$"));
                    else
                    {
                        string formula = String.Join("\n", lines.Skip(i + 1).Take(end - i - 1));
                        blocks.Add(TextBlock(ns, InlineMarkup.Equation(formula, true)));
                        i = end;
                    }
                }
                else if (trimmed.Length > 4 && trimmed.StartsWith("$$") && trimmed.EndsWith("$$"))
                    blocks.Add(TextBlock(ns, InlineMarkup.Equation(trimmed.Substring(2, trimmed.Length - 4), true)));
                else if (Heading.IsMatch(line))
                {
                    Match match = Heading.Match(line);
                    string title = Regex.Replace(match.Groups[2].Value, @"\s+#+\s*$", "");
                    blocks.Add(HeadingBlock(ns, title, match.Groups[1].Length));
                }
                else if (i + 1 < lines.Length && Regex.IsMatch(lines[i + 1], @"^ {0,3}(=+|-+)[ \t]*$") && !item.Success)
                {
                    blocks.Add(HeadingBlock(ns, line, lines[++i].Trim()[0] == '=' ? 1 : 2));
                }
                else if (Regex.IsMatch(trimmed, @"^(?:(?:\* *){3,}|(?:- *){3,}|(?:_ *){3,})$"))
                    blocks.Add(TextBlock(ns, "&#8212;&#8212;&#8212;", "rule"));
                else if (item.Success)
                {
                    bool ordered = item.Groups[3].Success;
                    var node = TaggedTextBlock(ns, item.Groups[4].Value, true);
                    if (!HasPendingTask(node)) node.Element(ns + "T").AddBeforeSelf(new XElement(ns + "List", ordered
                        ? new XElement(ns + "Number", new XAttribute("numberSequence", "0"), new XAttribute("numberFormat", "##."),
                            new XAttribute("restartNumberingAt", item.Groups[3].Value))
                        : new XElement(ns + "Bullet", new XAttribute("bullet", "2"))));
                    int indent = item.Groups[1].Length;
                    while (listParents.Count > 0 && listParents.Last().Key >= indent) listParents.RemoveAt(listParents.Count - 1);
                    if (listParents.Count == 0) blocks.Add(node);
                    else
                    {
                        var parent = listParents.Last().Value;
                        var children = parent.Element(ns + "OEChildren");
                        if (children == null) { children = new XElement(ns + "OEChildren"); parent.Add(children); }
                        children.Add(node);
                    }
                    listParents.Add(new KeyValuePair<int, XElement>(indent, node));
                    ReadListContinuation(lines, ref i, node, item.Groups[4].Index);
                }
                else
                {
                    var para = new StringBuilder(line);
                    while (i + 1 < lines.Length && !StartsBlock(lines, i + 1)
                        && !(i + 2 < lines.Length && Regex.IsMatch(lines[i + 2], @"^ {0,3}(=+|-+)[ \t]*$")))
                        para.Append('\n').Append(lines[++i]);
                    blocks.AddRange(HardLineParagraphs(TaggedTextBlock(ns, para.ToString(), false)));
                }
            }
            ResolveObsidianEmbeds(blocks);
            return blocks;
        }

        private static bool StartsBlock(string[] lines, int index)
        {
            string line = lines[index];
            string value = line.Trim();
            return value.Length == 0 || value.StartsWith("$$") || Heading.IsMatch(line) || Fence.IsMatch(line)
                || ListItem.IsMatch(line) || IsRichBlockStart(lines, index) || IsObsidianBlockStart(lines, index)
                || IsReferenceImage(line) || Regex.IsMatch(value, @"^(?:(?:\* *){3,}|(?:- *){3,}|(?:_ *){3,})$");
        }

        private static bool IndentedCodeLine(string line)
        {
            return line.StartsWith("    ", StringComparison.Ordinal) || line.StartsWith("\t", StringComparison.Ordinal);
        }

        private static string StripCodeIndent(string line) { return line.Substring(line[0] == '\t' ? 1 : 4); }

        private static void ReadListContinuation(string[] lines, ref int index, XElement parent, int indent)
        {
            // A blank line followed by text indented to the list item's content column
            // begins a second paragraph inside that item. Nested list markers stay in the main parser.
            int next = index + 1;
            while (next < lines.Length && String.IsNullOrWhiteSpace(lines[next])) next++;
            if (next >= lines.Length || next == index + 1) return;
            string prefix = new string(' ', indent);
            if (!lines[next].StartsWith(prefix, StringComparison.Ordinal) || ListItem.IsMatch(lines[next])) return;
            var paragraphs = new List<string>();
            int last = next;
            while (next < lines.Length)
            {
                if (String.IsNullOrWhiteSpace(lines[next])) paragraphs.Add("");
                else if (lines[next].StartsWith(prefix, StringComparison.Ordinal) && !ListItem.IsMatch(lines[next]))
                {
                    paragraphs.Add(lines[next].Substring(indent));
                    last = next;
                }
                else break;
                next++;
            }
            var ns = parent.Name.Namespace;
            var nodes = Parse(String.Join("\n", paragraphs), ns);
            foreach (var node in nodes)
                node.AddFirst(Meta(ns, "MoreMarkdown.ListContinuation", indent.ToString(CultureInfo.InvariantCulture)));
            if (nodes.Count > 0) parent.Add(new XElement(ns + "OEChildren", nodes));
            index = last;
        }

        private static bool ClosesFence(string line, string opening)
        {
            return line.Length - line.TrimStart(' ').Length <= 3 && line.TrimEnd().TrimStart(' ').Length >= opening.Length
                && line.TrimEnd().TrimStart(' ').All(c => c == opening[0]);
        }

        private static XElement HeadingBlock(XNamespace ns, string title, int level)
        {
            var node = TaggedTextBlock(ns, title, false);
            node.Elements(ns + "Meta").Where(m => (string)m.Attribute("name") == BlockType).Remove();
            node.AddFirst(Meta(ns, BlockType, "h" + level));
            // A semibold typeface gives the title visual weight without introducing
            // Markdown strong emphasis when OneNote writes the HTML back.
            node.SetAttributeValue("style", "font-family:Segoe UI Semibold;font-size:" + new[] { 20, 16, 14, 13, 12, 11 }[level - 1] + "pt");
            return node;
        }

        private static XElement TextBlock(XNamespace ns, string markup, string kind = null)
        {
            var oe = new XElement(ns + "OE");
            if (kind != null) oe.Add(Meta(ns, BlockType, kind));
            oe.Add(new XElement(ns + "T", new XCData(markup)));
            return oe;
        }

        private static string CodeHtml(string code)
        {
            // Preserve leading/repeated spaces across OneNote's HTML import and the reverse conversion.
            return "<span style='font-family:Consolas'>" + WebUtility.HtmlEncode(code)
                .Replace(" ", "&#160;").Replace("\n", "<br />") + "</span>";
        }

        private static IEnumerable<XElement> HardLineParagraphs(XElement paragraph)
        {
            var ns = paragraph.Name.Namespace;
            var run = paragraph.Element(ns + "T");
            if (run == null || run.Value.IndexOf("<br", StringComparison.OrdinalIgnoreCase) < 0) { yield return paragraph; yield break; }
            var lines = InlineMarkup.SplitHardLines(run.Value);
            if (lines.Count == 1) { yield return paragraph; yield break; }
            // Desktop OneNote discards HTML br in some import paths. Real sibling
            // paragraphs keep the text editable and retain the break on readback.
            for (int i = 0; i < lines.Count; i++)
            {
                var part = new XElement(paragraph);
                part.Element(ns + "T").ReplaceNodes(new XCData(lines[i]));
                if (i + 1 < lines.Count)
                {
                    part.Elements(ns + "Meta").Where(m => (string)m.Attribute("name") == ObsidianTarget ||
                        (string)m.Attribute("name") == PendingTag).Remove();
                    part.AddFirst(Meta(ns, HardBreakAfter, "1"));
                }
                yield return part;
            }
        }

        private static XElement CodeBlock(XNamespace ns, string language, string code)
        {
            var lines = new XElement(ns + "OEChildren");
            if (language.Length > 0)
            {
                string label = language.Split((char[])null, StringSplitOptions.RemoveEmptyEntries)[0];
                if (label.Equals("python", StringComparison.OrdinalIgnoreCase)) label = "Python";
                var caption = TextBlock(ns, WebUtility.HtmlEncode(label));
                caption.AddFirst(Meta(ns, CodeLabel, "1"));
                caption.SetAttributeValue("alignment", "right");
                caption.SetAttributeValue("style", "font-family:Segoe UI;font-size:9pt");
                caption.SetAttributeValue("spaceAfter", 2);
                lines.Add(caption);
            }
            foreach (string line in code.Split('\n'))
            {
                var row = TextBlock(ns, CodeHtml(line.Length == 0 ? "\u200B" : line));
                row.SetAttributeValue("style", CodeStyle);
                if (line.Length == 0) row.AddFirst(Meta(ns, EmptyCodeLine, "1"));
                lines.Add(row);
            }
            lines.Elements().First().SetAttributeValue("spaceBefore", 4);
            lines.Elements().Last().SetAttributeValue("spaceAfter", 4);
            var cell = new XElement(ns + "Cell", new XAttribute("shadingColor", "#E8EEF6"), new XAttribute("style", CodeStyle), lines);
            return new XElement(ns + "OE", Meta(ns, BlockType, "code:" + language),
                new XElement(ns + "Table", new XAttribute("bordersVisible", false), new XElement(ns + "Row", cell)));
        }

        internal static bool IsCodeBlock(XElement e)
        {
            return e.Name.LocalName == "OE" && (MetaValue(e, BlockType) ?? "").StartsWith("code:", StringComparison.Ordinal);
        }

        internal static bool IsCodeLabel(XElement e)
        {
            return e.Name.LocalName == "OE" && MetaValue(e, CodeLabel) != null;
        }

        private static bool WriteCodeTable(XElement e, List<string> blocks)
        {
            var ns = e.Name.Namespace;
            var table = e.Element(ns + "Table");
            if (table == null || !IsCodeBlock(e)) return false;
            var lines = new List<string>();
            foreach (var row in table.Descendants(ns + "OE"))
            {
                if (IsCodeLabel(row)) continue;
                string text = InlineMarkup.Export(String.Concat(row.Elements(ns + "T").Select(t => t.Value)), true);
                if (MetaValue(row, EmptyCodeLine) != null) text = text.Replace("\u200B", "");
                lines.Add(text);
            }
            blocks.Add(Fenced(MetaValue(e, BlockType).Substring(5), String.Join("\n", lines)));
            return true;
        }

        private static XElement Meta(XNamespace ns, string name, string value)
        {
            return new XElement(ns + "Meta", new XAttribute("name", name), new XAttribute("content", value));
        }

        private static string MetaValue(XElement owner, string name)
        {
            var value = owner.Elements(owner.Name.Namespace + "Meta").FirstOrDefault(m => (string)m.Attribute("name") == name);
            return value == null ? null : (string)value.Attribute("content");
        }

        private static XElement Mermaid(XNamespace ns, string source)
        {
            string encoded = EncodeDiagram(source);
            byte[] png = DiagramBridge.Render(source);
            var image = new XElement(ns + "Image", new XAttribute("format", "png"), new XAttribute("alt", "Mermaid diagram"),
                new XElement(ns + "Data", Convert.ToBase64String(png)));
            SetPreviewSize(image, png);
            return new XElement(ns + "OE", Meta(ns, DiagramIdentity, Guid.NewGuid().ToString("N")),
                Meta(ns, DiagramSource, encoded), image);
        }

        private static string EncodeDiagram(string source)
        {
            // The xs2013 one:Meta content attribute permits up to 262144 characters.
            if (source == null || Encoding.UTF8.GetByteCount(source) > 196608)
                throw new ArgumentException("The Mermaid source exceeds the available OneNote metadata size.");
            return Convert.ToBase64String(Encoding.UTF8.GetBytes(source));
        }

        private static void SetPreviewSize(XElement image, byte[] png)
        {
            if (png.Length < 24) throw new InvalidDataException("Incomplete PNG preview.");
            var ns = image.Name.Namespace;
            double pixelWidth = ((uint)png[16] << 24) + ((uint)png[17] << 16) + ((uint)png[18] << 8) + png[19];
            double pixelHeight = ((uint)png[20] << 24) + ((uint)png[21] << 16) + ((uint)png[22] << 8) + png[23];
            if (pixelWidth == 0 || pixelHeight == 0) throw new InvalidDataException("Invalid PNG preview dimensions.");
            var size = image.Element(ns + "Size");
            double width;
            if (size == null || !Double.TryParse((string)size.Attribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, out width) || width <= 0)
                width = Math.Min(650, pixelWidth * .75);
            var replacement = new XElement(ns + "Size", new XAttribute("width", width.ToString("0.###", CultureInfo.InvariantCulture)),
                new XAttribute("height", (width * pixelHeight / pixelWidth).ToString("0.###", CultureInfo.InvariantCulture)));
            if (size != null) size.ReplaceWith(replacement);
            else if (image.Element(ns + "Position") != null) image.Element(ns + "Position").AddAfterSelf(replacement);
            else image.AddFirst(replacement);
        }

        private static string SourceOf(XElement owner)
        {
            var image = owner.Name.LocalName == "Image" ? owner : owner.Element(owner.Name.Namespace + "Image");
            if (image == null) return null;
            string encoded = MetaValue(owner, DiagramSource);
            if (encoded != null)
            {
                try { return new UTF8Encoding(false, true).GetString(Convert.FromBase64String(encoded)); }
                catch (FormatException) { }
                catch (DecoderFallbackException) { }
            }
            // A pasted/copied image may keep its native PNG bytes while losing the owning OE's metadata.
            var data = image.Element(owner.Name.Namespace + "Data");
            if (data == null || !data.Value.StartsWith("iVBOR", StringComparison.Ordinal)) return null;
            try { return DiagramBridge.ReadSource(Convert.FromBase64String(data.Value)); }
            catch (FormatException) { return null; }
        }

        public static string DiagramId(XElement element)
        {
            if (element == null) return null;
            var owner = element.AncestorsAndSelf().FirstOrDefault(n => n.Name.LocalName == "OE")
                ?? element.AncestorsAndSelf().FirstOrDefault(n => n.Name.LocalName == "Image");
            if (owner == null) return null;
            string source = SourceOf(owner);
            if (source == null) return null;
            // A copied OE gets a distinct OneNote object ID even if Office copied our metadata.
            string objectId = (string)owner.Attribute("objectID");
            string id = objectId ?? MetaValue(owner, DiagramIdentity);
            if (id != null) return id;
            using (var sha = SHA256.Create()) return "png-" + BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(source))).Replace("-", "");
        }

        public static Dictionary<string, string> ReadDiagrams(XElement page)
        {
            var ns = page.Name.Namespace;
            return page.DescendantsAndSelf().Where(n => n.Name == ns + "OE" || (n.Name == ns + "Image" && (n.Parent == null || n.Parent.Name != ns + "OE")))
                .Select(n => new { Id = DiagramId(n), Element = n }).Where(n => n.Id != null)
                .GroupBy(n => n.Id).Where(g => g.Count() == 1).ToDictionary(g => g.Key, g => SourceOf(g.First().Element));
        }

        public static bool TryEditDiagram(XElement page, string id, string source)
        {
            if (String.IsNullOrEmpty(id)) return false;
            var ns = page.Name.Namespace;
            var owners = page.DescendantsAndSelf(ns + "OE").Where(n => n.Element(ns + "Image") != null && DiagramId(n) == id).ToList();
            if (owners.Count != 1) return false;
            var owner = owners[0];
            var image = owner.Element(ns + "Image");
            if (image == null) return false;
            string encoded = EncodeDiagram(source);
            byte[] png = DiagramBridge.Render(source);
            var data = image.Element(ns + "Data") ?? image.Element(ns + "CallbackID") ?? image.Element(ns + "File");
            if (data == null) return false;
            data.ReplaceWith(new XElement(ns + "Data", Convert.ToBase64String(png)));
            SetPreviewSize(image, png);
            image.Elements(ns + "OCRData").Remove();
            var meta = owner.Elements(ns + "Meta").FirstOrDefault(m => (string)m.Attribute("name") == DiagramSource);
            if (meta != null) meta.SetAttributeValue("content", encoded);
            else
            {
                var anchor = owner.Element(ns + "List") ?? image;
                anchor.AddBeforeSelf(Meta(ns, DiagramSource, encoded));
                if (MetaValue(owner, DiagramIdentity) == null) anchor.AddBeforeSelf(Meta(ns, DiagramIdentity, Guid.NewGuid().ToString("N")));
            }
            return true;
        }

        public static string Export(XElement page, string assetDirectory = null)
        {
            if (page == null || page.Name.LocalName != "Page") throw new ArgumentException("Expected a OneNote Page.", "page");
            var ns = page.Name.Namespace;
            var title = page.Element(ns + "Title");
            string caption = title == null ? "" : InlineMarkup.Export(String.Concat(title.Descendants(ns + "T").Select(t => t.Value)), true);
            bool fallbackCaption = String.IsNullOrWhiteSpace(caption);
            if (fallbackCaption) caption = (string)page.Attribute("name") ?? "";
            var content = page.Elements().Where(e => new[] { "Outline", "Image", "InkDrawing", "InsertedFile", "MediaFile", "FutureObject" }
                .Contains(e.Name.LocalName))
                .OrderBy(e => Coordinate(e, "y")).ThenBy(e => Coordinate(e, "x"));
            string body = ExportFragment(content, assetDirectory);
            return WithPageCaption(body, caption, fallbackCaption);
        }

        private static double Coordinate(XElement obj, string axis)
        {
            var position = obj.Element(obj.Name.Namespace + "Position");
            double result;
            return position != null && Double.TryParse((string)position.Attribute(axis), NumberStyles.Float,
                CultureInfo.InvariantCulture, out result) ? result : 0;
        }

        public static string ExportFragment(IEnumerable<XElement> elements, string assetDirectory = null)
        {
            var blocks = new List<string>();
            foreach (var element in elements) WriteElement(element, blocks, assetDirectory, 0);
            var text = new StringBuilder();
            for (int i = 0; i < blocks.Count; i++)
            {
                if (i > 0 && !blocks[i - 1].EndsWith("  \n", StringComparison.Ordinal))
                {
                    bool listPair = Regex.IsMatch(blocks[i - 1], @"^\s*(?:-|\d+\.) ") && Regex.IsMatch(blocks[i], @"^\s*(?:-|\d+\.) ");
                    text.Append(listPair ? "\n" : "\n\n");
                }
                text.Append(blocks[i]);
            }
            return text.ToString();
        }

        private static void WriteElement(XElement e, List<string> blocks, string assets, int depth)
        {
            var ns = e.Name.Namespace;
            if (WriteCodeTable(e, blocks))
            {
                foreach (var group in e.Elements(ns + "OEChildren")) WriteElement(group, blocks, assets, depth + 1);
                return;
            }
            if (WriteObsidianBlock(e, blocks, assets, depth) || WriteRichBlock(e, blocks, assets, depth) ||
                WriteReferenceImage(e, blocks, assets, depth)) return;
            switch (e.Name.LocalName)
            {
                case "Outline":
                    foreach (var group in e.Elements(ns + "OEChildren")) WriteElement(group, blocks, assets, depth);
                    return;
                case "OEChildren":
                    foreach (var child in e.Elements().Where(c => c.Name.LocalName == "OE" || c.Name.LocalName == "HTMLBlock"))
                        WriteElement(child, blocks, assets, depth);
                    return;
                case "OE":
                    string source = SourceOf(e);
                    if (source != null) blocks.Add(Fenced("mermaid", source));
                    else if (e.Elements(ns + "T").Any())
                        blocks.Add(Paragraph(e, depth) + (MetaValue(e, HardBreakAfter) == "1" ? "  \n" : ""));
                    foreach (var child in e.Elements().Where(c => c.Name != ns + "T" && c.Name != ns + "OEChildren" &&
                        c.Name != ns + "Meta" && c.Name != ns + "Tag" && c.Name != ns + "List" && c.Name != ns + "MediaIndex" &&
                        !(c.Name == ns + "Image" && source != null)))
                        WriteElement(child, blocks, assets, depth);
                    foreach (var group in e.Elements(ns + "OEChildren")) WriteElement(group, blocks, assets, depth + 1);
                    return;
                case "T": case "HTMLBlock":
                    blocks.Add(InlineMarkup.Export(e.Value)); return;
                case "Image":
                    string fromImage = e.Parent != null && e.Parent.Name == ns + "OE" ? SourceOf(e.Parent) : SourceOf(e);
                    if (fromImage != null) blocks.Add(Fenced("mermaid", fromImage));
                    else blocks.Add(ExportImage(e, assets));
                    return;
                case "Table":
                    blocks.Add(ExportTable(e, assets)); return;
                default:
                    blocks.Add("[OneNote " + e.Name.LocalName + ": " + ((string)e.Attribute("preferredName") ?? "available on the original page") + "]");
                    return;
            }
        }

        private static string Paragraph(XElement e, int depth)
        {
            var ns = e.Name.Namespace;
            string kind = MetaValue(e, BlockType) ?? "";
            bool heading = Regex.IsMatch(kind, "^h[1-6]$");
            // Prior versions applied bold to the entire imported heading. Ignore
            // its inherited weight while retaining the other native inline styles.
            bool legacyHeading = heading && Regex.IsMatch((string)e.Attribute("style") ?? "", @"font-weight:\s*(?:bold|700)", RegexOptions.IgnoreCase);
            string text = InlineMarkup.Export(String.Concat(e.Elements(ns + "T").Select(t => t.Value)), kind.StartsWith("code:"), legacyHeading);
            if (kind == "obsidian-paragraph" || (heading && (MetaValue(e, WikiTargets) != null || MetaValue(e, ObsidianTarget) != null)))
                text = RestoreObsidianParagraph(e, text);
            bool? task;
            text = ExportNoteTags(e, text, out task);
            var styles = e.Ancestors(ns + "Page").FirstOrDefault();
            if (kind.Length == 0 && styles != null && e.Attribute("quickStyleIndex") != null)
            {
                var style = styles.Elements(ns + "QuickStyleDef").FirstOrDefault(s => (string)s.Attribute("index") == (string)e.Attribute("quickStyleIndex"));
                if (style != null) kind = ((string)style.Attribute("name") ?? "").ToLowerInvariant();
            }
            if (Regex.IsMatch(kind, "^h[1-6]$")) return new string('#', kind[1] - '0') + " " + text;
            if (kind == "rule") return "---";
            if (kind.StartsWith("code:")) return Fenced(kind.Substring(5), text);
            string indent = new string(' ', depth * 2);
            if (task.HasValue) return indent + (task.Value ? "- [x] " : "- [ ] ") + text;
            int continuation;
            if (Int32.TryParse(MetaValue(e, "MoreMarkdown.ListContinuation"), out continuation) && continuation > 0 && continuation < 256)
            {
                string prefix = new string(' ', continuation);
                return prefix + text.Replace("\n", "\n" + prefix);
            }
            var list = e.Element(ns + "List");
            if (list == null) return text;
            var number = list.Element(ns + "Number");
            return indent + (number == null ? "- " : ((string)number.Attribute("restartNumberingAt") ??
                (string)number.Attribute("text") ?? "1").TrimEnd('.', ')') + ". ") + text;
        }

        private static string Fenced(string language, string body)
        {
            int longest = Regex.Matches(body, "`+").Cast<Match>().Select(m => m.Length).DefaultIfEmpty(0).Max();
            string fence = new string('`', Math.Max(3, longest + 1));
            return fence + language + "\n" + body + "\n" + fence;
        }

        private static string ExportTable(XElement table, string assets)
        {
            var ns = table.Name.Namespace;
            var rows = table.Elements(ns + "Row").Select(row => row.Elements(ns + "Cell").Select(cell =>
                ExportFragment(cell.Elements(ns + "OEChildren"), assets).Replace("|", @"\|").Replace("\r", "").Replace("\n", "<br>")).ToList()).ToList();
            if (rows.Count == 0) return "";
            int columns = rows.Max(r => r.Count);
            var output = new List<string>();
            foreach (var row in rows)
            {
                output.Add("| " + String.Join(" | ", row.Concat(Enumerable.Repeat("", columns - row.Count))) + " |");
                if (output.Count == 1) output.Add("| " + String.Join(" | ", Enumerable.Repeat("---", columns)) + " |");
            }
            return String.Join("\n", output);
        }

        private static string ExportImage(XElement image, string assets)
        {
            string alt = ((string)image.Attribute("alt") ?? "OneNote image").Replace("\\", "\\\\").Replace("]", "\\]");
            var data = image.Element(image.Name.Namespace + "Data");
            if (data == null) return "[" + alt + " (image data unavailable)]";
            byte[] bytes = Convert.FromBase64String(data.Value);
            string ext = ((string)image.Attribute("format") ?? "").ToLowerInvariant();
            if (ext == "auto" || ext.Length == 0)
            {
                if (bytes.Length >= 2 && bytes[0] == 0xff && bytes[1] == 0xd8) ext = "jpg";
                else if (bytes.Length >= 4 && bytes[0] == 137 && bytes[1] == 80) ext = "png";
                else if (bytes.Length >= 2 && bytes[0] == 66 && bytes[1] == 77) ext = "bmp";
                else if (bytes.Length >= 3 && bytes[0] == 71 && bytes[1] == 73 && bytes[2] == 70) ext = "gif";
            }
            if (!new[] { "png", "jpg", "jpeg", "gif", "bmp", "tif", "tiff", "emf", "wmf" }.Contains(ext)) ext = "bin";
            string url;
            if (String.IsNullOrEmpty(assets))
            {
                string mime = ext == "jpg" ? "jpeg" : ext == "tif" ? "tiff" : ext;
                url = "data:" + (ext == "bin" ? "application/octet-stream" : "image/" + mime) + ";base64," + Convert.ToBase64String(bytes);
            }
            else
            {
                string digest;
                using (var hash = SHA256.Create()) digest = BitConverter.ToString(hash.ComputeHash(bytes)).Replace("-", "").ToLowerInvariant();
                Directory.CreateDirectory(assets);
                string name = digest + "." + ext;
                string path = Path.Combine(assets, name);
                PublishAsset(path, bytes);
                url = Uri.EscapeDataString(new DirectoryInfo(assets).Name) + "/" + name;
            }
            return "![" + alt + "](" + url + ")";
        }

        private static void PublishAsset(string path, byte[] bytes)
        {
            if (!File.Exists(path))
            {
                string temp = Path.Combine(Path.GetDirectoryName(path), Path.GetRandomFileName());
                bool staged = false;
                try
                {
                    using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        staged = true;
                        stream.Write(bytes, 0, bytes.Length);
                    }
                    try { File.Move(temp, path); return; }
                    catch (IOException) { if (!File.Exists(path)) throw; }
                }
                finally { if (staged && File.Exists(temp)) File.Delete(temp); }
            }
            if (!File.ReadAllBytes(path).SequenceEqual(bytes))
                throw new IOException("An existing image asset differs from its content hash.");
        }
    }
}
