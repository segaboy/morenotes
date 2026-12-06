using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace MoreMarkdown
{
    internal static partial class PageConverter
    {
        private const string PendingTag = "MoreMarkdown.PendingTag";
        private const string TagComment = "<!--moremarkdown-tags:";
        private static readonly Regex TaskBox = new Regex(@"^\[([ xX])\](?:[ \t]+|$)");
        private static readonly Regex TrailingNoteTag = new Regex(@"(?:^|[ \t]+)#onenote/([\p{L}\p{M}\p{Nd}_/-]+)[ \t]*\z", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly string[] TagStyle = { "name", "type", "symbol", "fontColor", "highlightColor" };
        private sealed class NewTagDefinition { }

        private static XElement DefaultTag(string slug)
        {
            string name;
            int symbol, type;
            switch (slug)
            {
                case "to-do": name = "To Do"; symbol = 3; type = 0; break;
                case "important": name = "Important"; symbol = 13; type = 1; break;
                case "question": name = "Question"; symbol = 15; type = 2; break;
                default:
                    name = CultureInfo.InvariantCulture.TextInfo.ToTitleCase(slug.Replace('-', ' ').Replace('_', ' '));
                    symbol = 22; type = 0; break;
            }
            return new XElement("tag", new XAttribute("name", name), new XAttribute("symbol", symbol), new XAttribute("type", type),
                new XAttribute("preferExisting", true));
        }

        private static string SlugForTag(string name)
        {
            string slug = Regex.Replace(name.ToLowerInvariant(), @"[^\p{L}\p{M}\p{Nd}_/-]+", "-").Trim('-', '/');
            return slug.Length == 0 ? "tag" : slug;
        }

        private static void QueueTag(XElement owner, XElement descriptor)
        {
            owner.AddFirst(Meta(owner.Name.Namespace, PendingTag, descriptor.ToString(SaveOptions.DisableFormatting)));
        }

        internal static void MarkQuestionTag(XElement owner) { QueueTag(owner, DefaultTag("question")); }

        private static bool HasPendingTask(XElement owner)
        {
            return owner.Elements(owner.Name.Namespace + "Meta").Where(m => (string)m.Attribute("name") == PendingTag)
                .Any(m => (string)XElement.Parse((string)m.Attribute("content")).Attribute("task") == "true");
        }

        // Only consume our own, well-formed envelope. Definition data is optional;
        // the visible checkbox and hashtags always determine which tags still apply.
        private static XElement ReadTagComment(ref string markdown)
        {
            if (!markdown.EndsWith("-->", StringComparison.Ordinal)) return null;
            int start = markdown.LastIndexOf(TagComment, StringComparison.Ordinal);
            if (start < 0 || (start > 0 && !Char.IsWhiteSpace(markdown[start - 1]))) return null;
            int dataStart = start + TagComment.Length;
            int length = markdown.Length - 3 - dataStart;
            if (length <= 0 || length > 262144) return null;
            try
            {
                byte[] data = Convert.FromBase64String(markdown.Substring(dataStart, length));
                var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
                using (var reader = XmlReader.Create(new MemoryStream(data, false), settings))
                {
                    var definitions = XElement.Load(reader);
                    if (definitions.Name != "tags" || !definitions.Elements().All(ValidDescriptor)) return null;
                    markdown = markdown.Substring(0, start).TrimEnd(' ', '\t');
                    return definitions;
                }
            }
            catch (FormatException) { return null; }
            catch (XmlException) { return null; }
        }

        private static bool ValidDescriptor(XElement tag)
        {
            int symbol, type;
            if (tag.Name != "tag" || tag.HasElements || String.IsNullOrWhiteSpace((string)tag.Attribute("name")) ||
                String.IsNullOrEmpty((string)tag.Attribute("slug")) || !Int32.TryParse((string)tag.Attribute("symbol"), out symbol) ||
                symbol < 0 || symbol > 65535 || !Int32.TryParse((string)tag.Attribute("type"), out type) || type < 0 || type > 99)
                return false;
            return new[] { "fontColor", "highlightColor" }.All(a => tag.Attribute(a) == null ||
                Regex.IsMatch((string)tag.Attribute(a), @"\A(?:#[0-9a-fA-F]{6}|automatic|none)\z"));
        }

        private static XElement TaggedTextBlock(XNamespace ns, string markdown, bool listItem)
        {
            XElement definitions = ReadTagComment(ref markdown);
            Match box = listItem ? TaskBox.Match(markdown) : Match.Empty;
            if (box.Success) markdown = markdown.Substring(box.Length);
            var tags = new List<XElement>();
            Match match;
            while ((match = TrailingNoteTag.Match(markdown)).Success)
            {
                string slug = match.Groups[1].Value.ToLowerInvariant();
                XElement saved = definitions == null ? null : definitions.Elements("tag").FirstOrDefault(t =>
                    String.Equals((string)t.Attribute("slug"), slug, StringComparison.OrdinalIgnoreCase));
                tags.Add(saved == null ? DefaultTag(slug) : new XElement(saved));
                markdown = markdown.Substring(0, match.Index);
            }
            var node = ObsidianParagraph(ns, markdown);
            if (box.Success)
            {
                XElement original = definitions == null ? null : definitions.Elements("tag").FirstOrDefault(t => (string)t.Attribute("slug") == "@task");
                var checkbox = tags.FirstOrDefault(t => (string)t.Attribute("primary") == "true");
                if (checkbox == null)
                {
                    checkbox = original == null ? DefaultTag("to-do") : new XElement(original);
                    tags.Add(checkbox);
                }
                checkbox.SetAttributeValue("completed", box.Groups[1].Value != " ");
                checkbox.SetAttributeValue("task", true);
            }
            // Tags were taken off the end of the line, and QueueTag prepends.
            foreach (var tag in tags) QueueTag(node, tag);
            return node;
        }

        private static string StyleValue(XElement tag, string field)
        {
            return (string)tag.Attribute(field) ?? (field == "fontColor" ? "automatic" : field == "highlightColor" ? "none" : "");
        }

        private static bool SameTag(XElement a, XElement b)
        {
            return TagStyle.All(field => String.Equals(StyleValue(a, field), StyleValue(b, field),
                field == "name" ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase));
        }

        internal static void BindNoteTags(XElement page, IEnumerable<XElement> blocks)
        {
            var ns = page.Name.Namespace;
            foreach (var node in blocks.SelectMany(e => e.DescendantsAndSelf(ns + "OE")))
            {
                var pending = node.Elements(ns + "Meta").Where(m => (string)m.Attribute("name") == PendingTag).ToList();
                foreach (var marker in pending)
                {
                    var tag = XElement.Parse((string)marker.Attribute("content"));
                    var definitions = page.Elements(ns + "TagDef");
                    var definition = definitions.FirstOrDefault(d => SameTag(d, tag));
                    if (definition == null && (string)tag.Attribute("preferExisting") == "true")
                        definition = definitions.FirstOrDefault(d => String.Equals((string)d.Attribute("name"), (string)tag.Attribute("name"),
                            StringComparison.OrdinalIgnoreCase) && (tag.Attribute("task") == null || (string)d.Attribute("symbol") == "3"));
                    if (definition == null)
                    {
                        var used = new HashSet<string>(definitions.Attributes("index").Select(a => a.Value));
                        int index = 0;
                        while (used.Contains(index.ToString(CultureInfo.InvariantCulture))) index++;
                        definition = new XElement(ns + "TagDef", new XAttribute("index", index),
                            TagStyle.Where(field => tag.Attribute(field) != null).Select(field => new XAttribute(field, (string)tag.Attribute(field))));
                        definition.AddAnnotation(new NewTagDefinition());
                        page.AddFirst(definition);
                    }
                    string id = (string)definition.Attribute("index");
                    if (!node.Elements(ns + "Tag").Any(t => (string)t.Attribute("index") == id))
                    {
                        var applied = new XElement(ns + "Tag", new XAttribute("index", id));
                        foreach (var field in new[] { "completed", "disabled" })
                            if ((string)tag.Attribute(field) == "true" || (string)tag.Attribute(field) == "false")
                                applied.SetAttributeValue(field, (string)tag.Attribute(field));
                        var first = node.Elements().First(e => e.Name != ns + "MediaIndex" && e.Name != ns + "Tag");
                        first.AddBeforeSelf(applied);
                    }
                    marker.Remove();
                }
            }
        }

        internal static IEnumerable<XElement> ReferencedTagDefinitions(XElement outline)
        {
            var ns = outline.Name.Namespace;
            var page = outline.Ancestors(ns + "Page").FirstOrDefault();
            if (page == null) return Enumerable.Empty<XElement>();
            var indices = new HashSet<string>(outline.Descendants(ns + "Tag").Attributes("index").Select(a => a.Value));
            return page.Elements(ns + "TagDef").Where(d => indices.Contains((string)d.Attribute("index")));
        }

        internal static bool TagDefinitionsUnchanged(XElement outline, XElement fresh)
        {
            foreach (var expected in ReferencedTagDefinitions(outline))
            {
                string id = (string)expected.Attribute("index");
                var actual = fresh.Elements(expected.Name).FirstOrDefault(d => (string)d.Attribute("index") == id);
                if (actual == null ? expected.Annotation<NewTagDefinition>() == null : !SameTag(actual, expected)) return false;
            }
            return true;
        }

        private static string ExportNoteTags(XElement node, string text, out bool? task)
        {
            task = null;
            var ns = node.Name.Namespace;
            var page = node.Ancestors(ns + "Page").FirstOrDefault();
            if (page == null) return text;
            var names = new List<string>();
            var descriptors = new XElement("tags");
            var applied = (from instance in node.Elements(ns + "Tag")
                join definition in page.Elements(ns + "TagDef") on (string)instance.Attribute("index") equals (string)definition.Attribute("index")
                select new { Instance = instance, Definition = definition }).ToList();
            // Prefer the standard To Do if several tags have checkbox icons. For
            // a custom checkbox the hashtag carries its name while [x] tracks it.
            var primary = applied.Where(t => (string)t.Definition.Attribute("symbol") == "3")
                .OrderByDescending(t => String.Equals((string)t.Definition.Attribute("name"), "To Do", StringComparison.OrdinalIgnoreCase)).FirstOrDefault();
            foreach (var entry in applied)
            {
                var instance = entry.Instance;
                var definition = entry.Definition;
                string name = (string)definition.Attribute("name") ?? "";
                bool isPrimary = entry == primary;
                bool standardTask = isPrimary && String.Equals(name, "To Do", StringComparison.OrdinalIgnoreCase);
                bool disabled = (bool?)instance.Attribute("disabled") ?? false;
                if (isPrimary)
                {
                    task = (bool?)instance.Attribute("completed") ?? false;
                    if (standardTask && SameTag(DefaultTag("to-do"), definition) && !disabled) continue;
                }
                string slug = standardTask ? "@task" : SlugForTag(name);
                if (!standardTask)
                {
                    string baseSlug = slug;
                    for (int suffix = 2; names.Contains(slug); suffix++)
                        slug = baseSlug + "-" + suffix.ToString(CultureInfo.InvariantCulture);
                    names.Add(slug);
                }
                if ((slug == "important" || slug == "question") && SameTag(DefaultTag(slug), definition)
                    && !disabled) continue;
                var saved = new XElement("tag", new XAttribute("slug", slug),
                    TagStyle.Where(a => definition.Attribute(a) != null).Select(a => new XAttribute(a, (string)definition.Attribute(a))));
                if (isPrimary && !standardTask) saved.SetAttributeValue("primary", true);
                foreach (var field in new[] { "completed", "disabled" })
                    if (instance.Attribute(field) != null) saved.SetAttributeValue(field, (bool)instance.Attribute(field));
                descriptors.Add(saved);
            }
            if (names.Count > 0) text += (text.Length == 0 ? "" : " ") + String.Join(" ", names.Select(n => "#onenote/" + n));
            if (descriptors.HasElements)
                text += " " + TagComment + Convert.ToBase64String(Encoding.UTF8.GetBytes(descriptors.ToString(SaveOptions.DisableFormatting))) + "-->";
            return text;
        }
    }
}
