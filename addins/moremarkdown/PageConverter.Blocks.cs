using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace MoreMarkdown
{
    internal static partial class PageConverter
    {
        private const string TableAlignments = "MoreMarkdown.TableAlignments";
        private const string AutomaticCalloutTitle = "MoreMarkdown.CalloutAutomaticTitle";
        private static readonly Regex QuotePrefix = new Regex(@"^ {0,3}>[ \t]?");
        private static readonly Regex CalloutHeader = new Regex(@"^\[!([\w-]+)\]([+-]?)(?:[ \t]+(.*))?[ \t]*$");
        private static readonly Regex ColumnDelimiter = new Regex(@"^:?-+:?$");

        // Quoted Markdown is parsed recursively so its paragraphs can contain lists, tables or other callouts.
        [ThreadStatic] private static int quoteDepth;

        private static bool IsRichBlockStart(string[] lines, int i)
        {
            return QuotePrefix.IsMatch(lines[i]) || TableDelimiters(lines, i) != null;
        }

        private static bool TryRichBlock(string[] lines, ref int i, XNamespace ns, out XElement block)
        {
            block = null;
            if (QuotePrefix.IsMatch(lines[i]))
            {
                var quoted = new List<string>();
                int end = i;
                while (end < lines.Length)
                {
                    Match prefix = QuotePrefix.Match(lines[end]);
                    if (!prefix.Success) break;
                    quoted.Add(lines[end++].Substring(prefix.Length));
                }
                i = end - 1;
                block = ImportQuotation(ns, quoted);
                return true;
            }

            List<string> delimiters = TableDelimiters(lines, i);
            if (delimiters == null) return false;
            var rows = new List<List<string>> { TableFields(lines[i]) };
            i++; // skip the Markdown column delimiters
            while (i + 1 < lines.Length)
            {
                string next = lines[i + 1];
                if (next.IndexOf('|') < 0 || Heading.IsMatch(next) || Fence.IsMatch(next) || ListItem.IsMatch(next) || QuotePrefix.IsMatch(next)) break;
                rows.Add(TableFields(lines[++i]));
            }
            block = ImportMarkdownTable(ns, rows, delimiters);
            return true;
        }

        private static XElement ImportQuotation(XNamespace ns, List<string> lines)
        {
            Match header = CalloutHeader.Match(lines[0]);
            var content = header.Success ? lines.Skip(1) : lines;
            string body = String.Join("\n", content);
            List<XElement> paragraphs;
            if (quoteDepth >= 48) paragraphs = new List<XElement> { TextBlock(ns, CodeHtml(body)) };
            else
            {
                quoteDepth++;
                try { paragraphs = Parse(body, ns); }
                finally { quoteDepth--; }
            }

            if (header.Success)
            {
                string type = header.Groups[1].Value, fold = header.Groups[2].Value;
                string title = header.Groups[3].Value.TrimEnd();
                bool automatic = title.Length == 0;
                if (automatic) title = Char.ToUpperInvariant(type[0]) + type.Substring(1);
                string lower = type.ToLowerInvariant();
                bool question = lower == "question" || lower == "help" || lower == "faq";
                // Styles on the parent OE also apply to its child paragraphs in desktop OneNote.
                // A title-only accent keeps authored emphasis distinct when exporting the editable text.
                string color = question ? "#83569C" : "#4472A1";
                string titleMarkup = "<span style=\"font-family:'Segoe UI Semibold';font-size:12pt;color:" + color + "\">" +
                    InlineMarkup.Import(title) + "</span>";
                var heading = TextBlock(ns, titleMarkup, "callout:" + type + ":" + fold);
                if (automatic) heading.Element(ns + "T").AddBeforeSelf(Meta(ns, AutomaticCalloutTitle, title));
                if (fold == "-") heading.SetAttributeValue("collapsed", true);
                if (paragraphs.Count > 0) heading.Add(new XElement(ns + "OEChildren", paragraphs));
                if (question) MarkQuestionTag(heading);
                return heading;
            }

            // OneNote's single-cell table provides a visible inset and keeps all quoted text editable.
            if (paragraphs.Count == 0) paragraphs.Add(TextBlock(ns, ""));
            var cell = new XElement(ns + "Cell", new XAttribute("shadingColor", "#EDF2F5"), new XElement(ns + "OEChildren", paragraphs));
            var frame = new XElement(ns + "Table", new XAttribute("bordersVisible", false), new XElement(ns + "Row", cell));
            return new XElement(ns + "OE", Meta(ns, BlockType, "quotation"), frame);
        }

        private static List<string> TableDelimiters(string[] lines, int i)
        {
            if (i + 1 >= lines.Length || lines[i].IndexOf('|') < 0 || lines[i + 1].IndexOf('-') < 0
                || lines[i].StartsWith("    ", StringComparison.Ordinal) || lines[i].StartsWith("\t", StringComparison.Ordinal)) return null;
            var delimiters = TableFields(lines[i + 1]);
            if (delimiters.Count == 0 || !delimiters.All(s => ColumnDelimiter.IsMatch(s))) return null;
            return delimiters.Count == TableFields(lines[i]).Count ? delimiters : null;
        }

        private static List<string> TableFields(string line)
        {
            line = line.Trim();
            var fields = new List<string>();
            var field = new StringBuilder();
            int slashes = 0;
            bool lastWasSeparator = false;
            for (int index = line.StartsWith("|", StringComparison.Ordinal) ? 1 : 0; index < line.Length; index++)
            {
                char character = line[index];
                lastWasSeparator = character == '|' && slashes % 2 == 0;
                if (lastWasSeparator) { fields.Add(field.ToString().Trim()); field.Clear(); }
                else
                {
                    if (character == '|') field.Length--; // one backslash belongs to the table delimiter syntax
                    field.Append(character);
                }
                slashes = character == '\\' ? slashes + 1 : 0;
            }
            if (!lastWasSeparator) fields.Add(field.ToString().Trim());
            return fields;
        }

        private static XElement ImportMarkdownTable(XNamespace ns, List<List<string>> rows, List<string> delimiters)
        {
            var table = new XElement(ns + "Table", new XAttribute("bordersVisible", true), new XAttribute("hasHeaderRow", true));
            string[] alignments = delimiters.Select(s => s.EndsWith(":", StringComparison.Ordinal)
                ? (s.StartsWith(":", StringComparison.Ordinal) ? "center" : "right")
                : (s.StartsWith(":", StringComparison.Ordinal) ? "left" : "")).ToArray();
            var columns = new XElement(ns + "Columns");
            for (int col = 0; col < alignments.Length; col++)
            {
                int length = rows.Max(r => col < r.Count ? r[col].Length : 0);
                columns.Add(new XElement(ns + "Column", new XAttribute("index", col), new XAttribute("width", Math.Min(220, Math.Max(56, length * 5.7 + 14)))));
            }
            table.Add(columns);
            foreach (var row in rows)
            {
                var nativeRow = new XElement(ns + "Row");
                bool header = Object.ReferenceEquals(rows[0], row);
                for (int col = 0; col < alignments.Length; col++)
                {
                    var value = TextBlock(ns, InlineMarkup.Import(col < row.Count ? row[col] : ""));
                    if (alignments[col].Length > 0) value.SetAttributeValue("alignment", alignments[col]);
                    var cell = new XElement(ns + "Cell", new XElement(ns + "OEChildren", value));
                    if (header) cell.SetAttributeValue("shadingColor", "#DCE8F1");
                    nativeRow.Add(cell);
                }
                table.Add(nativeRow);
            }
            return new XElement(ns + "OE", Meta(ns, BlockType, "table"), Meta(ns, TableAlignments, String.Join(",", alignments)), table);
        }

        private static bool WriteRichBlock(XElement e, List<string> blocks, string assets, int depth)
        {
            if (e.Name.LocalName != "OE") return false;
            var ns = e.Name.Namespace;
            string kind = MetaValue(e, BlockType) ?? "";
            var table = e.Element(ns + "Table");
            if (kind == "table" && table != null)
            {
                string markdown = ExportTable(table, assets);
                var rows = markdown.Split('\n');
                if (rows.Length >= 2)
                {
                    string[] remembered = (MetaValue(e, TableAlignments) ?? "").Split(',');
                    var header = table.Elements(ns + "Row").First().Elements(ns + "Cell").ToArray();
                    var delimiters = TableFields(rows[1]);
                    for (int col = 0; col < Math.Min(header.Length, delimiters.Count); col++)
                    {
                        var text = header[col].Element(ns + "OEChildren").Elements(ns + "OE").FirstOrDefault();
                        string align = text == null ? null : (string)text.Attribute("alignment");
                        string original = col < remembered.Length ? remembered[col] : "";
                        if (align == "center") delimiters[col] = ":---:";
                        else if (align == "right") delimiters[col] = "---:";
                        else if (original.Length > 0) delimiters[col] = ":---";
                    }
                    rows[1] = "| " + String.Join(" | ", delimiters) + " |";
                }
                blocks.Add(String.Join("\n", rows));
                foreach (var children in e.Elements(ns + "OEChildren")) WriteElement(children, blocks, assets, depth + 1);
                return true;
            }
            if (kind == "quotation" && table != null)
            {
                var quoted = table.Elements(ns + "Row").SelectMany(r => r.Elements(ns + "Cell")).SelectMany(c => c.Elements(ns + "OEChildren"));
                blocks.Add(WithQuotePrefix(ExportFragment(quoted, assets)));
                foreach (var children in e.Elements(ns + "OEChildren")) WriteElement(children, blocks, assets, depth + 1);
                return true;
            }
            if (!kind.StartsWith("callout:", StringComparison.Ordinal)) return false;
            var parts = kind.Split(':');
            if (parts.Length != 3) return false;
            string title = InlineMarkup.Export(String.Concat(e.Elements(ns + "T").Select(t => t.Value)));
            string marker = "[!" + parts[1] + "]" + parts[2];
            if (title.Length > 0 && title != MetaValue(e, AutomaticCalloutTitle)) marker += " " + title;
            string body = ExportFragment(e.Elements(ns + "OEChildren"), assets);
            blocks.Add(WithQuotePrefix(body.Length == 0 ? marker : marker + "\n" + body));
            return true;
        }

        private static string WithQuotePrefix(string body)
        {
            return String.Join("\n", body.Split('\n').Select(line => line.Length == 0 ? ">" : "> " + line));
        }
    }
}
