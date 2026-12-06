using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;
using One = Microsoft.Office.Interop.OneNote;

namespace MoreMarkdown
{
    internal static class Commands
    {
        internal static void Run(string action, One.Application application, IntPtr invokingFrame, bool fromPageTab,
            uint clipboardSequence, Action verifyInvocation, Action<string> stage = null, Action verifyConnected = null,
            Action<string> completionNotice = null)
        {
            Action<string> report = action == "Paste" && stage != null ? stage : delegate { };
            report("selecting-page");
            if (application == null || invokingFrame == IntPtr.Zero)
                throw new InvalidOperationException("OneNote did not identify the command window.");
            One.Windows windows = null;
            One.Window current = null;
            try
            {
                windows = application.Windows;
                current = windows.CurrentWindow;
                if (current == null || Frame(current.WindowHandle) != invokingFrame)
                    throw new InvalidOperationException("Activate the OneNote window containing the page and try again.");
                string id = current.CurrentPageId;
                if (action == "Export" && fromPageTab)
                    id = SelectedPageId(application, current.CurrentSectionId);
                if (String.IsNullOrEmpty(id))
                    throw new InvalidOperationException("Select one OneNote page first.");
                var dialogOwner = new WindowHandle(invokingFrame);
                if (action == "Export")
                {
                    var exportPage = ReadPage(application, id, One.PageInfo.piBinaryData);
                    verifyInvocation();
                    ExportDialog(exportPage, dialogOwner, verifyConnected);
                    return;
                }
                report("checking-window");
                CheckEditor(windows, invokingFrame, id);
                report("reading-revision");
                string modified = action == "Copy" ? null : PageRevision(application, id);
                report("reading-selection");
                var page = ReadPage(application, id, One.PageInfo.piBinaryDataSelection);
                verifyInvocation();
                if (action == "Copy")
                {
                    string text = CopySelection(page);
                    verifyInvocation();
                    Clipboard.SetDataObject(new DataObject(DataFormats.UnicodeText, text), true, 8, 50);
                    return;
                }
                string selection = SelectionStamp(page);
                var selected = TopSelections(page).FirstOrDefault();
                var target = selected == null ? null : selected.AncestorsAndSelf(page.Name.Namespace + "Outline").FirstOrDefault();
                var originalOutline = target == null ? null : new XElement(target);
                XElement outline;
                ParagraphReadback readback = null;
                if (action == "Paste")
                {
                    report("reading-clipboard");
                    string text = ClipboardInput.Read(clipboardSequence);
                    report("converting");
                    outline = PasteSelection(page, text, report, item => readback = item, placeCaret: true);
                }
                else if (action == "EditMermaid")
                {
                    var diagram = SelectedDiagram(page);
                    string diagramId = PageConverter.DiagramId(diagram);
                    string source = PageConverter.ReadDiagrams(page)[diagramId];
                    string edited = EditSource(source, dialogOwner);
                    if (edited == null || edited == source) return;
                    outline = diagram.Ancestors(page.Name.Namespace + "Outline").First();
                    if (!PageConverter.TryEditDiagram(page, diagramId, edited))
                        throw new InvalidOperationException("The diagram could not be updated.");
                }
                else throw new ArgumentException("Unknown MoreMarkdown command.", "action");

                // Rendering and the source editor may take time. A moved caret does not change lastModifiedTime.
                report("checking-target");
                CommitOutline(application, id, modified, outline, originalOutline, delegate(XElement fresh)
                {
                    CheckEditor(windows, invokingFrame, id);
                    if (selection != SelectionStamp(fresh))
                        throw new InvalidOperationException("The selection moved. Select the destination and try again.");
                    if (action == "Paste") verifyInvocation();
                    else if (verifyConnected != null) verifyConnected();
                    report("writing-page");
                }, placeCaret: action == "Paste");
                report("write-returned");
                if (readback != null)
                {
                    report("checking-write");
                    // Verification is read-only. A failure to read cannot undo or retry the write.
                    readback.Report(delegate { return ReadPage(application, id, One.PageInfo.piBasic); }, report, completionNotice);
                }
            }
            finally
            {
                Release(current);
                Release(windows);
            }
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
        }

        private sealed class WindowHandle : IWin32Window
        {
            public IntPtr Handle { get; private set; }
            internal WindowHandle(IntPtr value) { Handle = value; }
        }

        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr handle, uint flag);
        private static IntPtr Frame(ulong handle)
        {
            var window = new IntPtr(unchecked((long)handle));
            return window == IntPtr.Zero ? IntPtr.Zero : GetAncestor(window, 2); // GA_ROOT
        }

        private static void CheckEditor(One.Windows windows, IntPtr frame, string id)
        {
            One.Window current = null;
            try
            {
                current = windows.CurrentWindow;
                if (current == null || Frame(current.WindowHandle) != frame || current.CurrentPageId != id)
                    throw new InvalidOperationException("The active OneNote page changed. Try the command again.");
                uint count = windows.Count; // OneNote's Windows collection is zero-based.
                for (uint i = 0; i < count; i++)
                {
                    One.Window other = windows[i];
                    try
                    {
                        if (Frame(other.WindowHandle) != frame && other.CurrentPageId == id)
                            throw new InvalidOperationException("This page is open in two OneNote windows. Close the second view so OneNote can identify the selection.");
                    }
                    finally { Release(other); }
                }
            }
            finally { Release(current); }
        }

        private static string SelectedPageId(One.Application application, string sectionId)
        {
            if (String.IsNullOrEmpty(sectionId)) return null;
            string xml;
            application.GetHierarchy(sectionId, One.HierarchyScope.hsPages, out xml, One.XMLSchema.xs2013);
            var section = XElement.Parse(xml);
            var pages = section.Elements(section.Name.Namespace + "Page");
            var selected = pages.Where(p => (string)p.Attribute("selected") == "all").ToArray();
            if (selected.Length == 0)
                selected = pages.Where(p => (string)p.Attribute("selected") == "partial").ToArray();
            if (selected.Length != 1)
                throw new InvalidOperationException("OneNote did not identify one page tab. Open the page and choose Export current page on the ribbon.");
            return (string)selected[0].Attribute("ID");
        }

        private static XElement ReadPage(One.Application app, string id, One.PageInfo info)
        {
            string xml;
            app.GetPageContent(id, out xml, info, One.XMLSchema.xs2013);
            var page = XElement.Parse(xml, LoadOptions.PreserveWhitespace);
            if (page.Name.LocalName != "Page" || (string)page.Attribute("ID") != id)
                throw new InvalidOperationException("OneNote returned a different page.");
            return page;
        }

        internal static string PageRevision(One.Application app, string id)
        {
            // Start with the hierarchy revision. Some desktop builds report a different
            // page-content timestamp when reading the editor.
            string xml;
            app.GetHierarchy(id, One.HierarchyScope.hsSelf, out xml, One.XMLSchema.xs2013);
            var page = XElement.Parse(xml).DescendantsAndSelf().FirstOrDefault(e =>
                e.Name.LocalName == "Page" && (string)e.Attribute("ID") == id);
            string revision = page == null ? null : (string)page.Attribute("lastModifiedTime");
            if (String.IsNullOrEmpty(revision))
                throw new InvalidOperationException("OneNote did not supply the page revision needed for a safe edit.");
            return revision;
        }

        internal static void CommitOutline(One.Application app, string id, string modified, XElement outline,
            XElement originalOutline, Action<XElement> verifyTarget, bool placeCaret = false)
        {
            string outlineId = outline == null ? null : (string)outline.Attribute("objectID");
            if (String.IsNullOrEmpty(outlineId) || originalOutline == null || (string)originalOutline.Attribute("objectID") != outlineId)
                throw new InvalidOperationException("OneNote did not identify the destination outline.");
            var changes = new XElement(outline.Name.Namespace + "Page", new XAttribute("ID", id),
                PageConverter.ReferencedTagDefinitions(outline), new XElement(outline));
            if (!placeCaret) changes.DescendantsAndSelf().Attributes("selected").Remove();
            string xml = changes.ToString(SaveOptions.DisableFormatting);
            Func<string> checkTarget = delegate
            {
                // UpdatePageContent replaces the named outline, including its unselected paragraphs.
                var fresh = ReadPage(app, id, One.PageInfo.piBinaryDataSelection);
                var current = fresh.Elements(outline.Name).SingleOrDefault(e => (string)e.Attribute("objectID") == outlineId);
                if (!XNode.DeepEquals(originalOutline, current))
                    throw new InvalidOperationException("The destination outline changed. Select the destination and try again.");
                if (!PageConverter.TagDefinitionsUnchanged(outline, fresh))
                    throw new InvalidOperationException("Tags on the destination page changed. Select the destination and paste again.");
                verifyTarget(fresh);
                return (string)fresh.Attribute("lastModifiedTime");
            };
            checkTarget();
            WriteOutline(modified, expected => app.UpdatePageContent(xml, expected, One.XMLSchema.xs2013, false), checkTarget);
        }

        internal static void WriteOutline(string initialRevision, Action<DateTime> write, Func<string> refreshRevision)
        {
            const int conflict = unchecked((int)0x80042010);
            string revision = initialRevision;
            for (int attempt = 0; ; attempt++)
            {
                if (String.IsNullOrEmpty(revision))
                    throw new InvalidOperationException("OneNote did not supply the edit timestamp for this page.");
                var expected = XmlConvert.ToDateTime(revision, XmlDateTimeSerializationMode.Utc);
                if (expected.ToOADate() == 0)
                    throw new InvalidOperationException("OneNote returned an empty edit timestamp for this page.");
                try { write(expected); return; }
                catch (COMException error)
                {
                    if (error.ErrorCode != conflict) throw;
                    if (attempt > 0)
                        throw new COMException("OneNote still reports a conflicting page revision. The edit was not applied. Reselect the destination and try again.", conflict);
                }
                // Only this HRESULT guarantees that OneNote rejected the write. Re-read the
                // original destination and use the revision supplied with that same snapshot.
                revision = refreshRevision();
            }
        }

        private static bool All(XElement item) { return (string)item.Attribute("selected") == "all"; }
        private static bool Marked(XElement item)
        {
            string mark = (string)item.Attribute("selected");
            return mark == "all" || mark == "partial";
        }

        private static IEnumerable<XElement> TopSelections(XElement page)
        {
            return page.Descendants().Where(x => All(x) && !x.Ancestors().Any(All));
        }

        private static string SelectionStamp(XElement page)
        {
            var one = page.Name.Namespace;
            var stamp = new StringBuilder();
            foreach (var node in page.Descendants().Where(x => Marked(x) && !x.Elements().Any(Marked)))
            {
                foreach (var part in node.AncestorsAndSelf().Reverse())
                    stamp.Append('/').Append(part.Name.LocalName).Append('[').Append(part.ElementsBeforeSelf(part.Name).Count()).Append(']');
                if (node.Name == one + "T")
                {
                    // Every caret in the middle of a word has the same empty selected run. Include its offset.
                    stamp.Append('@').Append(node.ElementsBeforeSelf(one + "T").Sum(t => (long)t.Value.Length));
                    stamp.Append(':').Append(node.Value.Length);
                }
                stamp.Append(';');
            }
            return stamp.ToString();
        }

        internal static XElement PasteSelection(XElement page, string markdown, Action<string> stage = null,
            Action<ParagraphReadback> track = null, bool placeCaret = false)
        {
            XNamespace one = page.Name.Namespace;
            var selected = TopSelections(page).ToList();
            if (selected.Count == 0)
            {
                if (stage != null) stage("no-selection");
                throw new InvalidOperationException("OneNote did not return a text caret or a selected range. Click inside a line in the page body, then paste again.");
            }
            var runs = new List<XElement>();
            foreach (var span in selected)
            {
                if (span.Name == one + "T") runs.Add(span);
                else if (span.Name == one + "OE" && span.Elements().All(e => e.Name == one + "T"))
                    runs.AddRange(span.Elements(one + "T"));
                else throw new InvalidOperationException("Put the caret in a paragraph, or select text within one paragraph, before pasting.");
            }
            if (runs.Count == 0 || runs.Select(r => r.Parent).Distinct().Count() != 1)
                throw new InvalidOperationException("Put the caret in one paragraph of the page body before pasting.");
            var paragraph = runs[0].Parent;
            var outline = paragraph.Ancestors(one + "Outline").FirstOrDefault();
            if (outline == null || paragraph.Name != one + "OE")
                throw new InvalidOperationException("Paste into the page body.");
            var before = runs[0].ElementsBeforeSelf(one + "T").ToList();
            var after = runs[runs.Count - 1].ElementsAfterSelf(one + "T").ToList();
            if (before.Count + runs.Count + after.Count != paragraph.Elements(one + "T").Count())
                throw new InvalidOperationException("The selected runs are not contiguous.");
            if (runs.Count == 1 && Regex.IsMatch(runs[0].Value, @"<a\b|<math\b|<!--\[if\s+mathML", RegexOptions.IgnoreCase))
                throw new InvalidOperationException("OneNote reports the same selection for a caret inside an equation or hyperlink and for the whole object. Move the caret immediately outside it before pasting.");
            var incoming = PageConverter.Parse(markdown, one);
            if (incoming.Count == 0) throw new InvalidOperationException("There is no Markdown content to paste.");
            PageConverter.BindNoteTags(page, incoming);
            bool inline = incoming.Count == 1 && InlineParagraph(incoming[0]);
            if (!inline && paragraph.Elements().Any(e => e.Name != one + "T"))
                throw new InvalidOperationException("Paste blocks in a body paragraph outside a list, tag, or nested outline.");
            XElement caret = null;
            if (placeCaret)
            {
                outline.DescendantsAndSelf().Attributes("selected").Remove();
                caret = new XElement(one + "T", new XAttribute("selected", "all"), new XCData(""));
            }
            if (inline)
            {
                string paragraphId = (string)paragraph.Attribute("objectID");
                bool verify = track != null && !String.IsNullOrEmpty(paragraphId) &&
                    paragraph.Elements().All(e => e.Name == one + "T");
                string original = verify ? ParagraphReadback.Project(paragraph) : null;
                runs[0].AddBeforeSelf(incoming[0].Elements(one + "T").Select(t => new XElement(t)));
                runs[0].AddBeforeSelf(caret);
                foreach (var run in runs) run.Remove();
                if (verify) track(new ParagraphReadback(paragraphId, original, ParagraphReadback.Project(paragraph)));
                return outline;
            }

            // Keep the surrounding text in its existing formatting. Only a plain Markdown paragraph can
            // join the text at either edge; headings, display math and diagrams retain their own blocks.
            var replacements = new List<XElement>();
            var left = Slice(paragraph, before);
            var right = Slice(paragraph, after);
            if (left != null)
            {
                if (InlineParagraph(incoming[0]))
                {
                    left.Add(incoming[0].Elements(one + "T"));
                    incoming.RemoveAt(0);
                }
                replacements.Add(left);
            }
            if (right != null && incoming.Count > 0 && InlineParagraph(incoming[incoming.Count - 1]))
            {
                right.AddFirst(caret);
                right.AddFirst(incoming[incoming.Count - 1].Elements(one + "T"));
                incoming.RemoveAt(incoming.Count - 1);
            }
            else if (caret != null)
            {
                var last = incoming.Last().DescendantsAndSelf(one + "OE").Last();
                var lastText = last.Elements(one + "T").LastOrDefault();
                bool insideTable = last.Ancestors(one + "Table").Any();
                bool hidden = last.Ancestors(one + "OE").Any(e => (bool?)e.Attribute("collapsed") == true);
                if (lastText != null && !insideTable && !hidden) lastText.AddAfterSelf(caret);
                else
                {
                    // Continue in the page body after pictures, tables and folded outline contents.
                    if (right == null) right = new XElement(one + "OE");
                    right.AddFirst(caret);
                }
            }
            replacements.AddRange(incoming);
            if (right != null) replacements.Add(right);
            if (replacements.Count == 0) throw new InvalidOperationException("No replacement paragraphs were produced.");
            var originalId = paragraph.Attribute("objectID");
            if (originalId != null) replacements[0].SetAttributeValue("objectID", originalId.Value);
            paragraph.ReplaceWith(replacements);
            return outline;
        }

        private static XElement Slice(XElement paragraph, List<XElement> runs)
        {
            if (runs.Count == 0 || runs.All(t => t.Value.Length == 0)) return null;
            return new XElement(paragraph.Name, paragraph.Attributes().Where(a => a.Name == "style" ||
                a.Name == "alignment" || a.Name == "quickStyleIndex" || a.Name == "lang" || a.Name == "RTL"),
                runs.Select(t => new XElement(t)));
        }

        private static bool InlineParagraph(XElement oe)
        {
            var t = oe.Name.Namespace + "T";
            if (oe.HasAttributes || !oe.Elements().Any() || oe.Elements().Any(e => e.Name != t)) return false;
            return !oe.Elements(t).Any(e => Regex.IsMatch(e.Value, @"<math\b[^>]*\bdisplay\s*=\s*['""]block['""]", RegexOptions.IgnoreCase));
        }

        internal sealed class ParagraphReadback
        {
            private readonly string id, original, intended;
            private static readonly Regex NativeMath = new Regex(@"<!--\s*\[if\s+mathML\]>[\s\S]*?<!\[endif\]\s*-->",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            private static readonly Regex UnknownTag = new Regex(
                @"<(?!/?(?:span|font|u|b|strong|i|em|code|s|del|strike|sup|sub|a|br)(?=[\s/>]))",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

            internal ParagraphReadback(string id, string original, string intended)
            {
                this.id = id; this.original = original; this.intended = intended;
            }

            internal void Report(Func<XElement> readPage, Action<string> stage, Action<string> notify)
            {
                string result = Check(readPage);
                stage(result);
                if (result == "paragraph-unchanged" && notify != null)
                    notify("OneNote returned the original paragraph after the paste. MoreMarkdown did not repeat the command.");
            }

            internal string Check(Func<XElement> readPage)
            {
                try
                {
                    if (original == null || intended == null || original == intended) return "readback-inconclusive";
                    var page = readPage();
                    var matches = page.Descendants(page.Name.Namespace + "OE").Where(e => (string)e.Attribute("objectID") == id).Take(2).ToArray();
                    if (matches.Length != 1) return "readback-inconclusive";
                    string actual = Project(matches[0]);
                    if (actual == intended) return "paragraph-confirmed";
                    if (actual == original) return "paragraph-unchanged";
                }
                catch (Exception) { /* The write already returned. Only its verification was unavailable. */ }
                return "readback-inconclusive";
            }

            internal static string Project(XElement paragraph)
            {
                try
                {
                    var t = paragraph.Name.Namespace + "T";
                    if (!paragraph.Elements(t).Any() || paragraph.Elements().Any(e => e.Name != t)) return null;
                    string markup = String.Concat(paragraph.Elements(t).Select(e => e.Value));
                    var result = new StringBuilder();
                    int position = 0;
                    // Separate text from native equations before conversion. Literal "$x^2$"
                    // and a native superscript must produce different verification results.
                    foreach (Match math in NativeMath.Matches(markup))
                    {
                        if (!AppendText(result, markup.Substring(position, math.Index - position))) return null;
                        string value = InlineMarkup.Export(math.Value, true);
                        if (!value.StartsWith("$", StringComparison.Ordinal)) return null;
                        result.Append('M').Append(value.Length).Append(':').Append(value);
                        position = math.Index + math.Length;
                    }
                    return AppendText(result, markup.Substring(position)) ? result.ToString() : null;
                }
                catch (Exception) { return null; } // Optional diagnostic cannot invalidate a paste.
            }

            private static bool AppendText(StringBuilder result, string markup)
            {
                if (UnknownTag.IsMatch(markup)) return false;
                string value = InlineMarkup.Export(markup, true);
                if (value.Length != 0) result.Append('T').Append(value.Length).Append(':').Append(value);
                return true;
            }
        }

        private static XElement SelectedCode(XElement block)
        {
            if (All(block)) return block;

            // Keep the block's language and physical lines for the normal Markdown exporter.
            // OneNote can mark a whole cell or split a single paragraph into selected and unselected T runs.
            var slice = new XElement(block);
            var one = block.Name.Namespace;
            bool selectedBody = false;
            foreach (var line in slice.DescendantsAndSelf(one + "OE").Where(e => e.Element(one + "Table") == null).ToList())
            {
                if (!line.AncestorsAndSelf().Any(All))
                {
                    line.Elements(one + "T").Where(run => !All(run) || run.Value.Length == 0).Remove();
                    if (line.Element(one + "T") == null)
                    {
                        if (line == slice) return null;
                        line.Remove();
                        continue;
                    }
                }
                if (!PageConverter.IsCodeLabel(line)) selectedBody = true;
            }
            return selectedBody ? slice : null;
        }

        internal static string CopySelection(XElement page)
        {
            var one = page.Name.Namespace;
            var fragments = new List<XElement>();
            var copiedCode = new HashSet<XElement>();
            XElement previousText = null, grouped = null;
            foreach (var selected in TopSelections(page))
            {
                var code = selected.AncestorsAndSelf(one + "OE").FirstOrDefault(PageConverter.IsCodeBlock);
                if (code != null)
                {
                    if (copiedCode.Add(code))
                    {
                        var slice = SelectedCode(code);
                        if (slice != null) fragments.Add(slice);
                    }
                    previousText = null;
                    continue;
                }
                if (selected.Name == one + "T")
                {
                    if (selected.Value.Length == 0) continue;
                    var oe = selected.Parent;
                    if (previousText != oe)
                    {
                        grouped = new XElement(one + "OE");
                        var siblings = oe.Elements(one + "T");
                        if (siblings.All(All))
                        {
                            grouped.Add(oe.Attributes());
                            grouped.Add(oe.Elements().Where(e => e.Name == one + "List" || e.Name == one + "Meta" || e.Name == one + "Tag"));
                        }
                        fragments.Add(grouped);
                    }
                    grouped.Add(new XElement(selected));
                    previousText = oe;
                    continue;
                }
                previousText = null;
                if (selected.Name == one + "OE") fragments.Add(selected);
                else if (selected.Name == one + "Outline" || selected.Name == one + "OEChildren")
                    fragments.AddRange(selected.Descendants(one + "OE").Where(e => !e.Ancestors().TakeWhile(a => a != selected).Any(a => a.Name == one + "OE")));
                else if (selected.Name == one + "Image" || selected.Name == one + "Table")
                {
                    var oe = selected.Parent;
                    fragments.Add(oe != null && oe.Name == one + "OE" ? oe : selected);
                }
                else throw new InvalidOperationException("This selection cannot be copied as Markdown.");
            }
            if (fragments.Count == 0)
                throw new InvalidOperationException("Select text, an equation, or a MoreMarkdown diagram first.");
            // Native heading and tag indices resolve against definitions on the source page.
            var selection = new XElement(one + "OEChildren", fragments.Select(e => new XElement(e)));
            new XElement(one + "Page", page.Elements().Where(e => e.Name == one + "QuickStyleDef" || e.Name == one + "TagDef"), selection);
            string result = PageConverter.ExportFragment(selection.Elements()).TrimEnd('\r', '\n');
            if (result.Length == 0) throw new InvalidOperationException("The selected content has no Markdown representation.");
            return result;
        }

        private static XElement SelectedDiagram(XElement page)
        {
            var selected = TopSelections(page).ToList();
            // Some OneNote builds mark the owning OE rather than the image.
            var one = page.Name.Namespace;
            var ids = selected.Select(PageConverter.DiagramId).Distinct().ToList();
            if (ids.Count != 1 || String.IsNullOrEmpty(ids[0]))
                throw new InvalidOperationException("Select one diagram inserted by MoreMarkdown.");
            var matches = page.Descendants(one + "OE").Where(e => e.Element(one + "Image") != null && PageConverter.DiagramId(e) == ids[0]).ToList();
            if (matches.Count != 1) throw new InvalidOperationException("OneNote could not identify a unique source for this diagram.");
            return matches[0];
        }

        private static string EditSource(string source, IWin32Window owner)
        {
            using (var dialog = new Form { Text = "Edit Mermaid source", Width = 640, Height = 450,
                ShowInTaskbar = true })
            using (var editor = new TextBox { Multiline = true, AcceptsReturn = true, AcceptsTab = true,
                ScrollBars = ScrollBars.Both, WordWrap = false, Dock = DockStyle.Fill, Text = Regex.Replace(source, "\r\n|\r|\n", Environment.NewLine) })
            using (var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft })
            using (var save = new Button { Text = "Update" })
            using (var cancel = new Button { Text = "Cancel" })
            using (var loop = new ApplicationContext(dialog))
            {
                string result = null;
                save.Click += delegate { result = editor.Text.Replace("\r\n", "\n"); dialog.Close(); };
                cancel.Click += delegate { dialog.Close(); };
                buttons.Controls.Add(cancel);
                buttons.Controls.Add(save);
                dialog.Controls.Add(editor);
                dialog.Controls.Add(buttons);
                dialog.CancelButton = cancel;
                ShowEditorWindow(dialog, owner);
                editor.Focus();
                // Pump this worker's window without disabling the OneNote editor.
                Application.Run(loop);
                return result;
            }
        }

        private static void ShowEditorWindow(Form dialog, IWin32Window owner)
        {
            var area = Screen.FromHandle(owner.Handle).WorkingArea;
            dialog.StartPosition = FormStartPosition.Manual;
            dialog.Location = new System.Drawing.Point(area.Left + Math.Max(0, (area.Width - dialog.Width) / 2),
                area.Top + Math.Max(0, (area.Height - dialog.Height) / 2));
            dialog.Show(owner);
            dialog.Activate();
        }

        private static void ExportDialog(XElement page, IWin32Window owner, Action verifyConnected)
        {
            string title = (string)page.Attribute("name") ?? "Page";
            foreach (char c in Path.GetInvalidFileNameChars()) title = title.Replace(c, '_');
            using (var window = new Form { Text = "Export page as Markdown", Width = 420, Height = 115,
                ShowInTaskbar = true, MaximizeBox = false, FormBorderStyle = FormBorderStyle.FixedDialog })
            using (var caption = new Label { Text = title, Dock = DockStyle.Fill, AutoEllipsis = true,
                Padding = new Padding(14, 12, 14, 0) })
            using (var save = new SaveFileDialog { Filter = "Markdown (*.md)|*.md", DefaultExt = "md",
                FileName = title.Trim().TrimEnd('.') + ".md", OverwritePrompt = true, Title = "Export OneNote page as Markdown" })
            {
                window.Controls.Add(caption);
                ShowEditorWindow(window, owner);
                window.Refresh();
                // The standard file dialog is modal to our own window only.
                if (save.ShowDialog(window) == DialogResult.OK)
                {
                    if (verifyConnected != null) verifyConnected();
                    ExportFile(page, save.FileName);
                }
            }
        }

        internal static void ExportFile(XElement page, string outputPath)
        {
            string path = Path.GetFullPath(outputPath);
            string dir = Path.GetDirectoryName(path);
            string filename = Path.GetFileNameWithoutExtension(path);
            string assets = Path.Combine(dir, filename + "-assets");
            if (File.Exists(assets) || (Directory.Exists(assets) &&
                (File.GetAttributes(assets) & FileAttributes.ReparsePoint) != 0))
                assets = Path.Combine(dir, filename + "-assets-" + Guid.NewGuid().ToString("N"));
            // Content-addressed assets are published first. Readers of the final note
            // always see a complete asset set, even if two exports overlap.
            string md = PageConverter.Export(page, assets);
            string stagedNote = Path.Combine(dir, Path.GetRandomFileName());
            bool staged = false;
            try
            {
                using (var stream = new FileStream(stagedNote, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    staged = true;
                    using (var writer = new StreamWriter(stream, new UTF8Encoding(false))) writer.Write(md);
                }
                if (File.Exists(path)) File.Replace(stagedNote, path, null);
                else File.Move(stagedNote, path);
            }
            finally
            {
                if (staged && File.Exists(stagedNote)) File.Delete(stagedNote);
            }
        }
    }
}
