using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using System.Xml.Linq;
using One = Microsoft.Office.Interop.OneNote;

namespace MoreMarkdown
{
    internal static partial class RoundTrip
    {
        private const string SamplerTitle = "The Lost Property Office for Unclaimed Tuesdays";
        private const string QuestionTitle = "What happened to the wheelbarrow?";
        private const string OriginalAnswer = "12:03";
        private const string EditedAnswer = "12:15";
        private const string OriginalCell = "Top shelf";
        private const string EditedCell = "Lower shelf";
        private const string TaskText = "Weigh it again on Wednesday.";

        private static XElement SamplerSeed()
        {
            var page = Seed();
            var paragraph = page.Descendants(OneNs + "OE").Single(e => (string)e.Attribute("selected") == "partial");
            paragraph.Elements(OneNs + "T").Where(t => t.Attribute("selected") == null).Remove();
            return page;
        }

        private static XElement FindParagraph(XElement page, string text)
        {
            var matches = page.Descendants(OneNs + "OE").Where(e =>
                RunsText(e.Elements(OneNs + "T")).Contains(text)).ToArray();
            Assert(matches.Length == 1, "Expected a single editable paragraph containing \"" + text + "\"; found " + matches.Length + ".");
            return matches[0];
        }

        private static XElement FindStocktake(XElement page)
        {
            var tables = page.Descendants(OneNs + "Table").Where(t => t.Descendants(OneNs + "T")
                .Any(r => r.Value.Contains("Pocket rain"))).ToList();
            Assert(tables.Count == 1, "Stocktake did not paste as one native table.");
            return tables[0];
        }

        private static bool HasNativeCodeFont(XElement paragraph)
        {
            return Regex.IsMatch((string)paragraph.Attribute("style") ?? "",
                @"(?:^|;)\s*font-family\s*:\s*['""]?Consolas\b", RegexOptions.IgnoreCase);
        }

        private static void CheckSamplerCodeFonts(XElement page)
        {
            foreach (string sample in new[] { "TICKET 0042", "condition: lightly used", "still Monday", "def claim_ticket",
                "return f", "print(claim_ticket", "FROM: PLATFORM SIX", "STOP CLOCK HAS", "PLEASE ADVISE", "This fence is part of the exhibit." })
            {
                var line = FindParagraph(page, sample);
                Assert(HasNativeCodeFont(line), "Missing native Consolas on the code line containing " + sample);
                Assert(line.Ancestors(OneNs + "Cell").Any(c => c.Attribute("shadingColor") != null), "Missing native cell shading around " + sample);
            }
            var blank = FindParagraph(page, "return f").ElementsAfterSelf(OneNs + "OE").FirstOrDefault();
            Assert(blank != null && RunsText(blank.Elements(OneNs + "T")).Trim('\u200B').Length == 0 && HasNativeCodeFont(blank),
                "The editable blank line in the Python example lost its code font or line break.");
            Assert(!HasNativeCodeFont(FindParagraph(page, "A telegram arrived indented")), "The code font leaked into ordinary prose.");
        }

        private static void CheckCodeRoundTrip()
        {
            const string sample = "````text\n  Ticket  42  \n\n```\n<tag>& **literal**\n````";
            const string single = "```python\npython\n```";
            var page = PageConverter.Import(sample + "\n\n" + single, new XElement(OneNs + "Page"));
            var edited = FindParagraph(page, "Ticket");
            var pythonLines = page.Descendants(OneNs + "OE").Where(e => String.Equals(RunsText(e.Elements(OneNs + "T")), "python", StringComparison.OrdinalIgnoreCase)).ToList();
            Assert(pythonLines.Count == 2 && HasNativeCodeFont(pythonLines[1]) && (string)pythonLines[0].Attribute("alignment") == "right",
                "A language label and an identically named body line must remain distinct, with Consolas on the editable line.");
            var run = edited.Elements(OneNs + "T").Single(t => t.Value.Contains("Ticket"));
            run.ReplaceNodes(new XCData(run.Value.Replace("Ticket", "Claim")));
            string expected = sample.Replace("Ticket", "Claim");
            Assert(PageConverter.Export(page) == expected + "\n\n" + single + "\n",
                "Export changed a literal, indentation, trailing spaces, blank lines, nested fences or the current code edit.");
            foreach (string kind in new[] { "Table", "Row", "Cell" })
            {
                var selection = edited.Ancestors(OneNs + kind).First();
                selection.SetAttributeValue("selected", "all");
                Assert(Commands.CopySelection(page) == expected, "Copying the code " + kind + " should give exactly its edited Markdown.");
                selection.Attribute("selected").Remove();
            }
            var partial = PageConverter.Import("```python\nalpha beta\n\ngamma delta\n```", new XElement(OneNs + "Page"));
            var label = partial.Descendants(OneNs + "OE").Single(e => e.Elements(OneNs + "Meta").Any(m => (string)m.Attribute("name") == "MoreMarkdown.CodeLabel"));
            var first = FindParagraph(partial, "alpha beta");
            label.SetAttributeValue("selected", "all");
            first.SetAttributeValue("selected", "all");
            Assert(Commands.CopySelection(partial) == "```python\nalpha beta\n```", "The displayed language label leaked into copied code.");
            label.Attribute("selected").Remove();
            first.SetAttributeValue("selected", "partial");
            first.Elements(OneNs + "T").Remove();
            first.Add(Run("alpha "), new XElement(OneNs + "T", new XAttribute("selected", "all"), "beta"));
            first.ElementsAfterSelf(OneNs + "OE").First().SetAttributeValue("selected", "all");
            var last = FindParagraph(partial, "gamma delta");
            last.SetAttributeValue("selected", "partial");
            last.Elements(OneNs + "T").Remove();
            last.Add(new XElement(OneNs + "T", new XAttribute("selected", "all"), "gamma"), Run(" delta"));
            Assert(Commands.CopySelection(partial) == "```python\nbeta\n\ngamma\n```", "Split selections lost a blank line or copied unselected code.");

            var legacy = new XElement(OneNs + "OE", new XElement(OneNs + "Meta", new XAttribute("name", "MoreMarkdown.Block"),
                new XAttribute("content", "code:python")), Run("<span style='font-family:Consolas'>print(1)</span>"));
            Assert(PageConverter.ExportFragment(new[] { legacy }) == "```python\nprint(1)\n```", "Lost the old single-paragraph code format.");
            legacy.Element(OneNs + "T").ReplaceWith(new XElement(OneNs + "Table", new XElement(OneNs + "Row",
                new XElement(OneNs + "Cell", new XElement(OneNs + "OEChildren", new XElement(OneNs + "OE", Run("print(1)")),
                    new XElement(OneNs + "OE", Run("print(2)")))))));
            Assert(PageConverter.ExportFragment(new[] { legacy }) == "```python\nprint(1)\nprint(2)\n```", "Lost the old unlabeled code table format.");
        }

        private static void CheckNativeSampler(XElement page)
        {
            var runs = page.Descendants(OneNs + "T").Select(t => t.Value).ToList();
            string visible = String.Join("\n", runs);
            Assert(!visible.Contains("[!question]") && !visible.Contains("[!note]") && !visible.Contains("iVBORw0KGgoAAA"),
                "Callout syntax or the PNG payload leaked into text on the page.");
            var table = FindStocktake(page);
            var rows = table.Elements(OneNs + "Row").ToList();
            Assert(rows.Count == 5 && rows.All(r => r.Elements(OneNs + "Cell").Count() == 3),
                "Stocktake should have five rows and three columns; the escaped pipe must remain inside its cell.");
            var question = FindParagraph(page, QuestionTitle);
            Assert(question.Descendants(OneNs + "T").Any(r => r.Value.Contains("bus stop")),
                "The wheelbarrow answer did not paste inside its question outline.");
            Assert((bool?)question.Attribute("collapsed") == true, "The question did not start folded.");
            Assert(question.Elements(OneNs + "Tag").Any(t => page.Elements(OneNs + "TagDef").Any(d =>
                (string)d.Attribute("index") == (string)t.Attribute("index"))), "The native Question tag has no definition.");
            var task = FindParagraph(page, TaskText);
            Assert(task.Element(OneNs + "Tag") != null, "Stocktake task missing OneNote checkbox.");
            var checkedTask = FindParagraph(page, "Weigh the wheelbarrow empty.");
            Assert(checkedTask.Elements(OneNs + "Tag").Any(t => (bool?)t.Attribute("completed") == true),
                "The checked Stocktake task lost its completion state.");
            var nested = FindParagraph(page, "Locate its owner.");
            Assert(nested.Ancestors(OneNs + "OE").Any(e => RunsText(e.Elements(OneNs + "T")).Contains("Return one umbrella")),
                "Nested checkbox lost its parent task.");
            var bus = FindParagraph(page, "Board the next empty bus.");
            Assert(bus.Elements(OneNs + "List").Elements(OneNs + "Number").Any() &&
                bus.Ancestors(OneNs + "OE").Where(e => e.Elements(OneNs + "List").Elements(OneNs + "Bullet").Any())
                    .Select(e => RunsText(e.Elements(OneNs + "T"))).SequenceEqual(new[] {
                        "The right pocket held these instructions:", "An inside-out umbrella with two pockets."
                    }), "The bus directions should be a numbered list two bullet levels deep.");
            Assert(runs.Sum(t => NativeMath.Matches(t).Count) == 3, "Expected two inline native equations and one display equation.");
            Assert(PageConverter.ReadDiagrams(page).Count == 1, "Expected one recoverable Mermaid diagram.");
            Assert(page.Descendants(OneNs + "Image").Count(i => i.Element(OneNs + "Data") != null) >= 3,
                "Expected two native stamp pictures and the Mermaid picture.");
            Assert(visible.Contains("https://example.org/parcel") && visible.Contains("mailto:lost-property@example.org"),
                "A referenced hyperlink or angle-bracket email did not resolve on the page.");
            Assert(FindParagraph(page, Neighbor) != null, "The existing neighbor was removed by the paste.");
        }

        private static void EditSampler(XElement page)
        {
            foreach (var pair in new[] { new[] { OriginalAnswer, EditedAnswer }, new[] { OriginalCell, EditedCell } })
            {
                var run = FindParagraph(page, pair[0]).Elements(OneNs + "T").Single(r => r.Value.Contains(pair[0]));
                run.ReplaceNodes(new XCData(run.Value.Replace(pair[0], pair[1])));
            }
            FindParagraph(page, TaskText).Elements(OneNs + "Tag").Single().SetAttributeValue("completed", true);
        }

        private static bool SamplerEditsPresent(XElement page)
        {
            Assert(IsSamplerFixture(page), "The page is not the disposable sampler fixture.");
            var answer = FindParagraph(page, "It rolled itself to the bus stop.");
            Assert(answer.Ancestors(OneNs + "OE").Contains(FindParagraph(page, QuestionTitle)),
                "The sampler answer has moved outside its original question.");
            string answerTime = RunsText(answer.Elements(OneNs + "T")).Trim();
            const string answerText = "It rolled itself to the bus stop. Last seen boarding the ";
            const string answerTail = " with exact change.";
            var tableRow = FindStocktake(page).Elements(OneNs + "Row").Single(r =>
                RunsText(r.Elements(OneNs + "Cell").First().Descendants(OneNs + "T")).Trim() == "Pocket rain");
            string cell = RunsText(tableRow.Elements(OneNs + "Cell").ElementAt(1).Descendants(OneNs + "T")).Trim();
            var task = FindParagraph(page, TaskText);
            Assert(RunsText(task.Elements(OneNs + "T")).Trim() == TaskText, "The sampler task text changed.");
            var checkbox = task.Elements(OneNs + "Tag").Single(t => page.Elements(OneNs + "TagDef").Any(d =>
                (string)d.Attribute("index") == (string)t.Attribute("index") && (string)d.Attribute("symbol") == "3"));
            bool checkedTask = (bool?)checkbox.Attribute("completed") ?? false;
            if (checkedTask && answerTime == answerText + EditedAnswer + answerTail && cell == EditedCell) return true;
            Assert(!checkedTask && answerTime == answerText + OriginalAnswer + answerTail && cell == OriginalCell,
                "The sampler task, table cell or answer differs from the expected original or fully edited state.");
            return false;
        }

        private static void CheckSamplerMarkdown(string output, bool edited)
        {
            string md = output.Replace("\r\n", "\n");
            var errors = new List<string>();
            Action<bool, string> test = (ok, message) => { if (ok) passedAssertions++; else errors.Add(message); };
            const string properties = "---\ntitle: The Lost Property Office for Unclaimed Tuesdays\naliases:\n  - The Tuesday Ledger\n" +
                "tags:\n  - markdown-sampler\n  - lost-and-found\nshift: night\nitems_claimed: 3\ncounter_open: true\n---\n";
            test(md.StartsWith(properties), "YAML scalar and list properties on distinct lines at the start");
            test(Regex.IsMatch(md, "(?m)^# " + Regex.Escape(SamplerTitle) + "$") && md.Contains("###### The pencil mark inside the flap") &&
                !Regex.IsMatch(md, @"(?m)^# Properties\s*$"), "clean heading hierarchy and no generated Properties heading");
            test(md.Contains("TICKET 0042") && md.Contains("FROM: PLATFORM SIX") && md.Contains("This fence is part of the exhibit."), "fenced and indented code");
            test(Regex.IsMatch(md, @"(?m)^The following three scraps[^\n]*typist hit Return[^\n]*soft line break\.$") &&
                Regex.IsMatch(md, @"On the second,[^\n]*this line\.(?:  |\\)\nThe stamp goes below it\.") &&
                Regex.IsMatch(md, @"On the third,[^\n]*this line\.(?:  |\\)\nThe signature goes below it\."), "soft and hard line breaks");
            test(Regex.IsMatch(md, @"(?m)^\x60{3}python\n[\s\S]*?\):\n    return [^\n]+\n\nprint\(") &&
                Regex.IsMatch(md, @"(?m)^\x60{4,}markdown\n\x60{3}text\nThis fence is part of the exhibit\.\n\x60{3}\n\x60{4,}$") &&
                md.Contains("FROM: PLATFORM SIX\nSTOP CLOCK HAS STARTED AGAIN STOP\nPLEASE ADVISE HOW TO STOP STOP"), "line structure inside code blocks");
            test(Regex.IsMatch(md, @"(?m)^\s*7[.)]\s+Count the spoons\.") &&
                Regex.IsMatch(md, @"(?m)^\s{2,}If one hums, count it again") &&
                Regex.IsMatch(md, @"(?m)^\s*8[.)]\s+Stamp the paper bag\."), "ordered list start and continuation paragraph");
            test(Regex.IsMatch(md, @"(?m)^[ ]{4,}1[.)] Board the next empty bus\.$") &&
                Regex.IsMatch(md, @"(?m)^[ ]{4,}2[.)] Ring once for yesterday\.$"), "indented nested numbered directions");
            test(md.Contains("£4") && md.Contains("TUESDAY"), "Unicode ticket and currency text");
            test(md.Contains("The umbrella was already inside out") && Regex.IsMatch(md, @"(?m)^>\s*>[^\n]*Then why was it dry"), "nested witness quotation");
            test(md.Contains("https://example.org/parcel") && md.Contains("lost-property@example.org"), "address book links");
            test(md.Contains("[a collapsed reference][]") && md.Contains("[collapsed reference]: https://example.org/clock"),
                "the fixture's unmatched reference retains its spelling and unused definition");
            test(md.Contains("A second impression") && md.Contains("markdown.png"), "embedded and external image references");
            test(md.Contains("Lift the flap on envelope seven") && md.Contains("glove is right-handed"), "details and hidden source comment");
            test(md.Contains(@"\|") && md.Contains(edited ? EditedCell : OriginalCell), "edited native table and escaped pipe");
            test(md.Contains((edited ? "- [x] " : "- [ ] ") + TaskText), "native task state");
            test(md.Contains("==refund paid in buttons==") && md.Contains("~~refund approved~~"), "highlight and strike");
            test(md.Contains("[[#^umbrella-memory|") && md.Contains("![[#^umbrella-memory]]") && md.Contains("#paperwork/weather"), "local links, block embed, hashtag");
            test(md.Contains("> [!note] A postcard from next Thursday") && md.Contains("> [!question]- " + QuestionTitle) &&
                md.Contains("\n> The weather is fine. Wish you had been here.") &&
                md.Contains("\n> It rolled itself to the bus stop. Last seen boarding the " + (edited ? EditedAnswer : OriginalAnswer)),
                "clean callout titles, folding marker and current answer");
            test(md.Contains("[^buttons]") && md.Contains("The jam served as a signature."), "footnotes");
            test(md.Contains(@"\sum") && md.Contains("flowchart TD") && Regex.Matches(md, @"(?m)^\x60{3}mermaid\s*$").Count == 1, "math and Mermaid");
            test(md.Contains("already got plans.") && md.Contains(Neighbor), "final paragraph and existing neighbor");
            if (edited) test(!md.Contains(OriginalCell) && !md.Contains(OriginalAnswer), "old cell or answer reappeared");
            if (errors.Count > 0) throw new InvalidDataException("Full sampler Markdown check failed: " + String.Join(", ", errors) + ".");
        }

        private static void VerifySamplerResult(XElement page, string evidence, string stem, bool edited = true)
        {
            string path = Path.Combine(evidence, stem + ".md");
            Commands.ExportFile(page, path);
            CheckSamplerMarkdown(File.ReadAllText(path), edited);
            var selection = new XElement(page);
            selection.DescendantsAndSelf().Attributes("selected").Remove();
            selection.Elements(OneNs + "Outline").Single(o => o.Descendants(OneNs + "Image").Any())
                .SetAttributeValue("selected", "all");
            CheckSamplerMarkdown(Commands.CopySelection(selection), edited);
            string result = "PASS full Unclaimed-Tuesdays paste, editable OneNote table, nested tasks, two callouts, " +
                "three native equations, stamp and Mermaid pictures, current task/cell/answer on copy and export.";
            File.WriteAllText(Path.Combine(evidence, stem + "-status.txt"), result);
            Console.WriteLine(result);
        }

        private static void OfflineSampler(string fixture, string evidence, string schema)
        {
            CheckCodeRoundTrip();
            var reference = SamplerSeed();
            Commands.PasteSelection(reference, "Use [clock][].\n\n[clock]: https://example.org/clock");
            Assert(reference.Descendants(OneNs + "T").Any(t => t.Value.Contains("<a ") && t.Value.Contains("https://example.org/clock")),
                "A matching collapsed reference did not become a native link.");
            var page = SamplerSeed();
            Commands.PasteSelection(page, fixture, placeCaret: true);
            if (schema != null) Validate(page, schema);
            page = SaveAndReload(page);
            string initialPath = Path.Combine(evidence, "Sampler-initial.md");
            Commands.ExportFile(page, initialPath);
            CheckNativeSampler(page);
            CheckSamplerCodeFonts(page);
            CheckSamplerMarkdown(File.ReadAllText(initialPath), false);
            EditSampler(page);
            VerifySamplerResult(SaveAndReload(page), evidence, "Sampler");
        }

        private static bool IsSamplerFixture(XElement page)
        {
            return page.Name == OneNs + "Page" && page.Descendants(OneNs + "T").Any(t => t.Value.Contains(Neighbor)) &&
                page.Descendants(OneNs + "T").Any(t => t.Value.Contains("The right pocket held these instructions")) &&
                PageConverter.ReadDiagrams(page).Values.Any(d => d.Contains("Clock drawer") && d.Contains("Ordinary shelf"));
        }

        private static void SaveSamplerCapture(XElement page, string evidence, bool edited)
        {
            Assert(IsSamplerFixture(page), "Only the generated Unclaimed Tuesdays notebook may be captured.");
            var copy = new XElement(page);
            // Keep only the diagram's generated outline and the definitions actually used on this page.
            copy.Elements(OneNs + "Outline").Where(o => !o.Descendants(OneNs + "T").Any(t => t.Value.Contains(Neighbor))).Remove();
            var used = copy.Descendants(OneNs + "Tag").Select(t => (string)t.Attribute("index")).ToList();
            copy.Elements(OneNs + "TagDef").Where(d => !used.Contains((string)d.Attribute("index"))).Remove();
            copy.DescendantsAndSelf().Attributes().Where(a => {
                string name = a.Name.LocalName.ToLowerInvariant();
                return !a.IsNamespaceDeclaration && (name.Contains("author") || name.StartsWith("lastmodifiedby") ||
                    name.StartsWith("createdby") || name.Contains("identity") || name.EndsWith("time") ||
                    name == "id" || name == "objectid" || name == "path");
            }).Remove();
            // OneNote IDs are machine-specific. Export uses local diagram metadata, with no real hierarchy ID required.
            copy.SetAttributeValue("ID", FixtureId);
            string file = "Sampler-" + (edited ? "edited-" : "pasted-") + Guid.NewGuid().ToString("N") + ".xml";
            string path = Path.Combine(evidence, file);
            copy.Save(path, SaveOptions.DisableFormatting);
            File.WriteAllText(Path.Combine(evidence, "Sampler-live-capture.txt"), file);
            Console.WriteLine("Saved generated desktop fixture for offline replay: " + path);
        }

        private static void ReplaySampler(string path, string evidence)
        {
            using (var reader = XmlReader.Create(path, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
            {
                var page = XElement.Load(reader, LoadOptions.PreserveWhitespace);
                Assert(IsSamplerFixture(page), "The XML does not contain the generated sampler.");
                CheckNativeSampler(page);
                bool edited = SamplerEditsPresent(page);
                VerifySamplerResult(page, evidence, "Sampler-replay", edited);
                if (!edited)
                {
                    var changed = new XElement(page);
                    EditSampler(changed);
                    Assert(SamplerEditsPresent(changed), "Replay edits were not applied to the desktop snapshot clone.");
                    VerifySamplerResult(changed, evidence, "Sampler-replay-edited");
                }
            }
        }

        private static void VerifySavedSampler(XElement page, string evidence, bool requireEdits = true)
        {
            bool edited = SamplerEditsPresent(page);
            SaveSamplerCapture(page, evidence, edited);
            Assert(!requireEdits || edited, "The edited sampler task, cell and answer were not read back from OneNote.");
            VerifySamplerResult(page, evidence, "Sampler-live", edited);
        }

        private static void FinishSamplerEdits(One.Application app, One.Window window, string id, string notebook, string evidence)
        {
            const int tries = 4;
            Action<XElement> check = fresh => Assert(window.CurrentPageId == id && window.CurrentNotebookId == notebook &&
                (string)fresh.Attribute("ID") == id, "The active disposable page changed.");
            for (int attempt = 0; attempt < tries; attempt++)
            {
                string revision = Commands.PageRevision(app, id);
                var fresh = Read(app, id);
                check(fresh);
                if (SamplerEditsPresent(fresh)) { VerifySavedSampler(fresh, evidence); return; }
                var outline = FindStocktake(fresh).Ancestors(OneNs + "Outline").Single();
                var original = new XElement(outline);
                EditSampler(fresh);
                try { Commands.CommitOutline(app, id, revision, outline, original, check); break; }
                catch (InvalidOperationException ex)
                {
                    // This specific guard fires before the write. Re-read all three original values before retrying.
                    if (attempt == tries - 1 || ex.Message != "The destination outline changed. Select the destination and try again.") throw;
                    Thread.Sleep(150 * (attempt + 1));
                }
            }
            // OneNote may still return the pre-write view briefly. After acceptance, only read.
            var timer = Stopwatch.StartNew();
            XElement saved;
            do
            {
                saved = Read(app, id);
                if (SamplerEditsPresent(saved) || timer.ElapsedMilliseconds >= 3000) break;
                Thread.Sleep(100);
            } while (true);
            VerifySavedSampler(saved, evidence);
        }

        private static void ReopenSampler(One.Application app, One.Window window, string evidence, ref string notebook, bool resumeEdits)
        {
            string marker = Path.Combine(evidence, "Sampler-live-notebook.txt");
            var candidates = new DirectoryInfo(evidence).GetDirectories("Disposable-*").Where(dir =>
                Regex.IsMatch(dir.Name, @"^Disposable-[a-f0-9]{32}$") && (dir.Attributes & FileAttributes.ReparsePoint) == 0 &&
                File.Exists(Path.Combine(dir.FullName, "Sampler.one")) &&
                (File.GetAttributes(Path.Combine(dir.FullName, "Sampler.one")) & FileAttributes.ReparsePoint) == 0).ToArray();
            if (File.Exists(marker))
            {
                string name = File.ReadAllText(marker).Trim();
                candidates = candidates.Where(dir => dir.Name == name).ToArray();
            }
            Assert(candidates.Length == 1, "Could not identify one generated sampler notebook in the evidence directory.");
            app.OpenHierarchy(candidates[0].FullName, "", out notebook, One.CreateFileType.cftNone);
            string section, parent;
            app.OpenHierarchy("Sampler.one", notebook, out section, One.CreateFileType.cftNone);
            app.GetHierarchyParent(section, out parent);
            Assert(parent == notebook, "The sampler section belongs to a different notebook.");
            window.NavigateTo(section, "");
            var timer = Stopwatch.StartNew();
            do
            {
                string found = null;
                XElement fixture = null;
                try
                {
                    string hierarchy;
                    app.GetHierarchy(section, One.HierarchyScope.hsPages, out hierarchy, One.XMLSchema.xs2013);
                    var pages = XElement.Parse(hierarchy).DescendantsAndSelf(OneNs + "Section")
                        .Single(e => (string)e.Attribute("ID") == section).Elements(OneNs + "Page");
                    foreach (var p in pages)
                    {
                        string id = (string)p.Attribute("ID");
                        var stored = Read(app, id);
                        if (!IsSamplerFixture(stored)) continue;
                        found = id;
                        fixture = stored;
                        break;
                    }
                }
                catch (COMException ex) { if (ex.ErrorCode != unchecked((int)0x8004201D)) throw; }
                if (fixture != null)
                {
                    if (resumeEdits)
                    {
                        window.NavigateTo(found, "");
                        CheckNativeSampler(fixture);
                        FinishSamplerEdits(app, window, found, notebook, evidence);
                    }
                    else VerifySavedSampler(fixture, evidence, false);
                    return;
                }
                Thread.Sleep(200);
            } while (timer.ElapsedMilliseconds < 20000);
            throw new InvalidDataException("The previously generated sampler was not found in the disposable section.");
        }

        private static void LiveSampler(string fixture, string evidence, string schema, bool reopenOnly, bool resumeEdits)
        {
            var app = new One.Application();
            One.Windows windows = null;
            One.Window window = null;
            string notebook = null, previous = null;
            try
            {
                windows = app.Windows;
                window = windows.CurrentWindow;
                previous = window.CurrentPageId;
                Assert(!String.IsNullOrEmpty(previous), "Open a OneNote page before the desktop sampler test.");
                if (reopenOnly || resumeEdits) { ReopenSampler(app, window, evidence, ref notebook, resumeEdits); return; }
                string folder = Path.Combine(evidence, "Disposable-" + Guid.NewGuid().ToString("N"));
                string section, id, parent;
                app.OpenHierarchy(folder, "", out notebook, One.CreateFileType.cftNotebook);
                app.OpenHierarchy("Sampler.one", notebook, out section, One.CreateFileType.cftSection);
                app.GetHierarchyParent(section, out parent);
                Assert(parent == notebook, "The generated section belongs to a different notebook.");
                var page = SeedLiveCaret(app, window, section, "", " End of sample.", out id);
                app.GetHierarchyParent(id, out parent);
                Assert(parent == section, "The generated page belongs to a different section.");
                var oldOutline = new XElement(page.Descendants(OneNs + "T").Single(r => (string)r.Attribute("selected") == "all")
                    .Ancestors(OneNs + "Outline").Single());
                string revision = Commands.PageRevision(app, id);
                var updated = Commands.PasteSelection(page, fixture, placeCaret: true);
                if (schema != null) Validate(page, schema);
                Action<XElement> check = fresh => Assert(window.CurrentPageId == id && window.CurrentNotebookId == notebook,
                    "The active disposable page changed.");
                Commands.CommitOutline(app, id, revision, updated, oldOutline, check, placeCaret: true);
                File.WriteAllText(Path.Combine(evidence, "Sampler-live-notebook.txt"), Path.GetFileName(folder));
                var stored = Read(app, id);
                SaveSamplerCapture(stored, evidence, false);
                CheckNativeSampler(stored);
                CheckSamplerCodeFonts(stored);
                FinishSamplerEdits(app, window, id, notebook, evidence);
            }
            finally
            {
                try
                {
                    if (window != null && notebook != null && window.CurrentNotebookId == notebook && previous != null)
                        window.NavigateTo(previous, "");
                }
                finally
                {
                    try { if (notebook != null) app.CloseNotebook(notebook, false); }
                    finally
                    {
                        if (window != null) Marshal.ReleaseComObject(window);
                        if (windows != null) Marshal.ReleaseComObject(windows);
                        Marshal.FinalReleaseComObject(app);
                    }
                }
            }
        }
    }
}
