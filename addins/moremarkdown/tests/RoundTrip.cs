using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using System.Xml.Linq;
using System.Xml.Schema;
using One = Microsoft.Office.Interop.OneNote;
using System.Runtime.InteropServices;

namespace MoreMarkdown
{
    internal static partial class RoundTrip
    {
        private static readonly XNamespace OneNs = "http://schemas.microsoft.com/office/onenote/2013/onenote";
        private static readonly XNamespace MathNs = "http://www.w3.org/1998/Math/MathML";
        private const string Prefix = "Existing words before the insertion.";
        private const string Suffix = "Existing words after the insertion.";
        private const string Neighbor = "An untouched neighboring paragraph.";
        private const string EditedBranch = "Watchmaker drawer";
        private const string FixtureId = "{a961357e-3904-41e3-8b7a-d4ffe8fa23f6}{1}{B0}";
        private static int passedAssertions;

        [STAThread]
        public static int Main(string[] args)
        {
            try
            {
                bool selfTest = args.Contains("--self-test");
                if (selfTest && args.Skip(2).Any(a => a.StartsWith("--") && a != "--self-test"))
                    throw new ArgumentException("--self-test runs only the offline fixtures.");
                string fixture = File.ReadAllText(args[0]);
                string evidence = args[1];
                Directory.CreateDirectory(evidence);
                if (args.Contains("--sampler"))
                {
                    bool live = args.Contains("--live");
                    string replay = args.FirstOrDefault(a => a.StartsWith("--replay="));
                    string stem = live ? "Sampler-live" : replay == null ? "Sampler" : "Sampler-replay";
                    File.WriteAllText(Path.Combine(evidence, stem + "-status.txt"), "Running");
                    if (live) File.WriteAllText(Path.Combine(evidence, "Sampler-live-capture.txt"), "No snapshot yet for this run.");
                    string schema = args.Skip(2).FirstOrDefault(a => !a.StartsWith("--"));
                    if (replay != null) ReplaySampler(replay.Substring("--replay=".Length), evidence);
                    else if (live) LiveSampler(fixture, evidence, schema, args.Contains("--reopen-only"), args.Contains("--resume-sampler"));
                    else OfflineSampler(fixture, evidence, schema);
                    return 0;
                }
                if (args.Contains("--live"))
                {
                    bool mathOnly = args.Contains("--math-only");
                    bool reopenOnly = args.Contains("--reopen-only");
                    if (!mathOnly) File.WriteAllText(Path.Combine(evidence, "Live-roundtrip-status.txt"), "Running");
                    Live(fixture, evidence, mathOnly, reopenOnly);
                    if (!mathOnly)
                    {
                        File.WriteAllText(Path.Combine(evidence, "Live-roundtrip-status.txt"),
                            reopenOnly ? "PASS reopened existing private fixture, verified edited native sum and diagram, and exported Markdown without issuing a page write." :
                            "PASS native equation caret, terminal diagram caret, edited native sum and diagram, notebook reopen and Markdown export.");
                        string oldError = Path.Combine(evidence, "Live-roundtrip-error.txt");
                        if (File.Exists(oldError)) File.WriteAllText(oldError, "Latest run passed.");
                    }
                    return 0;
                }
                CheckMath();
                if (args.Contains("--math-only")) return 0;
                ClipboardInputTests.Run();
                string schemaPath = args.Skip(2).FirstOrDefault(a => !a.StartsWith("--"));
                var page = Seed();
                Commands.PasteSelection(page, fixture);
                if (schemaPath != null) Validate(page, schemaPath);
                var before = SaveAndReload(page);
                string initial = PageConverter.Export(before, null);
                Assert(initial.Contains(Prefix) && initial.Contains(Suffix) && initial.Contains(Neighbor), "Paste lost neighboring content.");
                var diagrams = PageConverter.ReadDiagrams(before);
                Assert(diagrams.Count == 1, "Expected exactly one persisted Mermaid source.");
                var rendered = before.Descendants(OneNs + "Image").Single().Element(OneNs + "Data");
                Assert(rendered != null && Convert.FromBase64String(rendered.Value).Length > 128, "OneNote picture has no PNG data.");
                EditBoth(before);
                var reopened = SaveAndReload(before);
                if (schemaPath != null) Validate(reopened, schemaPath);
                CheckResult(reopened, evidence, "Roundtrip");
                Console.WriteLine("PASS selection insertion, current native math, editable Mermaid, picture regeneration, XML serialization, and page export.");
                if (selfTest)
                {
                    CheckNativeTagInterop();
                    string sampler = Path.Combine(Path.GetDirectoryName(args[0]), "Unclaimed-Tuesdays.md");
                    OfflineSampler(File.ReadAllText(sampler), evidence, schemaPath);
                    Console.WriteLine("roundtrip_assertions=" + passedAssertions);
                }
                return 0;
            }
            catch (Exception error)
            {
                if (args.Contains("--sampler"))
                    File.WriteAllText(Path.Combine(args[1], args.Contains("--live") ? "Sampler-live-status.txt" :
                        args.Any(a => a.StartsWith("--replay=")) ? "Sampler-replay-status.txt" : "Sampler-status.txt"), "FAIL " + error.Message);
                else if (args.Contains("--live"))
                {
                    File.WriteAllText(Path.Combine(args[1], args.Contains("--math-only") ? "Live-equation-paste.txt" : "Live-roundtrip-error.txt"), error.ToString());
                    if (!args.Contains("--math-only")) File.WriteAllText(Path.Combine(args[1], "Live-roundtrip-status.txt"), "FAIL " + error.GetType().Name);
                }
                Console.Error.WriteLine(error.ToString());
                return 1;
            }
        }

        private static XElement Seed()
        {
            return new XElement(OneNs + "Page", new XAttribute("ID", FixtureId),
                new XElement(OneNs + "Title", new XElement(OneNs + "OE",
                    new XElement(OneNs + "T", new XCData("MoreMarkdown round trip")))),
                new XElement(OneNs + "Outline", new XAttribute("objectID", FixtureId),
                    new XElement(OneNs + "OEChildren",
                        new XElement(OneNs + "OE", new XAttribute("selected", "partial"),
                            Run(Prefix), new XElement(OneNs + "T", new XAttribute("selected", "all"), new XCData("")), Run(Suffix)),
                        new XElement(OneNs + "OE", Run(Neighbor)))));
        }

        private static XElement Run(string text) { return new XElement(OneNs + "T", new XCData(text)); }
        private static XElement SaveAndReload(XElement page) { return XElement.Parse(page.ToString(SaveOptions.DisableFormatting), LoadOptions.PreserveWhitespace); }

        private static void CheckMath()
        {
            const string tex = @"\text{change due} = \sum_{i=1}^{4} b_i - 15r";
            string math = MathBridge.ToMathML(tex, true);
            XElement root = XElement.Parse(math);
            Assert(root.Name == MathNs + "math" && root.Descendants(MathNs + "mn").Any(x => x.Value == "4"), "Sum did not import as structured MathML.");
            root.Descendants(MathNs + "mn").Single(n => n.Value == "4").Value = "5";
            string updated = MathBridge.ToLatex(root.ToString(SaveOptions.DisableFormatting));
            Assert(EditedTotal(updated), "Current upper bound did not reach exported TeX: " + updated);
            // The following represents an equation created directly in OneNote, with no MoreMarkdown metadata.
            XElement native = new XElement(MathNs + "math",
                new XElement(MathNs + "msup", new XElement(MathNs + "mi", "x"), new XElement(MathNs + "mn", "3")));
            var selection = Seed();
            selection.Descendants(OneNs + "T").Single(n => n.Attribute("selected") != null)
                .ReplaceNodes(new XCData("<!--[if mathML]>" + native.ToString(SaveOptions.DisableFormatting) + "<![endif]-->"));
            var copied = Commands.CopySelection(selection).Trim();
            Assert(Regex.IsMatch(copied, @"^\$\s*x\s*\^\s*(?:\{3\}|3)\s*\$$"), "Copy must select only the actual native equation: " + copied);
            Console.WriteLine("PASS edited summation and an isolated OneNote-authored equation in a paragraph.");
        }

        private static bool EditedTotal(string text)
        {
            return text.Contains(@"\sum") && Regex.IsMatch(text, @"\^\s*(?:\{\s*5\s*\}|5)");
        }

        private static readonly Regex NativeMath = new Regex(@"<!--\s*\[if\s+mathML\]>\s*(?<math>.*?)\s*<!\[endif\]\s*-->",
            RegexOptions.Singleline | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static XElement UpperFour(XElement script)
        {
            string name = script.Name.LocalName;
            bool both = name == "msubsup" || name == "munderover";
            if (script.Name.Namespace != MathNs || !(both || name == "msup" || name == "mover")) return null;
            var parts = script.Elements().ToArray();
            if (parts.Length != (both ? 3 : 2) || !parts[0].DescendantsAndSelf().Any(e =>
                !e.HasElements && e.Value.Trim() == "\u2211")) return null;
            var tokens = parts.Last().DescendantsAndSelf().Where(e => !e.HasElements &&
                e.Name.Namespace == MathNs && !String.IsNullOrWhiteSpace(e.Value)).ToArray();
            return tokens.Length == 1 && tokens[0].Value.Trim() == "4" ? tokens[0] : null;
        }

        private static void EditBoth(XElement page, string evidence = null)
        {
            var equations = (from run in page.Descendants(OneNs + "T")
                from Match match in NativeMath.Matches(run.Value)
                let fragment = match.Groups["math"]
                select new { Run = run, Fragment = fragment, Math = MathBridge.ParseMathML(fragment.Value) }).ToArray();
            if (evidence != null)
            {
                // Only math from the generated private fixture; omit OneNote page IDs, author metadata and paths.
                var shapes = new XElement("fixture-equations", equations.Select(q =>
                    new XElement("equation", q.Math.DescendantsAndSelf().Select(t => new XElement("node",
                        new XAttribute("tag", t.Name.LocalName), new XAttribute("depth", t.Ancestors().Count()),
                        new XAttribute("attributes", String.Join(" ", t.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => a.Name.LocalName))),
                        t.HasElements ? "" : String.Join(" ", t.Value.Select(c => ((int)c).ToString("X4"))))))));
                shapes.Save(Path.Combine(evidence, "Live-native-math-shapes.xml"));
            }
            var sums = (from q in equations from e in q.Math.DescendantsAndSelf()
                        let upper = UpperFour(e) where upper != null select new { Equation = q, Upper = upper }).ToArray();
            Assert(sums.Length == 1, "Expected one native sum with upper bound 4; found " + sums.Length + " in " + equations.Length + " MathML expressions.");
            var sum = sums[0];
            sum.Upper.Value = sum.Upper.Value.Replace("4", "5");
            var source = sum.Equation;
            source.Run.ReplaceNodes(new XCData(source.Run.Value.Remove(source.Fragment.Index, source.Fragment.Length)
                .Insert(source.Fragment.Index, source.Math.ToString(SaveOptions.DisableFormatting))));
            var diagram = PageConverter.ReadDiagrams(page).Single();
            var oldImage = page.Descendants(OneNs + "Image").Single().Element(OneNs + "Data").Value;
            string edited = diagram.Value.Replace("Clock drawer", EditedBranch);
            Assert(edited != diagram.Value && PageConverter.TryEditDiagram(page, diagram.Key, edited), "Diagram source update failed.");
            var newImage = page.Descendants(OneNs + "Image").Single().Element(OneNs + "Data").Value;
            Assert(oldImage != newImage, "Diagram source changed but its preview did not.");
        }

        private static void CheckResult(XElement page, string evidence, string name)
        {
            string output = Path.Combine(evidence, name + ".md");
            Commands.ExportFile(page, output);
            string markdown = File.ReadAllText(output);
            Assert(EditedTotal(markdown) && Regex.Matches(markdown, @"(?m)^\s*\x60{3}mermaid\s*$").Count == 1 &&
                markdown.Contains(EditedBranch) && !markdown.Contains("Clock drawer"), "Export lost changes or duplicated the chart.");
            int start = markdown.IndexOf(Prefix, StringComparison.Ordinal);
            int equation = markdown.IndexOf(@"\sum", StringComparison.Ordinal);
            int diagram = markdown.IndexOf(EditedBranch, StringComparison.Ordinal);
            int end = markdown.IndexOf(Suffix, StringComparison.Ordinal);
            int neighbor = markdown.IndexOf(Neighbor, StringComparison.Ordinal);
            Assert(start >= 0 && equation > start && diagram > equation && end > diagram && neighbor > end, "Export changed the reading order.");
            var preview = page.Descendants(OneNs + "Image").Single().Element(OneNs + "Data");
            File.WriteAllBytes(Path.Combine(evidence, name + "-diagram.png"), Convert.FromBase64String(preview.Value));
            Console.WriteLine("Verified Markdown: " + output);
        }

        private static void Validate(XElement page, string schemaPath)
        {
            var schemas = new XmlSchemaSet();
            schemas.Add(OneNs.NamespaceName, schemaPath);
            schemas.Compile();
            new XDocument(new XElement(page)).Validate(schemas, (sender, problem) => { throw new InvalidDataException(problem.Message); });
            Console.WriteLine("PASS OneNote 2013 XML Schema.");
        }

        internal static void Assert(bool condition, string message)
        {
            if (!condition) throw new InvalidDataException(message);
            passedAssertions++;
        }

        private static XElement Read(One.Application app, string id)
        {
            string xml;
            app.GetPageContent(id, out xml, One.PageInfo.piBinaryDataSelection, One.XMLSchema.xs2013);
            return XElement.Parse(xml, LoadOptions.PreserveWhitespace);
        }

        private static XElement WaitForCaret(One.Application app, One.Window window, string id, Func<XElement, bool> atDestination)
        {
            var timer = Stopwatch.StartNew();
            do
            {
                Assert(window.CurrentPageId == id, "The active test page changed.");
                var page = Read(app, id);
                var selected = page.Descendants(OneNs + "T").Where(t => (string)t.Attribute("selected") == "all").ToArray();
                if (selected.Length == 1 && InlineMarkup.Export(selected[0].Value, true) == "" && atDestination(selected[0]))
                    return page;
                Thread.Sleep(60);
            } while (timer.ElapsedMilliseconds < 1800);
            throw new InvalidDataException("OneNote did not expose a collapsed text caret at the requested boundary.");
        }

        private static string RunsText(System.Collections.Generic.IEnumerable<XElement> runs)
        {
            return InlineMarkup.Export(String.Concat(runs.Select(t => t.Value)), true);
        }

        // Place an actual typing caret with the same native markup used by OneNote, then re-read its selection.
        private static XElement SeedLiveCaret(One.Application app, One.Window window, string section, string before, string after, out string id)
        {
            app.CreateNewPage(section, out id, One.NewPageStyle.npsBlankPageWithTitle);
            var seed = new XElement(OneNs + "Page", new XAttribute("ID", id),
                new XElement(OneNs + "Outline", new XElement(OneNs + "OEChildren",
                    new XElement(OneNs + "OE", Run(before + after)),
                    new XElement(OneNs + "OE", Run(Neighbor)))));
            app.UpdatePageContent(seed.ToString(SaveOptions.DisableFormatting), DateTime.MinValue, One.XMLSchema.xs2013, false);
            var page = Read(app, id);
            var run = page.Descendants(OneNs + "T").Single(t => t.Value.Contains(before + after));
            string paragraphId = (string)run.Parent.Attribute("objectID");
            Assert(!String.IsNullOrEmpty(paragraphId), "OneNote did not identify the seeded paragraph.");
            window.NavigateTo(id, paragraphId);
            var outline = run.Ancestors(OneNs + "Outline").Single();
            outline.DescendantsAndSelf().Attributes("selected").Remove();
            var caret = Run("");
            caret.SetAttributeValue("selected", "all");
            run.ReplaceWith(Run(before), caret, after.Length == 0 ? null : Run(after));
            var delta = new XElement(OneNs + "Page", new XAttribute("ID", id), outline);
            app.UpdatePageContent(delta.ToString(SaveOptions.DisableFormatting), DateTime.MinValue, One.XMLSchema.xs2013, false);
            return WaitForCaret(app, window, id, t => (string)t.Parent.Attribute("objectID") == paragraphId &&
                RunsText(t.ElementsBeforeSelf(OneNs + "T")) == before && RunsText(t.ElementsAfterSelf(OneNs + "T")) == after);
        }

        private static void LiveEquationPaste(One.Application app, One.Window window, string section)
        {
            const string before = "Keep this sentence. (";
            const string after = ") stays here.";
            string id;
            var page = SeedLiveCaret(app, window, section, before, after, out id);
            var caret = page.Descendants(OneNs + "T").Single(n => (string)n.Attribute("selected") == "all");
            string paragraphId = (string)caret.Parent.Attribute("objectID");
            var original = new XElement(caret.Ancestors(OneNs + "Outline").Single());
            string neighborId = (string)original.Descendants(OneNs + "T").Single(t => t.Value.Contains(Neighbor))
                .Parent.Attribute("objectID");
            string revision = Commands.PageRevision(app, id);
            var edited = Commands.PasteSelection(page, "The result is $x^2$.", placeCaret: true);
            // Reproduce the rejected write even on desktops where a newly seeded page's two dates agree.
            string stale = XmlConvert.ToString(XmlConvert.ToDateTime(revision, XmlDateTimeSerializationMode.Utc).AddDays(-7),
                XmlDateTimeSerializationMode.Utc);
            int checks = 0;
            Commands.CommitOutline(app, id, stale, edited, original, delegate {
                checks++;
                Assert(window.CurrentPageId == id, "The active test page changed.");
                Assert(Commands.PageRevision(app, id) == revision, "The disposable paste target changed before writing.");
            }, placeCaret: true);
            Assert(checks == 2, "OneNote did not reject the stale timestamp and trigger a recheck.");

            var stored = WaitForCaret(app, window, id, t => (string)t.Parent.Attribute("objectID") == paragraphId &&
                RunsText(t.ElementsBeforeSelf(OneNs + "T")).EndsWith(".", StringComparison.Ordinal) &&
                RunsText(t.ElementsAfterSelf(OneNs + "T")) == after);
            var paragraph = stored.Descendants(OneNs + "OE").Single(e => (string)e.Attribute("objectID") == paragraphId);
            var neighbor = stored.Descendants(OneNs + "OE").Single(e => (string)e.Attribute("objectID") == neighborId);
            string markup = String.Concat(paragraph.Elements(OneNs + "T").Select(t => t.Value));
            var equation = Regex.Matches(markup, @"<!--\s*\[if\s+mathML\]>\s*(.*?)\s*<!\[endif\]\s*-->",
                RegexOptions.IgnoreCase | RegexOptions.Singleline).Cast<Match>().Single();
            var superscript = XElement.Parse(equation.Groups[1].Value).Descendants(MathNs + "msup").Single();
            Assert(superscript.Elements().Select(e => e.Value.Trim()).SequenceEqual(new[] { "x", "2" }),
                "OneNote did not store x squared as a native MathML superscript.");
            string text = InlineMarkup.Export(markup.Remove(equation.Index, equation.Length).Insert(equation.Index, "[equation]"), true);
            Assert(text == before + "The result is [equation]." + after &&
                InlineMarkup.Export(String.Concat(neighbor.Elements(OneNs + "T").Select(t => t.Value)), true) == Neighbor,
                "The paste changed the surrounding text or the neighboring paragraph.");
            Console.WriteLine("PASS live x-squared paste recovered from a rejected timestamp, native math, caret immediately after punctuation, unchanged suffix and neighbor.");
        }

        private static void LiveTerminalDiagram(One.Application app, One.Window window, string section)
        {
            const string source = "flowchart TD\n  A[Start] --> B[Finish]";
            string id;
            var page = SeedLiveCaret(app, window, section, "Diagram follows.", "", out id);
            var original = new XElement(page.Elements(OneNs + "Outline").Single());
            var edited = Commands.PasteSelection(page, "```mermaid\n" + source + "\n```", placeCaret: true);
            Commands.CommitOutline(app, id, Commands.PageRevision(app, id), edited, original,
                delegate { Assert(window.CurrentPageId == id, "The active test page changed."); }, placeCaret: true);
            var stored = WaitForCaret(app, window, id, t =>
            {
                var paragraph = t.Parent;
                var previous = paragraph.ElementsBeforeSelf(OneNs + "OE").LastOrDefault();
                var next = paragraph.ElementsAfterSelf(OneNs + "OE").FirstOrDefault();
                return previous != null && previous.Element(OneNs + "Image") != null &&
                    RunsText(paragraph.Elements(OneNs + "T")) == "" &&
                    next != null && RunsText(next.Elements(OneNs + "T")) == Neighbor;
            });
            Assert(PageConverter.ReadDiagrams(stored).Values.Single().TrimEnd() == source,
                "The source of the terminal Mermaid diagram changed.");
            Console.WriteLine("PASS native editable paragraph caret immediately after a terminal Mermaid image and before the neighboring paragraph.");
        }

        private static string ExistingFixture(string evidence)
        {
            string knownRoot = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", "evidence"));
            string directory = Path.GetFullPath(evidence).TrimEnd(Path.DirectorySeparatorChar);
            Assert(String.Equals(directory, knownRoot, StringComparison.OrdinalIgnoreCase) ||
                directory.StartsWith(knownRoot + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase),
                "Resume requires a local MoreMarkdown test evidence directory.");
            for (var part = new DirectoryInfo(directory); part != null; part = part.Parent)
            {
                Assert((part.Attributes & FileAttributes.ReparsePoint) == 0, "A fixture directory is a reparse point.");
                if (String.Equals(part.FullName, knownRoot, StringComparison.OrdinalIgnoreCase)) break;
            }
            Assert(File.Exists(Path.Combine(directory, "Live-equation-paste.txt")) &&
                File.Exists(Path.Combine(directory, "Live-native-math-shapes.xml")), "The directory has no full desktop fixture evidence.");
            string marker = Path.Combine(directory, "Live-roundtrip-fixture.txt");
            string name = File.Exists(marker) ? File.ReadAllText(marker).Trim() :
                Directory.EnumerateDirectories(directory, "Disposable-*")
                    .Select(p => new FileInfo(Path.Combine(p, "Roundtrip.one")))
                    .Where(f => f.Exists && Regex.IsMatch(f.Directory.Name, @"^Disposable-[0-9a-f]{32}$"))
                    .OrderByDescending(f => f.LastWriteTimeUtc).Select(f => f.Directory.Name).FirstOrDefault();
            Assert(name != null && Regex.IsMatch(name, @"^Disposable-[0-9a-f]{32}$"), "No generated round-trip notebook was identified.");
            var folder = new DirectoryInfo(Path.Combine(directory, name));
            Assert(folder.Exists && (folder.Attributes & FileAttributes.ReparsePoint) == 0, "Invalid generated notebook folder.");
            foreach (string section in new[] { "Paste.one", "Roundtrip.one" })
            {
                var file = new FileInfo(Path.Combine(folder.FullName, section));
                Assert(file.Exists && (file.Attributes & FileAttributes.ReparsePoint) == 0, "A generated fixture section is unavailable.");
            }
            return folder.FullName;
        }

        private static bool HasEditedFixture(XElement page)
        {
            var runs = page.Descendants(OneNs + "T").Select(t => t.Value).ToArray();
            var diagrams = PageConverter.ReadDiagrams(page);
            return runs.Any(t => t.Contains(Prefix)) && runs.Any(t => t.Contains(Suffix)) &&
                runs.Any(t => t.Contains(Neighbor)) && diagrams.Count == 1 && diagrams.Values.Single().Contains(EditedBranch);
        }

        private static void VerifyReopened(One.Application app, One.Window window, string folder, string evidence, ref string book)
        {
            string stage = "open-notebook";
            string section = null;
            bool navigated = false;
            var timer = Stopwatch.StartNew();
            do
            {
                try
                {
                    if (book == null) app.OpenHierarchy(folder, "", out book, One.CreateFileType.cftNone);
                    stage = "locate-section";
                    string hierarchy;
                    app.OpenHierarchy("Roundtrip.one", book, out section, One.CreateFileType.cftNone);
                    if (!String.IsNullOrEmpty(section))
                    {
                        string parent;
                        app.GetHierarchyParent(section, out parent);
                        Assert(parent == book, "OneNote opened a section outside the private fixture.");
                        // Realize the section in the same window as the test. A just-reopened notebook can
                        // list its sections before its local page index is available.
                        if (!navigated) { stage = "activate-section"; window.NavigateTo(section, ""); navigated = true; }
                        stage = "list-pages";
                        app.GetHierarchy(section, One.HierarchyScope.hsPages, out hierarchy, One.XMLSchema.xs2013);
                        var sectionXml = XElement.Parse(hierarchy).DescendantsAndSelf(OneNs + "Section")
                            .SingleOrDefault(s => (string)s.Attribute("ID") == section);
                        Assert(sectionXml != null,
                            "OneNote returned a different section hierarchy.");
                        foreach (var p in sectionXml.Elements(OneNs + "Page"))
                        {
                            stage = "read-fixture";
                            var stored = Read(app, (string)p.Attribute("ID"));
                            if (!HasEditedFixture(stored)) continue;
                            CheckResult(stored, evidence, "Live-roundtrip");
                            Console.WriteLine("PASS verified edited fixture after reopening from disk and exporting Markdown.");
                            return;
                        }
                    }
                }
                catch (COMException e)
                {
                    if (e.ErrorCode != unchecked((int)0x8004201D)) throw;
                }
                Thread.Sleep(200);
            } while (timer.ElapsedMilliseconds < 20000);
            throw new InvalidDataException("Timed out waiting for the reopened disposable section. stage=" + stage +
                " sectionFound=" + !String.IsNullOrEmpty(section) + " navigated=" + navigated);
        }

        private static void WaitForWrittenFixture(One.Application app, string id)
        {
            var timer = Stopwatch.StartNew();
            do
            {
                try { if (HasEditedFixture(Read(app, id))) return; }
                catch (COMException e) { if (e.ErrorCode != unchecked((int)0x8004201D)) throw; }
                Thread.Sleep(150);
            } while (timer.ElapsedMilliseconds < 5000);
            throw new InvalidDataException("Timed out waiting for the edited fixture before closing.");
        }

        // An ordinary live run writes a new private notebook. Resume reads the previously written fixture.
        private static void Live(string fixture, string evidence, bool mathOnly, bool reopenOnly)
        {
            string folder = reopenOnly ? ExistingFixture(evidence) : Path.Combine(evidence, "Disposable-" + Guid.NewGuid().ToString("N"));
            One.Application app = null;
            One.Windows windows = null;
            One.Window window = null;
            string book = null, previousPage = null, previousNotebook = null;
            try
            {
                app = new One.Application();
                windows = app.Windows;
                window = windows.CurrentWindow;
                previousPage = window.CurrentPageId;
                previousNotebook = window.CurrentNotebookId;
                Assert(!String.IsNullOrEmpty(previousPage), "Open a OneNote page before the live test.");
                window.Active = true;
                if (reopenOnly) { VerifyReopened(app, window, folder, evidence, ref book); return; }
                app.OpenHierarchy(folder, "", out book, One.CreateFileType.cftNotebook);
                string section, id;
                app.OpenHierarchy("Paste.one", book, out section, One.CreateFileType.cftSection);
                LiveEquationPaste(app, window, section);
                File.WriteAllLines(Path.Combine(evidence, "Live-equation-paste.txt"), new[] {
                    "engine=" + typeof(Commands).Assembly.ManifestModule.ModuleVersionId.ToString("N"),
                    "PASS stale write rejected, target revalidated, one guarded write accepted.",
                    "PASS native MathML x squared, prefix, suffix, and neighboring paragraph read back from OneNote.",
                    "PASS native collapsed caret after the equation and period, before the original suffix."
                });
                if (mathOnly) return;
                LiveTerminalDiagram(app, window, section);
                app.OpenHierarchy("Roundtrip.one", book, out section, One.CreateFileType.cftSection);
                app.CreateNewPage(section, out id, One.NewPageStyle.npsBlankPageWithTitle);
                // The fixture carries a synthetic caret. The live test exercises persistence, not UI selection.
                var model = Seed();
                Commands.PasteSelection(model, fixture);
                var outline = new XElement(model.Element(OneNs + "Outline"));
                outline.Attribute("objectID").Remove();
                foreach (var attr in outline.DescendantsAndSelf().Attributes("selected").ToList()) attr.Remove();
                var delta = new XElement(OneNs + "Page", new XAttribute("ID", id), outline);
                app.UpdatePageContent(delta.ToString(SaveOptions.DisableFormatting), DateTime.MinValue, One.XMLSchema.xs2013, false);
                string revision = Commands.PageRevision(app, id);
                var stored = Read(app, id);
                var updated = stored.Elements(OneNs + "Outline").Single(x => x.Descendants(OneNs + "Image").Any());
                var original = new XElement(updated);
                // Capture the generated fixture's actual equation markup for an offline regression if Office normalizes it.
                new XElement("fixture", updated.Descendants(OneNs + "T").Where(t => t.Value.IndexOf("math", StringComparison.OrdinalIgnoreCase) >= 0)
                    .Select(t => new XElement("run", t.Value))).Save(Path.Combine(evidence, "Live-equation-runs.xml"));
                EditBoth(stored, evidence);
                Commands.CommitOutline(app, id, revision, updated, original, delegate {
                    Assert(Commands.PageRevision(app, id) == revision, "The disposable round-trip target changed before writing.");
                });
                WaitForWrittenFixture(app, id);
                File.WriteAllText(Path.Combine(evidence, "Live-roundtrip-fixture.txt"), Path.GetFileName(folder));
                if (window.CurrentNotebookId == book) window.NavigateTo(previousPage, "");
                app.CloseNotebook(book, false);
                book = null;
                VerifyReopened(app, window, folder, evidence, ref book);
                Console.WriteLine("PASS live desktop OneNote storage, close, reopen, and export in a disposable notebook.");
            }
            finally
            {
                if (app != null)
                {
                    try
                    {
                        if (book != null && window != null && previousPage != null && window.CurrentNotebookId == book)
                            window.NavigateTo(previousPage, "");
                    }
                    finally
                    {
                        try { if (book != null && book != previousNotebook) app.CloseNotebook(book, false); }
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
}
