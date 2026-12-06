using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using System.Xml.Linq;
using One = Microsoft.Office.Interop.OneNote;

internal static class NativeCaretProbe
{
    private static readonly XNamespace Ns = "http://schemas.microsoft.com/office/onenote/2013/onenote";
    private const string Prefix = "Left", Added = "INSERTED", Suffix = "Right";
    private static StreamWriter log;

    private static void Record(string line) { Console.WriteLine(line); log.WriteLine(line); }
    private static string Visible(string html) { return HttpUtility.HtmlDecode(Regex.Replace(html, "<[^>]*>", "")); }
    private static XElement Run(string html) { return new XElement(Ns + "T", new XCData(html)); }

    private static XElement Read(One.Application app, string id)
    {
        string xml;
        app.GetPageContent(id, out xml, One.PageInfo.piSelection, One.XMLSchema.xs2013);
        var page = XElement.Parse(xml, LoadOptions.PreserveWhitespace);
        if (page.Name != Ns + "Page" || (string)page.Attribute("ID") != id) throw new InvalidDataException();
        return page;
    }

    private static void Write(One.Application app, string id, XElement outline)
    {
        var page = new XElement(Ns + "Page", new XAttribute("ID", id), new XElement(outline));
        app.UpdatePageContent(page.ToString(SaveOptions.DisableFormatting), DateTime.MinValue, One.XMLSchema.xs2013, false);
    }

    // Report the native selected span, never infer an offset merely from unchanged visible text.
    private static string Spot(XElement page, string pid, bool inserted)
    {
        var para = page.Descendants(Ns + "OE").SingleOrDefault(e => (string)e.Attribute("objectID") == pid);
        if (para == null) return "missing";
        var runs = para.Elements(Ns + "T").ToArray();
        string prefix = inserted ? Prefix + Added : Prefix;
        if (String.Concat(runs.Select(t => Visible(t.Value))) != prefix + Suffix) return "content-changed";
        var marked = runs.Where(t => (string)t.Attribute("selected") == "all").ToArray();
        if (marked.Length != 1) return marked.Length == 0 ? "none" : "multiple";
        if (Visible(marked[0].Value) != "") return "range";
        string left = String.Concat(runs.TakeWhile(t => t != marked[0]).Select(t => Visible(t.Value)));
        string right = String.Concat(runs.SkipWhile(t => t != marked[0]).Skip(1).Select(t => Visible(t.Value)));
        if (left == prefix && right == Suffix) return "target";
        return left.Length == 0 ? "start" : right.Length == 0 ? "end" : "other";
    }

    private static string Poll(One.Application app, One.Window window, string id, string pid)
    {
        var timer = Stopwatch.StartNew();
        string state;
        do
        {
            if (window.CurrentPageId != id) throw new InvalidOperationException("Active page changed.");
            state = Spot(Read(app, id), pid, true);
            if (state == "target") return state;
            Thread.Sleep(60);
        } while (timer.ElapsedMilliseconds < 900);
        return state;
    }

    private static bool Probe(One.Application app, One.Window window, string section, string variant,
        bool separate, bool parents, string markerHtml)
    {
        string id, parent;
        app.CreateNewPage(section, out id, One.NewPageStyle.npsBlankPageWithTitle);
        app.GetHierarchyParent(id, out parent);
        if (String.IsNullOrEmpty(section) || parent != section) throw new InvalidOperationException();
        Write(app, id, new XElement(Ns + "Outline", new XElement(Ns + "OEChildren",
            new XElement(Ns + "OE", Run(Prefix + Suffix)))));
        var outline = Read(app, id).Elements(Ns + "Outline").Single();
        string pid = (string)outline.Descendants(Ns + "OE").Single().Attribute("objectID");
        if (String.IsNullOrEmpty(pid)) throw new InvalidDataException();
        window.NavigateTo(id, pid);
        var entered = Stopwatch.StartNew();
        while (window.CurrentPageId != id && entered.ElapsedMilliseconds < 1500) Thread.Sleep(50);
        if (window.CurrentPageId != id) throw new InvalidOperationException();
        if (separate)
        {
            outline.Descendants(Ns + "OE").Single().ReplaceNodes(Run(Prefix + Added + Suffix));
            Write(app, id, outline);
        }
        var page = Read(app, id);
        string before = Spot(page, pid, separate);
        outline = page.Elements(Ns + "Outline").Single();
        outline.DescendantsAndSelf().Attributes("selected").Remove();
        var para = outline.Descendants(Ns + "OE").Single();
        var caret = Run(markerHtml);
        if (variant != "unmarked") caret.SetAttributeValue("selected", "all");
        if (parents)
        {
            para.SetAttributeValue("selected", "partial");
            outline.SetAttributeValue("selected", "partial");
        }
        para.ReplaceNodes(Run(Prefix + Added), caret, Run(Suffix));
        Write(app, id, outline);
        string after = Poll(app, window, id, pid);
        bool proved = after == "target" && (!separate || before != "target");
        Record("variant=" + variant + " before=" + before + " after=" + after + " changed-to-target=" + proved);
        return proved;
    }

    [STAThread]
    public static int Main()
    {
        string evidence = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\..\evidence"));
        Directory.CreateDirectory(evidence);
        using (log = new StreamWriter(Path.Combine(evidence, "Native-Caret-Probe.txt"), false, new UTF8Encoding(false)))
        {
            log.AutoFlush = true;
            One.Application app = null;
            One.Windows windows = null;
            One.Window window = null;
            string previous = null, book = null;
            string stage = "start";
            bool ok = false;
            try
            {
                Record("MoreMarkdown disposable native caret probe");
                app = new One.Application(); windows = app.Windows; window = windows.CurrentWindow;
                previous = window.CurrentPageId;
                if (String.IsNullOrEmpty(previous)) throw new InvalidOperationException();
                stage = "isolated-notebook";
                string path = Path.Combine(evidence, "Disposable-caret-" + Guid.NewGuid().ToString("N"));
                if (Directory.Exists(path) || File.Exists(path)) throw new IOException();
                app.OpenHierarchy(path, "", out book, One.CreateFileType.cftNotebook);
                string section, parent;
                app.OpenHierarchy("Caret.one", book, out section, One.CreateFileType.cftSection);
                app.GetHierarchyParent(section, out parent);
                if (String.IsNullOrEmpty(book) || parent != book) throw new InvalidOperationException();
                window.Active = true;
                bool control = Probe(app, window, section, "unmarked", false, false, "");
                int successes = 0;
                foreach (var mode in new[] { "empty-run", "empty-run-parents", "empty-span", "styled-span", "separate-empty-run-parents", "separate-styled-span" })
                {
                    stage = mode;
                    string html = mode.Contains("styled-span") ? "<span style='font-family:Calibri'></span>" :
                        mode == "empty-span" ? "<span></span>" : "";
                    try { if (Probe(app, window, section, mode, mode.StartsWith("separate-"), mode.EndsWith("-parents"), html)) successes++; }
                    catch (COMException error) { Record("variant=" + mode + " hresult=0x" + error.ErrorCode.ToString("X8")); }
                }
                Record("observed=" + successes + " control-at-target=" + control);
                ok = true;
            }
            catch (Exception e) { Record("failed stage=" + stage + " hresult=0x" + e.HResult.ToString("X8")); }
            finally
            {
                try { if (window != null && previous != null && window.CurrentPageId != previous) window.NavigateTo(previous, ""); }
                catch (Exception e) { Record("failed stage=restore hresult=0x" + e.HResult.ToString("X8")); ok = false; }
                try { if (app != null && !String.IsNullOrEmpty(book)) app.CloseNotebook(book, false); }
                catch (Exception e) { Record("failed stage=close hresult=0x" + e.HResult.ToString("X8")); ok = false; }
                if (window != null) Marshal.ReleaseComObject(window);
                if (windows != null) Marshal.ReleaseComObject(windows);
                if (app != null) Marshal.ReleaseComObject(app);
            }
            return ok ? 0 : 1;
        }
    }
}
