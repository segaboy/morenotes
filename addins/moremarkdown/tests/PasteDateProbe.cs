using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using One = Microsoft.Office.Interop.OneNote;

internal static class PasteDateProbe
{
    private static readonly XNamespace Ns = "http://schemas.microsoft.com/office/onenote/2013/onenote";
    private const int Conflict = unchecked((int)0x80042010);
    private static StreamWriter log;
    private static string step;

    private static void Record(string message)
    {
        Console.WriteLine(message);
        log.WriteLine(message);
    }

    [STAThread]
    private static int Main(string[] args)
    {
        if (args.Length > 1) return 2;
        string evidence = args.Length == 1 ? args[0] :
            Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\..\evidence"));
        Directory.CreateDirectory(evidence);
        using (log = new StreamWriter(Path.Combine(evidence, "Paste-Date-Probe.txt"), false, new UTF8Encoding(false)))
        {
            log.AutoFlush = true;
            One.Application app = null;
            string book = null;
            bool ok = false;
            try
            {
                step = "open-isolated-notebook";
                string folder = Path.Combine(evidence, "Disposable-date-" + Guid.NewGuid().ToString("N"));
                if (Directory.Exists(folder) || File.Exists(folder)) throw new IOException();
                Record("MoreMarkdown disposable desktop date probe; sampled 1.5 seconds after each seed");
                app = new One.Application();
                app.OpenHierarchy(folder, "", out book, One.CreateFileType.cftNotebook);
                step = "create-isolated-section";
                string section;
                app.OpenHierarchy("Probe.one", book, out section, One.CreateFileType.cftSection);
                string parent;
                app.GetHierarchyParent(section, out parent);
                if (String.IsNullOrEmpty(book) || parent != book) throw new InvalidOperationException();
                int accepted = 0;
                bool controls = true;
                foreach (string mode in new[] { "hierarchy-utc", "hierarchy-local", "page-utc", "page-local", "stale", "ole-zero" })
                {
                    step = "probe-" + mode;
                    int hresult = Probe(app, section, mode);
                    if (mode == "stale") controls &= hresult == Conflict;
                    else if (mode == "ole-zero") controls &= hresult == 0;
                    else if (hresult == 0) accepted++;
                }
                Record("guarded-candidates-accepted=" + accepted + " controls=" + (controls ? "passed" : "failed"));
                ok = controls;
            }
            catch (Exception e) { Record("failed stage=" + step + " hresult=0x" + e.HResult.ToString("X8")); }
            finally
            {
                if (app != null)
                {
                    if (!String.IsNullOrEmpty(book))
                    {
                        try { app.CloseNotebook(book, false); }
                        catch (Exception e) { Record("failed stage=close-isolated-notebook hresult=0x" + e.HResult.ToString("X8")); ok = false; }
                    }
                    Marshal.FinalReleaseComObject(app);
                }
            }
            return ok ? 0 : 1;
        }
    }

    private static XElement Page(One.Application app, string id)
    {
        string xml;
        app.GetPageContent(id, out xml, One.PageInfo.piBasic, One.XMLSchema.xs2013);
        XElement page = XElement.Parse(xml);
        if (page.Name != Ns + "Page" || (string)page.Attribute("ID") != id) throw new InvalidOperationException();
        return page;
    }

    private static int Probe(One.Application app, string section, string mode)
    {
        string pageId, parent;
        app.CreateNewPage(section, out pageId, One.NewPageStyle.npsBlankPageWithTitle);
        app.GetHierarchyParent(pageId, out parent);
        if (parent != section || String.IsNullOrEmpty(pageId)) throw new InvalidOperationException();
        var delta = new XElement(Ns + "Page", new XAttribute("ID", pageId), new XElement(Ns + "Outline",
            new XElement(Ns + "OEChildren", new XElement(Ns + "OE", new XElement(Ns + "T", new XCData("Seed paragraph."))))));
        app.UpdatePageContent(delta.ToString(SaveOptions.DisableFormatting), DateTime.MinValue, One.XMLSchema.xs2013, false);
        // A page stamped on read can otherwise match its hierarchy entry when read directly after seeding.
        System.Threading.Thread.Sleep(1500);
        string hierarchy;
        app.GetHierarchy(pageId, One.HierarchyScope.hsSelf, out hierarchy, One.XMLSchema.xs2013);
        var hierarchyPage = XElement.Parse(hierarchy).DescendantsAndSelf(Ns + "Page").Single(item => (string)item.Attribute("ID") == pageId);
        var page = Page(app, pageId);
        var outline = page.Elements(Ns + "Outline").Single();
        var run = outline.Descendants(Ns + "T").Single();
        if (!run.Value.Contains("Seed paragraph.") || String.IsNullOrEmpty((string)outline.Attribute("objectID"))) throw new InvalidOperationException();
        run.ReplaceNodes(new XCData("Changed paragraph."));
        string h = (string)hierarchyPage.Attribute("lastModifiedTime");
        string p = (string)page.Attribute("lastModifiedTime");
        var hUtc = XmlConvert.ToDateTime(h, XmlDateTimeSerializationMode.Utc);
        var pUtc = XmlConvert.ToDateTime(p, XmlDateTimeSerializationMode.Utc);
        var expected = mode.StartsWith("page-", StringComparison.Ordinal) ? pUtc : hUtc;
        if (mode.EndsWith("-local", StringComparison.Ordinal)) expected = expected.ToLocalTime();
        if (mode == "stale") expected = hUtc.AddDays(-7);
        if (mode == "ole-zero") expected = DateTime.MinValue;
        int hr = 0;
        try
        {
            app.UpdatePageContent(new XElement(Ns + "Page", new XAttribute("ID", pageId), outline).ToString(SaveOptions.DisableFormatting),
                expected, One.XMLSchema.xs2013, false);
        }
        catch (COMException e) { hr = e.HResult; }
        var stored = Page(app, pageId).Elements(Ns + "Outline").Single().Descendants(Ns + "T").Single().Value;
        bool readback = stored.Contains(hr == 0 ? "Changed paragraph." : "Seed paragraph.");
        Record(String.Format(CultureInfo.InvariantCulture,
            "candidate={0} hresult=0x{1:X8} readback={2} hierarchy-fraction-digits={3} page-fraction-digits={4} page-minus-hierarchy-ms={5} local-offset-minutes={6}",
            mode, hr, readback ? "matched" : "mismatch", FractionDigits(h), FractionDigits(p),
            (pUtc - hUtc).TotalMilliseconds, TimeZoneInfo.Local.GetUtcOffset(hUtc).TotalMinutes));
        if (!readback) throw new InvalidOperationException();
        return hr;
    }

    private static int FractionDigits(string stamp)
    {
        int dot = stamp.IndexOf('.');
        return dot < 0 ? 0 : stamp.Skip(dot + 1).TakeWhile(Char.IsDigit).Count();
    }
}
