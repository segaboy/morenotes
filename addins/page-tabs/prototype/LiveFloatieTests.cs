using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using Wpf = System.Windows;
using Controls = System.Windows.Controls;
using System.Windows.Forms;

internal static class LiveFloatieTests
{
    sealed class Source : PrototypeTests.TestPages, ILiveFloatiePages
    {
        internal bool FailCapture, FailExport;
        internal FloatieWebArchive Canvas;
        internal int Captures;
        internal string LastCapture;
        public FloatieWebArchive ReadCanvas(SavedPage page, string xml, Color paper)
        {
            Captures++;
            LastCapture = page.Id;
            if (FailCapture) throw new System.Runtime.InteropServices.COMException("Synthetic capture failure.");
            return Canvas;
        }
        internal int Archives;
        internal string LastArchive;
        public void PublishArchive(SavedPage page, string path)
        {
            if (page.Id != "b/1" && page.Id != "legacy/1") throw new InvalidOperationException("Unexpected archive source.");
            if (FailExport) throw new IOException("Synthetic export failure.");
            File.WriteAllText(path, "MIME-Version: 1.0\r\nContent-Type: text/html; charset=utf-8\r\n\r\n" +
                "<html><head><meta name='ProgId' content='OneNote.File'></head>" +
                "<body style='background:white;color:black;font-family:Aptos'><div><p id='title' style='color:black'>Dashboard</p>" +
                "<p id='accent' style='color:#103862'>Heading</p><mark id='highlight' style='background:yellow;color:black'>Selected</mark>" +
                "<p>Created with OneNote.</p><p id='end' style='margin-top:1600px'>Last paragraph</p></div>" +
                "<div><p>&nbsp;</p><p style='font-size:9pt'>Created with OneNote.</p></div></body></html>");
            Archives++;
            LastArchive = path;
        }
        public SavedPage ResolveLive(SavedPage page) { return page; }
    }
    static void Check(bool ok,string reason) { if (!ok) throw new Exception("Live Floatie: "+reason); }

    private static void ClickButton(Controls.Button button)
    {
        button.RaiseEvent(new Wpf.RoutedEventArgs(Controls.Button.ClickEvent, button));
    }

    private static void WaitFor(Func<bool> ready)
    {
        var timer = System.Diagnostics.Stopwatch.StartNew();
        while (!ready())
        {
            if (timer.Elapsed.TotalSeconds >= 25) throw new TimeoutException("The Floatie archive did not load.");
            Application.DoEvents();
            System.Threading.Thread.Sleep(10);
        }
    }

    private static string Script(Task<string> result)
    {
        WaitFor(() => result.IsCompleted);
        return result.GetAwaiter().GetResult();
    }

    private static void CheckArchive(FloatieViewer balloon, Source pages, Color paper, bool dark)
    {
        var archive = balloon.Archive;
        Check(archive != null && archive.Children.Count == 1 && archive.Children[0] == archive.Browser,
            "the page should occupy the whole area below the path pill");
        var view = archive.Browser;
        WaitFor(() => balloon.Archive == null || (view.CoreWebView2 != null && view.Source != null &&
            view.Source.Scheme == "https" && view.IsVisible &&
            Script(view.ExecuteScriptAsync("!!document.documentElement.style.colorScheme")) == "true"));
        Check(balloon.Archive != null, "browser fell back while loading the exported page");
        var expected = String.Format("rgb({0}, {1}, {2})", paper.R, paper.G, paper.B);
        string checks = "(()=>{const css = x => getComputedStyle(x);" +
            "const title = document.getElementById('title'), accent = css(document.getElementById('accent')).color;" +
            "const h = css(document.getElementById('highlight'));" +
            "const range=document.createRange();range.selectNodeContents(title);const s=getSelection();s.removeAllRanges();s.addRange(range);" +
            "return css(document.body).backgroundColor === '" + expected + "' && css(document.documentElement).backgroundColor === '" + expected + "'" +
            " && css(title).color === '" + (dark ? "rgb(255, 255, 255)" : "rgb(0, 0, 0)") + "'" +
            " && css(document.documentElement).colorScheme.includes('" + (dark ? "dark" : "light") + "')" +
            " && accent " + (dark ? "!==" : "===") + " 'rgb(16, 56, 98)' && h.color==='rgb(0, 0, 0)'" +
            " && h.backgroundColor==='rgb(255, 255, 0)' && s.toString()==='Dashboard';})()";
        Check(Script(view.ExecuteScriptAsync(checks)) == "true", "page paper, readable ink, highlights or selection: " + expected);
        Check(view.DefaultBackgroundColor.ToArgb() == paper.ToArgb() && pages.Current == "a/1", "initial canvas or active page");
    }

    internal static void Run()
    {
        const string sample = "<Page ID='b/1' name='Dashboard'><Outline><OEChildren><OE><T>Fallback text</T></OE></OEChildren></Outline></Page>";
        var activeXml = System.Xml.Linq.XElement.Parse(sample);
        activeXml.SetAttributeValue("isCurrentlyViewed", true);
        var stamp = FloatieCanvas.ContentKey(activeXml);
        Check(stamp == FloatieCanvas.ContentKey(System.Xml.Linq.XElement.Parse(sample)), "leaving the page discarded its native view");
        activeXml.SetAttributeValue("lastModifiedTime", "new revision");
        Check(stamp != FloatieCanvas.ContentKey(activeXml), "edited page retained an old native view");
        Check(FloatieCanvas.Labels(activeXml).Single() == "Fallback text", "a single visible line is a valid canvas");
        var tagged = System.Xml.Linq.XElement.Parse("<Page><TagDef/><Outline><OEChildren><OE><Tag/><T>Pack lunch</T></OE></OEChildren></Outline></Page>");
        Check(FloatieCanvas.Labels(tagged).Single() == "Pack lunch", "a visible task was excluded from native capture");
        tagged.Add(new System.Xml.Linq.XElement("Image"));
        Check(FloatieCanvas.Labels(tagged) == null, "a partial capture would lose the image");
        string dir=Directory.CreateDirectory(Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N"))).FullName;
        try
        {
            string file=Path.Combine(dir,"working-set.xml");
            var store=new SessionStore(file);
            var pages=new Source { FloatieXml = sample };
            var paper = Color.FromArgb(32, 31, 30);
            // XPS would succeed if requested, including when the canvas or HTML export fails.
            int prints = 0;
            pages.FloatiePublisher = (p, path) => { prints++; FloatieFixedDocumentTests.WriteSample(path); };
            pages.Navigate("a/1");
            using(var frame=new Form {ShowInTaskbar=false,StartPosition=FormStartPosition.Manual,
                Location=new Point(-16000,-16000),ClientSize=new Size(1000,400)})
            using(var strip=new PageStrip(frame.Handle,pages,delegate{},e=>{throw e;},store))
            {
                frame.Show();
                strip.Attach(new Rectangle(0,0,1000,HostChrome.StripHeight(96)));
                strip.RestoreOrSeed();
                var tools=strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l=>l.Text=="Tools");
                var ring = tools.Controls.OfType<FloatiePicker>().Single();
                for (int i = 0; i < 2; i++)
                {
                    FloatieTests.Click(ring, processEvents: false);
                    PrototypeTests.PickWorkshopPage(ring.Choices.Items, "b/1");
                }
                var saved = new SessionStore(file).Read();
                Check(saved.Floaties.Single().Id == "b/1", "adding the same page twice duplicated the pin");
                var pin = tools.Controls.OfType<FloatiePageButton>().Single(i => i.Tag is SavedPage);
                Check(pin.Right == ring.Left, "the pin should sit next to the life ring");
                paper = Color.FromArgb(51, 204, 51);
                // The XML has no color and the web export says white. Start without a saved observation.
                pages.FloatieXml = sample.Replace("<Outline>", "<PageSettings/><Outline>")
                    .Replace("<Page ", "<Page lastModifiedTime='green-revision' ");
                var resolver = new FloatiePaperResolver(() => pages.Current,
                    () => { throw new InvalidOperationException("Sampled another page's paper."); },
                    id => FloatiePaperExport.Read((path, format) => {
                        Check(id == "b/1" && format == Microsoft.Office.Interop.OneNote.PublishFormat.pfOneNote,
                            "expected the pinned page's native color export");
                        File.WriteAllBytes(path, FloatieOneStoreTests.TaggedPageExport(paper, 0xFE));
                    }));
                pages.FloatiePaper = resolver.Read;
                FloatieTests.Click(pin);
                var inactive = Application.OpenForms.OfType<FloatieViewer>().Single();
                CheckArchive(inactive, pages, paper, false);
                var remembered = store.Read().Floaties.Single();
                Check(remembered.PaperColor.ToArgb() == paper.ToArgb() && remembered.PaperRevision == "green-revision",
                    "native green paper was not saved on this pin");
                Check(Script(inactive.Archive.Browser.ExecuteScriptAsync(
                    "(()=>{const end=document.getElementById('end');end.scrollIntoView();" +
                    "const s=getSelection();s.selectAllChildren(document.body);" +
                    "return scrollY>0 && end.getBoundingClientRect().bottom<=innerHeight+1 && " +
                    "getComputedStyle(document.body).backgroundColor==='rgb(51, 204, 51)' && " +
                    "getComputedStyle(end).fontFamily.includes('Calibri') && " +
                    "s.toString().includes('Dashboard') && s.toString().includes('Created with OneNote.') && " +
                    "s.toString().trim().endsWith('Last paragraph')})()")) == "true",
                    "scrolling or selecting through the long green page failed");
                Check(pages.LastCapture == "b/1" && pages.Archives == 1 && prints == 0 &&
                    inactive.OpenTabButton != null && inactive.RenderMode.Text == "HTML fallback",
                    "an uncaptured inactive pin should use the continuous page export without printing");
                inactive.Close();
                pages.FloatieXml = sample;
                pages.FloatiePaper = (p, revision, declared, save) => paper;
                pages.FailCapture = true;
                paper = Color.FromArgb(32, 31, 30);
                FloatieTests.Click(pin);
                var balloon = Application.OpenForms.OfType<FloatieViewer>().Single();
                var anchor = pin.RectangleToScreen(pin.ClientRectangle);
                Check(balloon.Top == anchor.Bottom && balloon.Left + balloon.PointerTip.X == anchor.Left + anchor.Width / 2 &&
                    balloon.OpenTabButton != null && !balloon.ShowInTaskbar &&
                    balloon.Archive != null && pages.Current == "a/1" && strip.TabCount == 1 && pages.FloatieBinaryReads == 0,
                    "live pin did not open an anchored page balloon in place");
                CheckArchive(balloon, pages, paper, true);
                pages.FailCapture = false;
                var room = frame.RectangleToScreen(frame.ClientRectangle);
                var bottomAnchor = new Rectangle(room.Right - 35, room.Bottom - 25, 16, 16);
                balloon.Reanchor(room, bottomAnchor, true);
                Check(balloon.Bottom == bottomAnchor.Top && room.Contains(balloon.Bounds) &&
                    balloon.Left + balloon.PointerTip.X == bottomAnchor.Left + 8, "bottom-docked live pin");
                balloon.Reanchor(room, anchor, false);

                foreach (var lightPaper in new[] { Color.White, Color.FromArgb(236, 240, 229) })
                {
                    balloon.Close();
                    Check(!File.Exists(pages.LastArchive), "temporary archive remained on disk");
                    paper = lightPaper;
                    FloatieTests.Click(pin);
                    balloon = Application.OpenForms.OfType<FloatieViewer>().Single();
                    CheckArchive(balloon, pages, paper, false);
                }
                ClickButton(balloon.OpenTabButton);
                Check(balloon.IsDisposed && pages.Current == "b/1" && strip.TabCount == 2, "path pill did not open the selected page");
                int beforeVisit = pages.Captures, beforeExports = pages.Archives;
                // A transient miss during navigation gets a second chance after the page settles.
                WaitFor(() => { strip.RefreshActive(); return pages.Captures >= beforeVisit + 2; });
                Check(pages.LastCapture == "b/1" && pages.Current == "b/1" && pages.Archives == beforeExports &&
                    prints == 0 && pages.FloatieBinaryReads == 0, "visiting a pinned page did not prime its native view in place");
                pages.FailExport = true;
                FloatieTests.Click(pin);
                balloon = Application.OpenForms.OfType<FloatieViewer>().Single();
                WaitFor(() => balloon.Viewport != null);
                Check(balloon.Archive == null && balloon.OpenTabButton != null && pages.FloatieBinaryReads == 1, "read-only fallback");
                pages.FailExport = false;
                Check(pages.Captures > 0 && prints == 0, "a failed HTML export should fall back to text without printing");
                balloon.Close();
                int beforePin = pages.Captures;
                FloatieTests.Click(ring, processEvents: false);
                PrototypeTests.PickWorkshopPage(ring.Choices.Items, "b/1");
                WaitFor(() => pages.Captures > beforePin);
                Check(pages.LastCapture == "b/1", "pinning a visible page did not prime its canvas");
                byte[] png;
                using (var bmp = new Bitmap(180, 32))
                using (var stream = new MemoryStream())
                {
                    using (var g = Graphics.FromImage(bmp)) g.Clear(Color.White);
                    bmp.Save(stream, System.Drawing.Imaging.ImageFormat.Png);
                    png = stream.ToArray();
                }
                pages.Canvas = FloatieCanvas.MakeArchive(png, new Size(180,32), new[]{new Rectangle(2,2,125,22)},
                    new[]{"Canvas <sample>"}, Color.White, 96);
                int archCount = pages.Archives;
                FloatieTests.Click(pin);
                var native = Application.OpenForms.OfType<FloatieViewer>().Single();
                WaitFor(() => native.RenderMode.Text == "OneNote canvas" || native.Archive == null);
                Check(native.Archive != null && pages.Archives == archCount && prints == 0, "the life ring ignored the native drawing");
                var selected = Script(native.Archive.Browser.ExecuteScriptAsync("(()=>{const p=document.querySelector('p');const r=document.createRange();r.selectNodeContents(p);const s=getSelection();s.removeAllRanges();s.addRange(r);const d=new DataTransfer();document.dispatchEvent(new ClipboardEvent('copy',{clipboardData:d,bubbles:true,cancelable:true}));return d.getData('text/plain')==='Canvas <sample>' && document.images[0].naturalWidth===180;})()"));
                Check(selected == "true", "native image or plain-text copy failed");
                native.Close();
                pages.Canvas = FloatieCanvas.MakeArchive(new byte[]{0}, new Size(5,5),
                    new[]{new Rectangle(0,0,5,5)}, new[]{"Test"}, Color.White, 96);
                FloatieTests.Click(pin);
                native = Application.OpenForms.OfType<FloatieViewer>().Single();
                WaitFor(() => native.RenderMode.Text == "HTML fallback" || native.Archive == null);
                Check(native.Archive != null && !native.Archive.Browser.CoreWebView2.Settings.IsScriptEnabled &&
                    pages.Archives == archCount + 1 && prints == 0, "a failed canvas drawing did not recover to the isolated HTML export");
                native.Close();
                // Import a version-five working set from the two-button trial, including a duplicate.
                var old = System.Xml.Linq.XElement.Load(file);
                var normal = old.Element("floaties").Elements("page").Single();
                normal.SetAttributeValue("emoji", "⭐");
                var duplicate = new System.Xml.Linq.XElement(normal);
                duplicate.SetAttributeValue("emoji", "🐟");
                old.Element("floaties").Add(new System.Xml.Linq.XElement("live", duplicate,
                    new SavedPage("legacy/1", "Legacy pin", "", floatieEmoji: "🚲").ToXml(true)));
                old.Save(file);
                var migrated = store.Read();
                Check(migrated.Floaties.Select(p => p.Id).SequenceEqual(new[] { "b/1", "legacy/1" }) &&
                    migrated.Floaties[0].FloatieEmoji == "⭐" && migrated.Floaties[1].FloatieEmoji == "🚲" &&
                    !System.Xml.Linq.XElement.Load(file).Element("floaties").Elements("live").Any(),
                    "legacy pins or their icons were lost, reordered or duplicated");
                store.Change(s => {
                    for (int i = 0; i < 30; i++) s.Floaties.Add(new SavedPage("ref/" + i, "Page " + i, ""));
                    return true;
                });
                strip.OpenPageInNewTab("a/1");
                var legacy = tools.Controls.OfType<FloatiePageButton>().Single(button => button.Tag is SavedPage && ((SavedPage)button.Tag).Id == "legacy/1");
                pages.Canvas = FloatieCanvas.MakeArchive(png, new Size(180,32), new[]{new Rectangle(2,2,125,22)},
                    new[]{"Migrated pin"}, Color.White, 96);
                FloatieTests.Click(legacy);
                var restored = Application.OpenForms.OfType<FloatieViewer>().Single();
                WaitFor(() => restored.RenderMode.Text == "OneNote canvas" || restored.Archive == null);
                Check(restored.Archive != null && pages.LastCapture == "legacy/1" && pages.Current == "a/1" &&
                    prints == 0, "migrated pin lost its canvas renderer");
                restored.Close();
                foreach (int width in new[]{420,340,302})
                {
                    strip.Attach(new Rectangle(0,0,width,HostChrome.StripHeight(96)+strip.ExtraFloatieHeight(width,96,false)));
                    Application.DoEvents();
                    var buttons=tools.Controls.OfType<FloatiePageButton>().ToArray();
                    Check(buttons.Length == 33 && buttons.All(b => b.Visible && tools.ClientRectangle.Contains(b.Bounds)) &&
                        buttons.Select(b => b.Bounds).Distinct().Count() == 33,
                        "saved pins and the life ring overlap or leave the shelf at width " + width);
                }
            }
            Console.WriteLine("PASS one life-ring picker, native canvas retry, selection and copy, continuous green paper from native export, offline HTML and text fallback without XPS, open-in-tab pill and migrated triangle pins.");
        }
        finally { Directory.Delete(dir,true); }
    }
}
