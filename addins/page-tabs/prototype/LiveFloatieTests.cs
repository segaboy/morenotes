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
        internal bool FailExport;
        internal FloatieWebArchive Canvas;
        internal int Captures;
        public FloatieWebArchive ReadCanvas(SavedPage page, string xml, Color paper) { Captures++; return Canvas; }
        internal int Archives;
        internal string LastArchive;
        public void PublishArchive(SavedPage page, string path)
        {
            if (page.Id != "b/1") throw new InvalidOperationException("Unexpected archive source.");
            if (FailExport) throw new IOException("Synthetic export failure.");
            File.WriteAllText(path, "MIME-Version: 1.0\r\nContent-Type: text/html; charset=utf-8\r\n\r\n<html><body style='background:white;color:black'><p id='title' style='color:black'>Dashboard</p><p id='accent' style='color:#174877'>Heading</p><mark id='highlight' style='background:yellow;color:black'>Selected</mark></body></html>");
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
            " && accent " + (dark ? "!==" : "===") + " 'rgb(23, 72, 119)' && h.color==='rgb(0, 0, 0)'" +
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
        string dir=Directory.CreateDirectory(Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N"))).FullName;
        try
        {
            string file=Path.Combine(dir,"working-set.xml");
            var store=new SessionStore(file);
            var pages=new Source { FloatieXml = sample };
            var paper = Color.FromArgb(32, 31, 30);
            pages.FloatiePaper = (p, revision, declared, save) => paper;
            int exports = 0;
            pages.FloatiePublisher = (p, path) => exports++;
            pages.Navigate("a/1");
            using(var frame=new Form {ShowInTaskbar=false,StartPosition=FormStartPosition.Manual,
                Location=new Point(-16000,-16000),ClientSize=new Size(1000,400)})
            using(var strip=new PageStrip(frame.Handle,pages,delegate{},e=>{throw e;},store))
            {
                frame.Show();
                strip.Attach(new Rectangle(0,0,1000,HostChrome.StripHeight(96)));
                strip.RestoreOrSeed();
                var tools=strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l=>l.Text=="Tools");
                var ring=tools.Controls.OfType<FloatiePicker>().Single(p=>!p.Live);
                var triangle=tools.Controls.OfType<FloatiePicker>().Single(p=>p.Live);
                foreach(var picker in new[]{ring,triangle,triangle})
                {
                    FloatieTests.Click(picker,processEvents:false);
                    PrototypeTests.PickWorkshopPage(picker.Choices.Items,"b/1");
                }
                var saved=new SessionStore(file).Read();
                Check(saved.Floaties.Single().Id=="b/1" && saved.LiveFloaties.Single().Id=="b/1","independent persistence and deduplication");
                var livePin=tools.Controls.OfType<FloatiePageButton>().Single(i=>i.Live && i.Tag is SavedPage);
                var pin=tools.Controls.OfType<FloatiePageButton>().Single(i=>!i.Live && i.Tag is SavedPage);
                Check(livePin.Right==triangle.Left && triangle.Right==ring.Left && triangle.Size==ring.Size,"pair alignment");
                FloatieTests.Click(pin);
                var balloon = Application.OpenForms.OfType<FloatieViewer>().Single();
                var anchor = pin.RectangleToScreen(pin.ClientRectangle);
                Check(balloon.Top == anchor.Bottom && balloon.Left + balloon.PointerTip.X == anchor.Left + anchor.Width / 2 &&
                    balloon.OpenTabButton != null && !balloon.ShowInTaskbar &&
                    balloon.Archive != null && pages.Current == "a/1" && strip.TabCount == 1 && exports == 0 && pages.FloatieBinaryReads == 0,
                    "live pin did not open an anchored page balloon in place");
                CheckArchive(balloon, pages, paper, true);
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
                pages.FailExport = true;
                FloatieTests.Click(pin);
                balloon = Application.OpenForms.OfType<FloatieViewer>().Single();
                WaitFor(() => balloon.Viewport != null);
                Check(balloon.Archive == null && balloon.OpenTabButton != null && pages.FloatieBinaryReads == 1, "read-only fallback");
                pages.FailExport = false;
                Check(pages.Captures == 0 && exports == 0, "the life ring requested a screen capture or print export");
                FloatieTests.Click(livePin);
                var preview = Application.OpenForms.OfType<FloatieViewer>().Single();
                WaitFor(() => preview.RenderMode.Text == "HTML fallback");
                Check(balloon.IsDisposed && pages.Captures == 1 && exports == 0, "triangle fallback did not open the full HTML page");
                preview.Close();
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
                FloatieTests.Click(livePin);
                var native = Application.OpenForms.OfType<FloatieViewer>().Single();
                WaitFor(() => native.RenderMode.Text == "OneNote canvas" || native.Archive == null);
                Check(native.Archive != null && pages.Archives == archCount && exports == 0, "triangle ignored the native drawing");
                var selected = Script(native.Archive.Browser.ExecuteScriptAsync("(()=>{const p=document.querySelector('p');const r=document.createRange();r.selectNodeContents(p);const s=getSelection();s.removeAllRanges();s.addRange(r);const d=new DataTransfer();document.dispatchEvent(new ClipboardEvent('copy',{clipboardData:d,bubbles:true,cancelable:true}));return d.getData('text/plain')==='Canvas <sample>' && document.images[0].naturalWidth===180;})()"));
                Check(selected == "true", "native image or plain-text copy failed");
                native.Close();
                pages.Canvas = FloatieCanvas.MakeArchive(new byte[]{0}, new Size(5,5),
                    new[]{new Rectangle(0,0,5,5)}, new[]{"Test"}, Color.White, 96);
                FloatieTests.Click(livePin);
                native = Application.OpenForms.OfType<FloatieViewer>().Single();
                WaitFor(() => native.RenderMode.Text == "HTML fallback" || native.Archive == null);
                Check(native.Archive != null && !native.Archive.Browser.CoreWebView2.Settings.IsScriptEnabled &&
                    pages.Archives == archCount + 1, "a failed canvas drawing did not recover to the isolated HTML export");
                FloatieTests.Click(pin);
                Check(native.IsDisposed && Application.OpenForms.OfType<FloatieViewer>().Single().RenderMode == null,
                    "switching back to the normal HTML Floatie");
                FloatieTests.Click(livePin,right:true,processEvents:false);
                livePin.ContextMenuStrip.Items.Cast<ToolStripItem>().Single(i=>i.Text=="Remove Floatie").PerformClick();
                Check(!store.Read().LiveFloaties.Any() && store.Read().Floaties.Single().Id=="b/1","removed both modes");
                store.Change(s=>{
                    for (int i=0;i<30;i++) s.LiveFloaties.Add(new SavedPage("ref/"+i,"Page "+i,""));
                    return true;
                });
                strip.OpenPageInNewTab("a/1");
                foreach (int width in new[]{420,340,302})
                {
                    strip.Attach(new Rectangle(0,0,width,HostChrome.StripHeight(96)+strip.ExtraFloatieHeight(width,96,false)));
                    Application.DoEvents();
                    var buttons=tools.Controls.OfType<FloatiePageButton>().ToArray();
                    Check(buttons.Length==33 && triangle.Right==ring.Left && triangle.Top==ring.Top &&
                        buttons.All(b=>b.Visible && tools.ClientRectangle.Contains(b.Bounds)) &&
                        buttons.Select(b=>b.Bounds).Distinct().Count()==33,"narrow shelf at "+width+" count="+buttons.Length+" bounds="+tools.ClientRectangle+" triangle="+triangle.Bounds+" ring="+ring.Bounds+" hidden="+buttons.Count(b=>!b.Visible));
                }
            }
            Console.WriteLine("PASS default HTML Floaties, experimental canvas selection and copy, HTML recovery, separate pins and open-in-tab pill.");
        }
        finally { Directory.Delete(dir,true); }
    }
}
