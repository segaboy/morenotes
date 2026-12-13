using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using System.Xml.Linq;
using Wpf = System.Windows;
using WpfControls = System.Windows.Controls;

internal static class FloatieTests
{
    private static void Check(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    internal static void Run()
    {
        NativePaperTests.Run();
        FloatiePaperExportTests.Run();
        FloatieOneStoreTests.Run();
        FloatieFixedDocumentTests.Run();
        CheckPaperResolver();
        CheckAnchorLimits();
        CheckPageColors();
        CheckPinnedFloatieLayout();
        CheckWrappedFloatieReservation();
        string path = Path.Combine(Path.GetTempPath(), "MoreTabs-floaties-" + Guid.NewGuid().ToString("N") + ".xml");
        try
        {
            ExerciseToolsFloaties(path, false);
            ExerciseToolsFloaties(path, true);
        }
        finally
        {
            File.Delete(path);
            File.Delete(path + ".lock");
        }
        Console.WriteLine("PASS Floaties: saved references, custom and automatic paper, inset callouts at both docks, scrolling, copying and opening a new active tab from the bookmark button.");
    }

    private static void CheckPaperResolver()
    {
        const string id = "ref", other = "other";
        var state = new WorkingSet();
        state.Floaties.Add(new SavedPage(id, "Reference", "onenote:#page-id={10000000-0000-0000-0000-000000000001}"));
        Func<SavedPage> reference = () => state.Floaties.Single();
        Action<Color, string> save = (color, stamp) => state.SetFloatiePaper(reference(), color, stamp);
        string current = other, lastExport = null;
        int samples = 0, exports = 0, now = 0;
        bool switchDuringSample = false;
        Color canvas = Color.LimeGreen;
        Color? exported = Color.SkyBlue;
        var resolver = new FloatiePaperResolver(() => current, delegate {
            samples++;
            if (switchDuringSample) current = other;
            return canvas;
        }, pageId => { lastExport = pageId; exports++; return exported; }, () => now);

        resolver.Observe(reference(), id, () => { throw new InvalidOperationException("An inactive page requested the active editor's revision."); }, save);
        Check(resolver.Read(reference(), "r0", Color.Empty, save) == exported && lastExport == id && samples == 0 && exports == 1,
            "An inactive page must export its own paper without sampling the active page.");
        current = id;
        resolver.Observe(reference(), id, () => "r1", save);
        current = other;
        Check(resolver.Read(reference(), "r1", Color.Empty, save) == canvas && samples == 1 && exports == 1,
            "An inactive reference did not reuse its own observed green paper at the same revision.");
        exported = null;
        Check(resolver.Read(reference(), "r2", Color.Empty, save) == canvas &&
            resolver.Read(reference(), "r2", Color.White, save) == canvas && exports == 3 && samples == 1,
            "An unavailable export after a text edit must retain the observed color and remain retryable.");
        exported = Color.SkyBlue;
        Check(resolver.Read(reference(), "r3", Color.Empty, save) == exported && reference().PaperColor == exported &&
            reference().PaperRevision == "r3" && exports == 4, "An updated export did not replace the saved observation.");

        // Both observation paths may outlive the editor selection while OneNote processes messages.
        current = id;
        switchDuringSample = true;
        resolver.Observe(reference(), id, () => "r4", save);
        Check(reference().PaperColor == exported && reference().PaperRevision == "r3",
            "A page switch during observation cached another page's color.");
        current = id;
        Check(resolver.Read(reference(), "r4", Color.Empty, save) == exported && current == other && exports == 5,
            "A page switch during a Floatie read leaked the editor color into the reference.");

        exported = null;
        switchDuringSample = false;
        // OneNote can issue a different runtime ID for the same saved hyperlink.
        current = "live-alias";
        resolver.Observe(reference(), current, () => "r5", save);
        Check(reference().Id == id && reference().PaperColor == canvas && reference().PaperRevision == "r5",
            "Observing the live ID did not save paper for the original Floatie.");
        canvas = Color.White;
        resolver.Observe(reference(), current, () => "r6", save);
        now += 100;
        resolver.Observe(reference(), current, () => "r6", save);
        Check(reference().PaperColor == Color.LimeGreen, "A transient Office background erased the saved paper.");
        now += 1000;
        resolver.Observe(reference(), current, () => "r6", save);
        Check(reference().PaperColor.IsEmpty, "A confirmed return to automatic paper retained the previous green.");
        current = other;
        Check(resolver.Read(reference(), "r6", Color.Empty, save).IsEmpty &&
            resolver.Read(reference(), "r6", Color.White, save) == Color.White,
            "Default or explicitly white paper must keep its own appearance when the reference has no observed color.");
        Check(resolver.Read(reference(), "r7", Color.Coral, save) == Color.Coral &&
            reference().PaperColor == Color.Coral && reference().PaperRevision == "r7",
            "An authored paper color did not replace the saved color of the page.");
        exported = Color.Empty;
        int beforeReset = exports;
        Check(resolver.Read(reference(), "r8", Color.White, save).IsEmpty && reference().PaperColor.IsEmpty &&
            resolver.Read(reference(), "r8", Color.White, save).IsEmpty && exports == beforeReset + 1,
            "A verified native automatic setting must clear a previous custom paper and follow Office.");
        exported = null;
        Check(resolver.Read(reference(), "r9", Color.Empty, save).IsEmpty, "An unready export invented a paper color.");
        exported = Color.Green;
        Check(resolver.Read(reference(), "r9", Color.Empty, save) == Color.Green, "An unavailable native export blocked a later read of the same revision.");
        current = id;
        canvas = Color.White;
        exported = Color.Orchid;
        var writes = new List<Color>();
        Action<Color, string> record = (color, stamp) => { writes.Add(color); save(color, stamp); };
        resolver.Read(reference(), "r10", Color.White, record);
        now += 1000;
        Check(resolver.Read(reference(), "r10", Color.White, record) == Color.Orchid &&
            writes.SequenceEqual(new[] { Color.Orchid }), "A neutral canvas erased the saved color before verifying the native paper.");
        canvas = Color.Orchid;
        resolver.Observe(reference(), current, () => "older-hierarchy-stamp", save);
        Check(reference().PaperRevision == "r10", "A matching observation replaced the page revision with a different hierarchy stamp.");
        Console.WriteLine("PASS page-specific Floatie paper observations, revision changes, editor switches and return to automatic.");
    }

    private static void CheckPageColors()
    {
        Color pink = Color.FromArgb(255, 204, 230);
        foreach (bool dark in new[] { false, true })
        {
            var palette = new TabRenderer(dark ? Color.Black : Color.WhiteSmoke, 96, false, dark, MoreTabsTheme.NotebookColors);
            var page = new FloatieContent(PageXml(false, "#FFCCE6"), "", palette, dark);
            Check(page.Background.ToArgb() == pink.ToArgb() && page.Foreground.GetBrightness() < .45f,
                "A colored reference lost its stored pink background or legible text.");
            Color automatic = dark ? Color.FromArgb(32, 31, 30) : Color.White;
            foreach (string setting in new[] { "automatic", "none", null })
                Check(new FloatieContent(PageXml(false, setting), "", palette, dark).Background.ToArgb() == automatic.ToArgb(),
                    "An automatic reference did not follow the current Office canvas.");
            var opposite = dark ? Color.White : Color.Black;
            var explicitPaper = new FloatieContent(PageXml(false, dark ? "#ffffff" : "#000000"), "", palette, dark);
            Check(explicitPaper.Background.ToArgb() == opposite.ToArgb(), "An explicitly set page color was treated as automatic.");
        }
        var contrast = new TabRenderer(SystemColors.Window, 96, true, false, MoreTabsTheme.NotebookColors);
        var accessible = new FloatieContent(PageXml(false, "automatic"), "", contrast);
        Check(accessible.Background.ToArgb() == SystemColors.Window.ToArgb() &&
            accessible.Foreground.ToArgb() == SystemColors.WindowText.ToArgb(), "High-contrast Floaties lost the system page colors.");
        var colored = new FloatieContent(PageXml(false, "#FfCcE6"), "", contrast);
        Check(colored.Background.ToArgb() == pink.ToArgb() && colored.Foreground.GetBrightness() < .45f,
            "A custom page color must override the default canvas and still have readable text.");
        var notes = new StickyNotesTests.Session();
        using (var reference = new FloatieViewer(StickyNotes.Read(notes, StickyNotes.List(notes).Single()), "Sticky Note", contrast))
            Check(reference.OpenTabButton == null, "A Sticky Note exposed a OneNote page-tab action.");
    }

    private static void CheckAnchorLimits()
    {
        var host = new Rectangle(-930, 22, 610, 300);
        foreach (bool bottom in new[] { false, true })
        foreach (uint dpi in new uint[] { 96, 120, 144, 192 })
        {
            int tail = HostChrome.Px(8, dpi), bar = HostChrome.Px(17, dpi);
            var bars = new Size(bar, bar);
            var icon = new Rectangle(host.Right - 18, bottom ? host.Bottom - 30 : host.Top + 30, 16, 16);
            var fitted = FloatieViewer.Fit(host, icon, bottom, new Size(80, 45), bars, tail);
            Check(fitted.Size == new Size(80, 45) && fitted.Right == host.Right &&
                (bottom ? fitted.Bottom == icon.Top : fitted.Top == icon.Bottom),
                "A compact Floatie at the monitor's right edge lost its anchor or natural size.");
            var full = FloatieViewer.Fit(host, icon, bottom, new Size(700, 600), bars, tail);
            Check(full.Width == host.Width && host.Contains(full) && !icon.IntersectsWith(full) &&
                (bottom ? full.Top - host.Top : host.Bottom - full.Bottom) == tail,
                "A height-limited Floatie must leave its pointer depth clear at the far edge of OneNote.");
            var justOver = FloatieViewer.Fit(host, icon, bottom, new Size(80, full.Height + 1), bars, tail);
            Check(justOver.Width == 80 + bar && justOver.Height == full.Height,
                "The protected edge gap was missing from vertical scrollbar measurement.");
            icon.Y = bottom ? host.Top + tail : host.Bottom - icon.Height - tail;
            Check(FloatieViewer.Fit(host, icon, bottom, new Size(80, 45), bars, tail).IsEmpty,
                "A Floatie appeared when there was only enough room for the edge gap.");
        }
    }

    private static void CheckPinnedFloatieLayout()
    {
        var store = new SessionStore(null);
        const int total = 25;
        store.Change(s => {
            foreach (string id in new[] { "Bookmarks", "Back", "Forward", "Home", "NewNote" }) s.PlaceTool(id, true);
            for (int n = 1; n <= total; n++) s.Floaties.Add(new SavedPage("ref/" + n, "Reference " + n, ""));
            s.SetFloatieEmoji(s.Floaties[0], "\u2757");
            s.SetFloatieEmoji(s.Floaties[1], "\U0001F4A1");
            s.SetGroupColor(WorkingSet.ToolsGroupKey, Color.FromArgb(44, 50, 127));
            return true;
        });
        var source = new PrototypeTests.TestPages();
        source.Navigate("a/1");
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(800, 300) })
        using (var strip = new PageStrip(frame.Handle, source, delegate {}, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 800, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed();
            var tools = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == "Tools");
            var visible = tools.Controls.OfType<FloatiePageButton>().Where(b => b.Visible && b.Tag is SavedPage).OrderBy(b => b.Left).ToArray();
            var ring = tools.Controls.OfType<FloatiePicker>().Single();
            Check(visible.Length == total && visible.Last().Right == ring.Left && ring.Right == tools.Width - tools.Padding.Right,
                "An empty toolstrip must reserve space for every pinned Floatie and the right-aligned picker.");
            foreach (uint dpi in new uint[] { 96, 120, 144, 168, 192 })
            foreach (bool contrast in new[] { false, true })
            {
                strip.Attach(new Rectangle(0, 0, HostChrome.Px(800, dpi), HostChrome.StripHeight(dpi)));
                strip.ApplyAppearance(new HostChrome { Dpi = dpi, Surface = SystemColors.Window, HighContrast = contrast });
                CheckFloatieTargets(tools, total, true, 1);
                var mark = PaintedRows(visible[0]);
                var bulb = PaintedRows(visible[1]);
                foreach (var icon in new[] { visible[2], ring })
                {
                    var art = PaintedRows(icon);
                    Check(art.Top >= Math.Min(mark.Top, bulb.Top) - 1 && art.Top <= Math.Max(mark.Top, bulb.Top) + 1 &&
                        art.Bottom >= Math.Min(mark.Bottom, bulb.Bottom) - 1 && art.Bottom <= Math.Max(mark.Bottom, bulb.Bottom) + 1,
                        String.Format("{0} paints rows {1}..{2}, exclamation {3}..{4}, bulb {5}..{6} at {7} DPI (contrast={8}).",
                        icon.AccessibleName, art.Top, art.Bottom - 1, mark.Top, mark.Bottom - 1, bulb.Top, bulb.Bottom - 1, dpi, contrast));
                }
            }
            Console.WriteLine("PASS default Floatie page and picker artwork align with the exclamation and lightbulb at five scales in color and high contrast.");
            Check(!strip.OverflowButton.Visible && !strip.Items.OfType<ToolStripMenuItem>().Any(i => i.Text == "Floaties"),
                "Floaties must not force an overflow button at the right edge of the strip.");
        }
    }

    private static void CheckFloatieTargets(NotebookTabLabel tools, int count, bool showPicker, int minimumRows)
    {
        var pins = tools.Controls.OfType<FloatiePageButton>().Where(b => b.Tag is SavedPage).ToArray();
        var ring = tools.Controls.OfType<FloatiePicker>().Single();
        var buttons = pins.Concat(showPicker ? new[] { ring } : new FloatiePageButton[0]).ToArray();
        var cells = buttons.Select(b => b.Bounds).ToArray();
        Check(pins.Length == count && ring.Visible == showPicker && cells.Select(r => r.Top).Distinct().Count() >= minimumRows,
            "Tools lost a pinned Floatie, picker preference or wrapped row.");
        Check(cells.SequenceEqual(cells.OrderBy(r => r.Top).ThenBy(r => r.Left)), "Wrapping changed the order of the pinned Floaties.");
        foreach (var b in buttons)
        {
            var center = new Point(b.Left + b.Width / 2, b.Top + b.Height / 2);
            Check(b.Visible && tools.ClientRectangle.Contains(b.Bounds) && tools.GetChildAtPoint(center, GetChildAtPointSkip.Invisible) == b &&
                tools.Parent.ClientRectangle.Contains(new Rectangle(tools.Left + b.Left, tools.Top + b.Top, b.Width, b.Height)),
                "An icon was hidden, clipped or covered: " + b.AccessibleName + " " + b.Bounds + " in " + tools.Bounds + " caption " + tools.Parent.ClientRectangle + ", visible=" + b.Visible);
        }
        Check(cells.All(cell => cells.Count(cell.IntersectsWith) == 1) &&
            cells.Last().Right == tools.Width - tools.Padding.Right, "Floatie hit targets overlap or lost their right alignment.");
    }

    private static void CheckWrappedFloatieReservation()
    {
        var store = new SessionStore(null);
        var source = new PrototypeTests.TestPages();
        source.Navigate("a/1");
        store.Change(s => {
            foreach (var id in new[] { "Bookmarks", "Back", "Forward", "Home", "NewNote" }) s.PlaceTool(id, true);
            for (int i = 0; i < 20; i++) s.Floaties.Add(new SavedPage("pin/" + i, "Pin " + i, ""));
            s.Tabs.Add(new SavedTab("a/1", new SavedPage("a/1", "Dashboard", "")));
            return true;
        });
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(260, 480) })
        using (var ribbon = new Panel { Bounds = new Rectangle(0, 0, 260, 50) })
        using (var document = new Panel { Bounds = new Rectangle(0, 50, 260, 430) })
        using (var nav = new Panel { Dock = DockStyle.Top, Height = 32 })
        {
            frame.Controls.Add(ribbon);
            frame.Controls.Add(document);
            document.Controls.Add(nav);
            frame.Show();
            using (var layout = new NativeLayout(frame.Handle, document.Handle, ribbon.Handle, nav.Handle))
            using (var strip = new PageStrip(frame.Handle, source, delegate {}, e => { throw e; }, store))
            {
                layout.ExtraCaptionHeight = strip.ExtraFloatieHeight;
                var tools = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == "Tools");
                foreach (var bottom in new[] { false, true })
                {
                    var slot = layout.Reserve(false, bottom);
                    strip.Attach(slot, layout);
                    CheckFloatieTargets(tools, 20, true, 2);
                    Check(layout.StillReserved(slot) && slot.Height > HostChrome.StripHeight(layout.Dpi, true, bottom) &&
                        strip.Height > HostChrome.Px(16, layout.Dpi), "Wrapped Floaties must reserve height without covering the editor or toolstrip.");
                    Check(tools.Width - tools.Padding.Horizontal - tools.FloatieInset <
                        TextRenderer.MeasureText(tools.Text, tools.Font, Size.Empty, TextFormatFlags.NoPadding).Width,
                        "The Tools title must give way to pinned icons on a cramped strip.");
                    foreach (int width in new[] { 800, 260 })
                    {
                        frame.ClientSize = new Size(width, frame.ClientSize.Height);
                        ribbon.Width = document.Width = width;
                        var resized = layout.Reserve(false, resizing: true);
                        strip.FollowResize(resized, layout);
                        CheckFloatieTargets(tools, 20, true, width == 800 ? 1 : 2);
                        Check((resized.Height == HostChrome.StripHeight(layout.Dpi, true, bottom)) == (width == 800) &&
                            layout.StillReserved(resized), "Resizing must wrap and unwrap the shelf together with the editor reservation.");
                    }
                }
                PrototypeTests.Option(strip, "Toolbar buttons", "Add Floatie").PerformClick();
                CheckFloatieTargets(tools, 20, false, 2);
                store.Change(s => { s.Floaties.RemoveRange(3, 17); return true; });
                strip.RefreshActive();
                CheckFloatieTargets(tools, 3, false, 1);
                Check(strip.Host.Height == HostChrome.StripHeight(layout.Dpi, true, true) && layout.StillReserved(strip.Host.StripBounds),
                    "Removing pins must return the extra caption height to the editor.");
            }
        }
        Console.WriteLine("PASS direct pinned Floatie targets with every tool moved, wrapping at both docks and reclaiming editor space.");
    }

    private static Rectangle PaintedRows(FloatiePageButton icon)
    {
        Check(icon.Visible, "The alignment fixture requires a visible caption icon.");
        using (var image = new Bitmap(icon.Width, icon.Height))
        {
            icon.DrawToBitmap(image, icon.ClientRectangle);
            int top = image.Height, bottom = 0;
            for (int y = 0; y < image.Height; y++)
            {
                var background = image.GetPixel(0, y);
                for (int x = 1; x < image.Width; x++)
                {
                    var pixel = image.GetPixel(x, y);
                    if (Math.Max(Math.Abs(pixel.R - background.R), Math.Max(Math.Abs(pixel.G - background.G),
                        Math.Abs(pixel.B - background.B))) < 48) continue;
                    top = Math.Min(top, y);
                    bottom = y + 1;
                    break;
                }
            }
            Check(bottom > top, "No visible artwork in " + icon.AccessibleName);
            return Rectangle.FromLTRB(0, top, image.Width, bottom);
        }
    }

    private static void ExerciseToolsFloaties(string path, bool bottom)
    {
        var store = new SessionStore(path);
        var source = new PrototypeTests.TestPages();
        source.Navigate("a/1");
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(780, 370) })
        using (var ribbon = new Panel { Bounds = new Rectangle(0, 0, 780, 50) })
        using (var document = new Panel { Bounds = new Rectangle(0, 50, 780, 320) })
        using (var row = new Panel { Dock = DockStyle.Top, Height = 32 })
        {
            frame.Controls.Add(ribbon);
            frame.Controls.Add(document);
            document.Controls.Add(row);
            frame.Show();
            using (var layout = new NativeLayout(frame.Handle, document.Handle, ribbon.Handle, row.Handle))
            using (var strip = new PageStrip(frame.Handle, source, delegate {}, e => { throw e; }, store,
                () => StickyNotes.List(new StickyNotesTests.Session())))
            {
                strip.Attach(layout.Reserve(false, bottom), layout);
                strip.RestoreOrSeed();
                string active = strip.ActiveTabKey;
                int navigations = 0;
                source.DuringNavigation = delegate { navigations++; };
                var tools = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == "Tools");
                Func<NotebookTabLabel> pinned = () => strip.Host.Captions.Controls.OfType<NotebookTabLabel>()
                    .SingleOrDefault(l => l.Pinned && l.Visible);
                var picker = tools.Controls.OfType<FloatiePicker>().Single();
                Check(strip.AtBottom == bottom && tools.Visible && picker.Visible &&
                    picker.Right == tools.Width - tools.Padding.Right && tools.GetChildAtPoint(new Point(picker.Left + picker.Width / 2, picker.Height / 2)) == picker && pinned() == null && !store.Read().Tabs.Any(t => t.Pinned),
                    "The Tools ring must be available when the Pinned group is empty.");
                // Examine the click before an offscreen owner loses its popup to desktop activation.
                int beforePicker = store.Read().Floaties.Count;
                Click(picker, processEvents: false);
                Check(picker.Choices.Visible && Screen.FromControl(frame).WorkingArea.Contains(picker.Choices.Bounds),
                    "The float ring did not open its picker inside the working area.");
                picker.Choices.Close();
                Check(store.Read().Floaties.Count == beforePicker, "Canceling the Floatie picker changed the saved references.");
                if (!bottom)
                {
                    foreach (string id in new[] { "b/1", "b/grand", "b/1" })
                    {
                        Click(picker, processEvents: false);
                        PrototypeTests.PickWorkshopPage(picker.Choices.Items, id);
                    }
                }
                var expected = new[] { "b/1", "b/grand" };
                var saved = new SessionStore(path).Read();
                Check(saved.Floaties.Select(p => p.Id).SequenceEqual(expected) && source.FloatieReads.Count == 0 &&
                    saved.Tabs.Count == 1 && !saved.Tabs[0].Pinned && saved.Bookmarks.Count == 0,
                    "Picking, re-picking or restoring a Floatie changed the working set or eagerly read page content.");
                var icons = tools.Controls.OfType<FloatiePageButton>().Where(i => i.Visible && i.Tag is SavedPage).OrderBy(i => i.Left).ToArray();
                Check(pinned() == null && icons.Length == 2 && icons.Select(i => ((SavedPage)i.Tag).Id).SequenceEqual(expected) &&
                    icons[0].Right == icons[1].Left && icons[1].Right == picker.Left && icons[1].Size == picker.Size &&
                    icons[0].AccessibleName.Contains("Dashboard"), "Floatie icons lost order, accessible titles or right alignment.");
                CheckFloatieIconCommands(strip, layout, store, icons[0], icons[1]);
                foreach (var surface in new[] { Color.WhiteSmoke, Color.FromArgb(25, 25, 25), SystemColors.Window })
                {
                    strip.ApplyAppearance(new HostChrome { Dpi = layout.Dpi, Surface = surface, HighContrast = surface.IsSystemColor });
                    var palette = (TabRenderer)strip.Renderer;
                    CheckBookmarkGlyph(icons[0], palette.ToolsBand);
                }
                strip.ApplyAppearance(layout.Appearance());
                var current = strip.Items.OfType<PageTabButton>().Single();
                if (!bottom)
                {
                    AppearanceTests.TogglePin(strip, current, true);
                    Check(current.Group == pinned() && current.Group.Pin.Checked && current.Group.Buttons.Visible && picker.Visible &&
                        icons.All(i => i.Visible && i.Parent == tools) && active == strip.ActiveTabKey,
                        "Pinning a page hid the Floaties or replaced the active tab.");
                }
                source.FloatieXml = PageXml(bottom, "#FFCCE6");
                Click(icons[0]);
                using (var viewer = Application.OpenForms.OfType<FloatieViewer>().Single())
                {
                    var anchor = icons[0].RectangleToScreen(icons[0].ClientRectangle);
                    Check(frame.RectangleToScreen(frame.ClientRectangle).Contains(viewer.Bounds) &&
                        (bottom ? viewer.Bottom == anchor.Top : viewer.Top == anchor.Bottom) &&
                        !anchor.IntersectsWith(viewer.Bounds), "The Floatie crossed its anchor or the OneNote frame.");
                    var pink = Color.FromArgb(255, 204, 230);
                    CheckCallout(viewer, anchor, bottom, pink);
                    viewer.Viewport.UpdateLayout();
                    var action = viewer.OpenTabButton;
                    Check(action != null, "A OneNote Floatie did not offer to open its page in a tab.");
                    var actionCorner = action.PointToScreen(new Wpf.Point(action.ActualWidth, 0));
                    var paperBounds = viewer.PageBounds;
                    int frameInset = paperBounds.Left - viewer.CalloutBody.Left;
                    double topInset = actionCorner.Y - viewer.Top - paperBounds.Top;
                    double rightInset = viewer.Left + paperBounds.Right - actionCorner.X;
                    Check(frameInset > 0 && paperBounds == Rectangle.Inflate(viewer.CalloutBody, -frameInset, -frameInset) &&
                        viewer.BackColor.ToArgb() == ((TabRenderer)strip.Renderer).Surface.ToArgb() &&
                        Math.Abs(topInset - frameInset) <= 1 && Math.Abs(rightInset - frameInset) <= 1,
                        "The neutral frame and the page-colored area must have matching insets around the tab action.");
                    bool horizontal = viewer.Viewport.ComputedHorizontalScrollBarVisibility == Wpf.Visibility.Visible;
                    bool vertical = viewer.Viewport.ComputedVerticalScrollBarVisibility == Wpf.Visibility.Visible;
                    Check(bottom == horizontal && bottom == vertical && (bottom || viewer.Width < frame.ClientSize.Width / 2),
                        "A Floatie failed to fit a short reference or scroll both dimensions of a large page.");
                    var content = VisualChildren(viewer.Viewport).ToArray();
                    var text = content.OfType<WpfControls.TextBlock>().Select(t =>
                        new Wpf.Documents.TextRange(t.ContentStart, t.ContentEnd).Text).ToArray();
                    Check(text.Contains("fixture-only reference") && text.Contains("Table cell") &&
                        content.OfType<WpfControls.Image>().Any(image => image.Source != null) &&
                        !content.OfType<WpfControls.Primitives.TextBoxBase>().Any(),
                        "The read-only viewer lost its text, table cell or embedded image, or exposed an editor.");
                    if (!bottom) CheckCopy(viewer);
                    var originalLocation = viewer.Location;
                    var movement = new Size(11, 7);
                    frame.Location += movement;
                    strip.RefreshActive();
                    Check(viewer.Visible && viewer.Location == originalLocation + movement,
                        "Moving the editor detached a Floatie from its icon.");
                    var host = frame.RectangleToScreen(frame.ClientRectangle);
                    var edgeIcon = new Rectangle(host.Right - anchor.Width, anchor.Y + movement.Height, anchor.Width, anchor.Height);
                    viewer.Reanchor(host, edgeIcon, bottom);
                    Check(viewer.Right == host.Right, "A right-aligned Floatie failed to stay inside the editor.");
                    CheckCallout(viewer, edgeIcon, bottom, pink);
                    // Shrink the owner's available height so even the compact page must scroll.
                    var shallowHost = bottom ? Rectangle.FromLTRB(host.Left, edgeIcon.Top - 100, host.Right, host.Bottom) :
                        Rectangle.FromLTRB(host.Left, host.Top, host.Right, edgeIcon.Bottom + 100);
                    viewer.Reanchor(shallowHost, edgeIcon, bottom);
                    var body = viewer.RectangleToScreen(viewer.CalloutBody);
                    int anchorGap = bottom ? edgeIcon.Top - body.Bottom : body.Top - edgeIcon.Bottom;
                    int farGap = bottom ? body.Top - shallowHost.Top : shallowHost.Bottom - body.Bottom;
                    Check(anchorGap > 0 && farGap == anchorGap, "The gaps above and below the constrained Floatie body differ.");
                    viewer.Close();
                }
                Check(source.FloatieReads.SequenceEqual(new[] { "b/1" }) && navigations == 0 && source.Current == "a/1" &&
                    strip.ActiveTabKey == active && source.NotesCreated == 0 &&
                    !File.ReadAllText(path).Contains("fixture-only reference"), "Viewing a Floatie changed pages or saved page content.");
                CheckPaperAcrossRestart(path, strip, source, icons[1], bottom);
                if (!bottom)
                {
                    CheckReferencePaper(strip, source, icons[1]);
                    AppearanceTests.TogglePin(strip, current, false);
                    Check(pinned() == null && tools.Visible && icons.All(i => i.Visible),
                        "Unpinning the last page must hide Pinned and leave the Floaties in Tools.");
                    var labels = PrototypeTests.Option(strip, "Tab layout", "Show notebook labels");
                    labels.PerformClick();
                    Check(!tools.Visible && !strip.Items.OfType<ToolStripMenuItem>().Any(i => i.Text == "Floaties"),
                        "Hiding notebook labels brought back the extra Floaties menu.");
                    labels.PerformClick();
                }
                if (bottom)
                {
                    Click(icons[0], true);
                    var menu = icons[0].ContextMenuStrip;
                    Check(menu != null && menu.Visible, "A Floatie's right-click menu was unreachable.");
                    menu.Items.Cast<ToolStripItem>().Single(i => i.Text == "Remove Floatie").PerformClick();
                    Check(new SessionStore(path).Read().Floaties.Single().Id == "b/grand" &&
                        tools.Controls.OfType<FloatiePageButton>().Count(i => i.Visible && i.Tag is SavedPage) == 1 && strip.ActiveTabKey == active,
                        "Removing one Floatie lost another reference or switched pages.");
                    Click(picker, processEvents: false);
                    var sticky = picker.Choices.Items.OfType<ToolStripMenuItem>().Single(i => i.Text == "Microsoft Sticky Notes (classic Outlook)");
                    PickSticky(sticky);
                    var note = new SessionStore(path).Read().Floaties.Last();
                    Check(StickyNotes.IsSticky(note) && note.BookmarkTitle == "Trip / supplies" &&
                        strip.ActiveTabKey == active && source.Current == "a/1",
                        "Selecting a Sticky Note from the float ring did not preserve its reference and active tab.");
                    var referenceIcon = tools.Controls.OfType<FloatiePageButton>().Single(icon =>
                        icon.Tag is SavedPage && ((SavedPage)icon.Tag).Id == "b/grand");
                    Click(referenceIcon);
                    using (var unavailable = Application.OpenForms.OfType<FloatieViewer>().Single())
                    {
                        source.FailNextNavigation = true;
                        unavailable.OpenTabButton.RaiseEvent(new Wpf.RoutedEventArgs(WpfControls.Button.ClickEvent, unavailable.OpenTabButton));
                        Check(store.Read().Tabs.Count == 1 && source.Current == "a/1" && strip.ActiveTabKey == active,
                            "A failed Floatie navigation created a tab or changed the source page.");
                    }
                    Click(referenceIcon);
                    using (var viewer = Application.OpenForms.OfType<FloatieViewer>().Single())
                    {
                        var pill = viewer.OpenTabButton;
                        var palette = (TabRenderer)strip.Renderer;
                        var location = source.PageLocations(new[] { "b/grand" })["b/grand"];
                        var book = location.Notebook;
                        var notebookFill = palette.NotebookFill(palette.NotebookCover(book.Color, book.GroupKey));
                        var text = VisualChildren(pill).OfType<WpfControls.TextBlock>().ToArray();
                        var notebook = text.Single(t => t.Text == "Workshop");
                        var title = text.Single(t => t.Text == "Field card");
                        var section = text.Single(t => t.Text == location.SectionName);
                        var glyph = VisualChildren(pill).OfType<WpfControls.Image>().Single();
                        var chip = (WpfControls.Border)notebook.Parent;
                        var paint = (Wpf.Media.SolidColorBrush)chip.Background;
                        var accent = palette.SectionFill(location.SectionColor, location.SectionName);
                        var accentBrush = Wpf.Media.Color.FromRgb(accent.R, accent.G, accent.B);
                        var sectionPaint = (Wpf.Media.SolidColorBrush)((WpfControls.Border)section.Parent).Background;
                        var stripe = VisualChildren(pill).OfType<WpfControls.Border>().Single(border =>
                            border.Height == 3 && border.VerticalAlignment == Wpf.VerticalAlignment.Top);
                        var layoutOrder = new Wpf.FrameworkElement[] { notebook, title, glyph, section }
                            .Select(item => item.PointToScreen(new Wpf.Point(0, 0)).X).ToArray();
                        Check(pill.Focusable && layoutOrder.Zip(layoutOrder.Skip(1), (a, b) => a < b).All(ordered => ordered) &&
                            glyph.Source != null && sectionPaint.Color == accentBrush &&
                            ((Wpf.Media.SolidColorBrush)stripe.Background).Color == accentBrush &&
                            paint.Color == Wpf.Media.Color.FromRgb(notebookFill.R, notebookFill.G, notebookFill.B) &&
                            VisualChildren(pill).OfType<WpfControls.Border>().Any(border =>
                                border.CornerRadius == new Wpf.CornerRadius(TabRenderer.CornerRadius(96))),
                            "The bookmark action lost its notebook, page, open glyph, section color or shared corner radius.");
                        source.DuringNavigation = delegate { navigations++; strip.RefreshActive(); };
                        pill.RaiseEvent(new Wpf.RoutedEventArgs(WpfControls.Button.ClickEvent, pill));
                        Application.DoEvents();
                        var updated = store.Read();
                        Check(!viewer.Visible && source.Current == "b/grand" && navigations == 1 && updated.Tabs.Count == 2 &&
                            updated.Tabs.Single(t => t.Key == active).Page.Id == "a/1" && strip.ActiveTabKey != active &&
                            updated.Tabs.Single(t => t.Key == strip.ActiveTabKey).Page.Id == "b/grand" &&
                            updated.Floaties.Any(page => page.Id == "b/grand"),
                            "Open in tab did not open a new active tab and preserve the original tab and Floatie.");
                    }
                    string referenceKey = strip.ActiveTabKey;
                    var order = store.Read().Tabs.Select(t => t.Key).ToArray();
                    var referenceTab = strip.Items.OfType<PageTabButton>().Single(t => ((SavedTab)t.Tag).Key == referenceKey);
                    foreach (bool pin in new[] { false, true })
                    {
                        if (pin) AppearanceTests.TogglePin(strip, referenceTab, true);
                        current.PerformClick();
                        Check(strip.ActiveTabKey == active, "The other page must be active before opening the Floatie.");
                        // Also click the pill a second time while its own tab is already active.
                        for (int click = 0; click < 2; click++)
                        {
                            int previousNavigations = navigations;
                            var icon = tools.Controls.OfType<FloatiePageButton>().Single(i =>
                                i.Tag is SavedPage && ((SavedPage)i.Tag).Id == "b/grand");
                            Click(icon);
                            using (var viewer = Application.OpenForms.OfType<FloatieViewer>().Single())
                                viewer.OpenTabButton.RaiseEvent(new Wpf.RoutedEventArgs(WpfControls.Button.ClickEvent, viewer.OpenTabButton));
                            Application.DoEvents();
                            var savedTabs = store.Read().Tabs;
                            Check(navigations == previousNavigations + (click == 0 ? 1 : 0) &&
                                savedTabs.Select(t => t.Key).SequenceEqual(order) && strip.ActiveTabKey == referenceKey &&
                                savedTabs.Single(t => t.Page.Id == "b/grand").Pinned == pin && source.Current == "b/grand",
                                "Reopening a Floatie must activate its existing tab and preserve its position and pin.");
                        }
                    }
                    // Remove from the right: each click disposes the button whose
                    // menu is dispatching it, including the last one on the shelf.
                    var remaining = tools.Controls.OfType<FloatiePageButton>().Where(i => i.Tag is SavedPage)
                        .OrderByDescending(i => i.Left).ToArray();
                    foreach (var icon in remaining)
                    {
                        SendMessage(icon.Handle, 0x02a1, IntPtr.Zero, IntPtr.Zero);
                        Click(icon, true);
                        var commands = icon.ContextMenuStrip;
                        Check(commands.Visible && commands.SourceControl == icon, "Remove must target the clicked Floatie.");
                        commands.Items.Cast<ToolStripItem>().Single(i => i.Text == "Remove Floatie").PerformClick();
                        Application.DoEvents();
                        Check(icon.IsDisposed && !commands.IsDisposed, "Removing the source button disposed its menu during dispatch.");
                        commands.Close();
                    }
                    Check(store.Read().Floaties.Count == 0 && strip.ActiveTabKey == referenceKey,
                        "Removing the last Floatie must leave the open tab active.");
                }
            }
        }
    }

    private static void CheckCopy(FloatieViewer viewer)
    {
        var target = viewer.Viewport;
        string copied = null;
        // Inspect the normal Copy command's payload without replacing the user's clipboard.
        Wpf.DataObjectCopyingEventHandler inspect = delegate(object sender, Wpf.DataObjectCopyingEventArgs e) {
            e.CancelCommand();
            copied = e.DataObject.GetData(Wpf.DataFormats.UnicodeText) as string;
        };
        Wpf.DataObject.AddCopyingHandler(target, inspect);
        try
        {
            Wpf.Input.ApplicationCommands.SelectAll.Execute(null, target);
            Check(Wpf.Input.ApplicationCommands.Copy.CanExecute(null, target), "Selecting the page did not enable Copy.");
            Wpf.Input.ApplicationCommands.Copy.Execute(null, target);
            Check(copied != null && copied.Contains("Field card") && copied.Contains("fixture-only reference") &&
                copied.Contains("Table cell\tNext cell"), "Copy lost the selected title, paragraph or tab-separated table cells.");
        }
        finally { Wpf.DataObject.RemoveCopyingHandler(target, inspect); }
    }

    private static void CheckReferencePaper(PageStrip strip, PrototypeTests.TestPages source, FloatiePageButton icon)
    {
        string pageId = ((SavedPage)icon.Tag).Id;
        string active = source.Current;
        const string revision = "2024-06-12T16:27:30.000Z";
        var palette = (TabRenderer)strip.Renderer;
        var automatic = new FloatieContent(PageXml(false), "", palette).Background;
        var green = Color.FromArgb(50, 205, 50);
        var pink = Color.FromArgb(255, 204, 230);
        var anchor = icon.RectangleToScreen(icon.ClientRectangle);
        Check(active != pageId, "The paper test requires a different page in the main editor.");
        foreach (var example in new[] {
            new { Xml = "automatic", Declared = Color.Empty, Resolved = green, Expected = green },
            new { Xml = (string)null, Declared = Color.Empty, Resolved = Color.Empty, Expected = automatic },
            new { Xml = "#FFFFFF", Declared = Color.White, Resolved = Color.White, Expected = Color.White },
            new { Xml = "#FFFFFF", Declared = Color.White, Resolved = green, Expected = green },
            new { Xml = "#FFCCE6", Declared = pink, Resolved = pink, Expected = pink }
        })
        {
            int reads = 0;
            string requestedPage = null, requestedRevision = null;
            Color requestedColor = Color.Empty;
            source.FloatiePaper = (page, lastModified, declared, save) => {
                reads++;
                requestedPage = page.Id;
                requestedRevision = lastModified;
                requestedColor = declared;
                return page.Id == pageId ? example.Resolved : Color.Magenta;
            };
            var xml = XElement.Parse(PageXml(false, example.Xml));
            xml.SetAttributeValue("ID", pageId);
            xml.SetAttributeValue("lastModifiedTime", revision);
            source.FloatieXml = xml.ToString();
            Click(icon);
            using (var viewer = Application.OpenForms.OfType<FloatieViewer>().Single())
            {
                Check(reads == 1 && requestedPage == pageId && requestedRevision == revision &&
                    requestedColor.ToArgb() == example.Declared.ToArgb() && source.Current == active,
                    "The Floatie requested paper with a mismatched page, revision or declared color.");
                Check(viewer.BackColor.ToArgb() == palette.Surface.ToArgb(), "A Floatie's page color leaked into the Office frame.");
                CheckCallout(viewer, anchor, strip.AtBottom, example.Expected);
                viewer.Close();
            }
        }
        source.FloatiePaper = null;
        Console.WriteLine("PASS Floatie paper on an inactive page: independent green, Office default, confirmed or contradicted white, and explicit pink.");
    }

    // The two passes use separate test editors, PageStrips, resolvers and stores sharing only the session file.
    private static void CheckPaperAcrossRestart(string path, PageStrip strip, PrototypeTests.TestPages source,
        FloatiePageButton icon, bool restored)
    {
        string id = ((SavedPage)icon.Tag).Id;
        string original = source.Current, originalXml = source.FloatieXml;
        const string observedAt = "2024-06-12T16:27:30.000Z";
        const string editedAt = "2024-06-13T08:00:00.000Z";
        var green = Color.FromArgb(50, 205, 50);
        int samples = 0, exports = 0;
        var published = new List<string>();
        var resolver = new FloatiePaperResolver(() => source.Current, () => { samples++; return Color.Magenta; },
            pageId => {
                exports++;
                Check(pageId == id, "The wrong Floatie was exported.");
                if (restored) return null; // A later unavailable export must preserve learned paper.
                return FloatiePaperExport.Read((file, format) => {
                    published.Add(file);
                    Check(format == Microsoft.Office.Interop.OneNote.PublishFormat.pfOneNote && !File.Exists(file),
                        "A fresh Floatie must request its native page at a new path.");
                    File.WriteAllBytes(file, FloatieOneStoreTests.PageExport(green));
                });
            });
        source.FloatiePaper = resolver.Read;
        try
        {
            Check(original != id && (restored || new SessionStore(path).Read().Floaties.Single(p => p.Id == id).PaperColor.IsEmpty),
                "The first click requires uncached paper with an unrelated page in the editor.");
            var xml = XElement.Parse(PageXml(false, restored ? "automatic" : "#FFFFFF"));
            xml.SetAttributeValue("lastModifiedTime", restored ? editedAt : observedAt);
            if (restored) xml.Descendants(xml.Name.Namespace + "T").First().Value = "An edit to the text only.";
            source.FloatieXml = xml.ToString();
            Click(icon);
            using (var viewer = Application.OpenForms.OfType<FloatieViewer>().Single())
            {
                CheckCallout(viewer, icon.RectangleToScreen(icon.ClientRectangle), strip.AtBottom, green);
                viewer.Close();
            }
            var saved = new SessionStore(path).Read().Floaties.Single(page => page.Id == id);
            Check(saved.PaperColor.ToArgb() == green.ToArgb() && saved.PaperRevision == observedAt &&
                samples == 0 && exports == 1 && source.Current == original && published.All(file => !File.Exists(file)),
                "A never-visited reference must read and save its own paper on the first click without changing the editor.");
        }
        finally
        {
            source.FloatiePaper = null;
            source.FloatieXml = originalXml;
        }
        Console.WriteLine(restored ? "PASS cold-start Floatie renders saved green paper and pointer after an unrelated edit." :
            "PASS first Floatie click renders green paper and pointer from its native export with another page active.");
    }

    private static void CheckCallout(FloatieViewer viewer, Rectangle anchor, bool bottom, Color paper)
    {
        var tip = viewer.PointerTip;
        var body = viewer.CalloutBody;
        Check(Math.Abs(viewer.Left + tip.X - (anchor.Left + anchor.Width / 2)) <= 1 &&
            (bottom ? tip.Y > body.Bottom - 1 : tip.Y < body.Top),
            "The Floatie callout did not point from the page toward the clicked icon.");
        var region = viewer.Region;
        Check(region != null && region.IsVisible(body.Left + body.Width / 2, body.Top + body.Height / 2) &&
            !region.IsVisible(body.Left, body.Top) && !region.IsVisible(body.Right - 1, body.Top) &&
            !region.IsVisible(body.Left, body.Bottom - 1) && !region.IsVisible(body.Right - 1, body.Bottom - 1),
            "The Floatie's window region did not round all four body corners.");
        var sheet = (Wpf.FrameworkElement)viewer.Viewport.Parent;
        var sheetClip = sheet.Clip as Wpf.Media.RectangleGeometry;
        var buttonFrame = (WpfControls.Border)viewer.OpenTabButton.Content;
        int radius = TabRenderer.CornerRadius(96);
        Check(sheetClip != null && sheetClip.RadiusX == radius && sheetClip.RadiusY == radius &&
            buttonFrame.CornerRadius == new Wpf.CornerRadius(radius),
            "The visible page and the bookmark pill must use the tab corner radius, independent of the page inset.");
        float pixels = (float)(radius * Wpf.PresentationSource.FromVisual(sheet).CompositionTarget.TransformToDevice.M11);
        // Check the frame's arc opposite the pointer, including the transition to the solid face.
        float outside = pixels * .18f, inside = pixels * .42f;
        Check(!region.IsVisible(body.Left + outside, bottom ? body.Top + outside : body.Bottom - outside) &&
            region.IsVisible(body.Left + inside, bottom ? body.Top + inside : body.Bottom - inside),
            "The native callout outline does not follow the tab radius at this display scale.");
        using (var painted = new Bitmap(viewer.ClientSize.Width, viewer.ClientSize.Height))
        {
            viewer.DrawToBitmap(painted, viewer.ClientRectangle);
            int tailY = bottom ? (body.Bottom + tip.Y) / 2 : (tip.Y + body.Top) / 2;
            int frameX = (body.Left + viewer.PageBounds.Left) / 2;
            Check(Enumerable.Range(0, body.Width).Any(x => region.IsVisible(x, tailY) && painted.GetPixel(x, tailY).ToArgb() == paper.ToArgb()) &&
                painted.GetPixel(frameX, body.Top + body.Height / 2).ToArgb() == viewer.BackColor.ToArgb(),
                "The Floatie's pointer must use the page paper and its surrounding frame must use the Office surface.");
        }
        // Sample the viewport's painted margin to catch a white document obscuring a correct viewport brush.
        viewer.Viewport.UpdateLayout();
        var visual = new Wpf.Media.DrawingVisual();
        using (var drawing = visual.RenderOpen())
            drawing.DrawRectangle(new Wpf.Media.VisualBrush(viewer.Viewport), null, new Wpf.Rect(viewer.Viewport.RenderSize));
        var preview = new Wpf.Media.Imaging.RenderTargetBitmap(5, 5, 96, 96, Wpf.Media.PixelFormats.Pbgra32);
        preview.Render(visual);
        var pixel = new byte[4];
        preview.CopyPixels(new Wpf.Int32Rect(3, 3, 1, 1), pixel, 4, 0);
        Check(Color.FromArgb(pixel[3], pixel[2], pixel[1], pixel[0]).ToArgb() == paper.ToArgb(),
            "The painted Floatie page background differs from the referenced paper.");
    }

    private static void CheckFloatieIconCommands(PageStrip strip, NativeLayout layout, SessionStore store, FloatiePageButton icon, FloatiePageButton neighbor)
    {
        var first = (SavedPage)icon.Tag;
        var other = (SavedPage)neighbor.Tag;
        string emoji = layout.AtBottom ? "\U0001F469\U0001F3FD\u200D\U0001F3A4" : "\U0001F3B8";
        Click(icon, true);
        var change = icon.ContextMenuStrip.Items.Cast<ToolStripItem>().Single(i => i.Text.StartsWith("Change icon"));
        PrototypeTests.LeftClickItem(change, false);
        bool readOnly = false;
        // Queue the selection behind the menu's posted dialog launch, before the dialog's first paint.
        icon.BeginInvoke((Action)delegate {
            var dialog = Application.OpenForms.OfType<FloatieIconPicker>().Single();
            dialog.Location = icon.PointToScreen(Point.Empty);
            try
            {
                Rectangle row, slot;
                if (!layout.FrameEnabled && layout.HoldFileRow(out row, out slot))
                {
                    strip.ShowReadOnlyRow(row, slot);
                    readOnly = !strip.Host.Enabled;
                }
                if (layout.AtBottom)
                {
                    Descendants(dialog).OfType<TextBox>().Single().Text = emoji;
                    dialog.AcceptButton.PerformClick();
                }
                else Descendants(dialog).OfType<Button>().Single(b => b.AccessibleName == "Guitar").PerformClick();
            }
            finally { if (dialog.DialogResult == DialogResult.None) dialog.DialogResult = DialogResult.Cancel; }
        });
        Application.DoEvents();
        Check(readOnly && layout.FrameEnabled, "The emoji dialog must temporarily put the OneNote owner in its read-only state.");
        Check(((SavedPage)icon.Tag).FloatieEmoji == emoji && store.Read().Floaties.Find(first.Matches).FloatieEmoji == emoji,
            "Confirming the emoji picker while the host is read-only must update the shelf icon and its saved reference.");
        strip.Attach(layout.Reserve(true), layout);
        SendMessage(icon.Handle, 0x02a1, IntPtr.Zero, IntPtr.Zero); // WM_MOUSEHOVER
        var tip = VisibleFloatieTip(first.BookmarkTitle);
        Check(tip != IntPtr.Zero && SendMessage(tip, 0x0084, IntPtr.Zero, IntPtr.Zero) == (IntPtr)(-1),
            "Hovering a Floatie must show its title and pass mouse input through.");
        strip.RefreshActive();
        strip.RefreshActive();
        Check(VisibleFloatieTip(first.BookmarkTitle) == tip && ((SavedPage)icon.Tag).FloatieEmoji == emoji && icon.NoteTitle == first.BookmarkTitle &&
            ((SavedPage)neighbor.Tag).FloatieEmoji == null && neighbor.NoteTitle == other.BookmarkTitle,
            "Refreshing the shelf must retain each note title and its own icon.");
        // Construct the custom-entry field without showing a dialog or opening the Windows emoji panel.
        using (var picker = new FloatieIconPicker((SavedPage)icon.Tag, (TabRenderer)strip.Renderer))
        {
            var field = picker.Controls.OfType<TableLayoutPanel>().Single().Controls.OfType<TextBox>().Single();
            Check(field.Text == emoji && ((Button)picker.AcceptButton).Enabled, "The icon picker did not start with the current emoji.");
            field.Text = "\U0001F469\U0001F3FD\u200D\U0001F3A4";
            Check(picker.SelectedEmoji == field.Text && ((Button)picker.AcceptButton).Enabled,
                "The entry field rejected a joined emoji with a skin tone.");
            field.Text = "ab";
            Check(!((Button)picker.AcceptButton).Enabled, "The picker allowed a text label in a single icon cell.");
        }
        Click(icon, true);
        var commands = icon.ContextMenuStrip;
        Check(VisibleFloatieTip(first.BookmarkTitle) == IntPtr.Zero && commands.Visible &&
            commands.Items.Cast<ToolStripItem>().Any(i => i.Text == "Change icon…"),
            "A Floatie lacks its change-icon command.");
        var reset = commands.Items.Cast<ToolStripItem>().Single(i => i.Text == "Use page icon");
        Check(reset.Enabled, "A custom Floatie icon could not be reset.");
        using (var chosen = new Bitmap(icon.Width, icon.Height))
        using (var restored = new Bitmap(icon.Width, icon.Height))
        {
            icon.DrawToBitmap(chosen, icon.ClientRectangle);
            reset.PerformClick();
            commands.Close();
            icon.DrawToBitmap(restored, icon.ClientRectangle);
            int different = 0;
            for (int y = 1; y < icon.Height - 1; y++)
                for (int x = 1; x < icon.Width - 1; x++)
                    if (chosen.GetPixel(x, y) != restored.GetPixel(x, y)) different++;
            Check(different >= 8, "Choosing an emoji and restoring the page icon painted the same glyph.");
        }
        Check(((SavedPage)icon.Tag).FloatieEmoji == null && store.Read().Floaties.All(p => p.FloatieEmoji == null),
            "Reset did not restore the default Floatie page icon.");
        foreach (var target in new[] { neighbor, icon })
        {
            SendMessage(target.Handle, 0x02a1, IntPtr.Zero, IntPtr.Zero);
            Check(VisibleFloatieTip(target.NoteTitle) == tip, "Floaties must reuse the title window after dismissing the menu.");
            Click(target, true);
            Check(!target.Focused && !IsWindowVisible(tip) && target.ContextMenuStrip.Visible &&
                target.ContextMenuStrip.SourceControl == target, "Right-click must open commands for the hovered Floatie.");
            target.ContextMenuStrip.Close();
        }
    }

    private delegate bool EnumWindow(IntPtr window, IntPtr parameter);
    [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] private static extern bool EnumThreadWindows(uint thread, EnumWindow visit, IntPtr parameter);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowText(IntPtr window, System.Text.StringBuilder text, int length);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);

    private static IntPtr VisibleFloatieTip(string title)
    {
        IntPtr found = IntPtr.Zero;
        EnumThreadWindows(GetCurrentThreadId(), delegate(IntPtr window, IntPtr unused) {
            if (!IsWindowVisible(window) || !(Control.FromHandle(window) is FloatieTitleTip)) return true;
            var text = new System.Text.StringBuilder(title.Length + 2);
            GetWindowText(window, text, text.Capacity);
            if (text.ToString() != title) return true;
            found = window;
            return false;
        }, IntPtr.Zero);
        return found;
    }

    private static void CheckBookmarkGlyph(FloatiePageButton icon, Color band)
    {
        // The first of two buttons is completely inside the band, away from its rounded corners.
        using (var image = new Bitmap(icon.Width, icon.Height))
        {
            icon.DrawToBitmap(image, icon.ClientRectangle);
            int visibleInk = 0;
            var section = ((SavedPage)icon.Tag).Location;
            var ribbon = icon.Palette.HighContrast ? Color.Empty : icon.Palette.SectionFill(section.SectionColor, section.SectionName);
            bool ribbonVisible = false;
            for (int y = 0; y < image.Height; y++)
                for (int x = 0; x < image.Width; x++)
                {
                    var pixel = image.GetPixel(x, y);
                    if (x == 0 || x == image.Width - 1 || y == 0 || y == image.Height - 1)
                        Check(pixel.ToArgb() == band.ToArgb(), "A Floatie bookmark painted a box over the Tools caption.");
                    if (pixel.ToArgb() == ribbon.ToArgb() && x < image.Width / 2 && y < image.Height / 2) ribbonVisible = true;
                    int distance = Math.Abs(pixel.R - band.R) + Math.Abs(pixel.G - band.G) + Math.Abs(pixel.B - band.B);
                    if (distance > 70 && pixel.A == 255) visibleInk++;
                }
            int area = image.Width * image.Height;
            Check(visibleInk >= area / 16 && visibleInk < 2 * area / 3, "A Floatie bookmark was blank, faint, or filled most of its hit area.");
            Check(icon.Palette.HighContrast || ribbonVisible, "A Floatie bookmark lost its section-colored ribbon.");
        }
    }

    private static void PickSticky(ToolStripMenuItem command)
    {
        // The real strip runs in Application.Run; this controlled window pumps its own messages.
        var previous = SynchronizationContext.Current;
        using (var ui = new WindowsFormsSynchronizationContext())
        {
            SynchronizationContext.SetSynchronizationContext(ui);
            try
            {
                PrototypeTests.LeftClickItem(command);
                var choices = Application.OpenForms.Cast<Form>().SelectMany(f => Descendants(f).OfType<ListBox>())
                    .Single(list => list.AccessibleName == "Sticky Notes from classic Outlook");
                var timeout = System.Diagnostics.Stopwatch.StartNew();
                while (choices.Items.Count == 0 && timeout.ElapsedMilliseconds < 5000)
                {
                    Application.DoEvents();
                    Thread.Sleep(5);
                }
                Check(choices.Items.Count == 1, "The classic Outlook Floatie picker did not load its synthetic item.");
                choices.SelectedIndex = 0;
                choices.FindForm().AcceptButton.PerformClick();
            }
            finally { SynchronizationContext.SetSynchronizationContext(previous); }
        }
    }

    private static IEnumerable<Control> Descendants(Control control)
    {
        foreach (Control child in control.Controls)
        {
            yield return child;
            foreach (var descendant in Descendants(child)) yield return descendant;
        }
    }

    private static string PageXml(bool large, string color = null)
    {
        XNamespace one = "http://schemas.microsoft.com/office/onenote/2013/onenote";
        Func<string, XElement> paragraph = s => new XElement(one + "OE", new XElement(one + "T", new XCData(s)));
        var body = new XElement(one + "OEChildren", paragraph("<b>fixture-only reference</b>"));
        Func<string, XElement> cell = text => new XElement(one + "Cell", new XElement(one + "OEChildren", paragraph(text)));
        body.Add(new XElement(one + "OE", new XElement(one + "Table", new XElement(one + "Row", cell("Table cell"), cell("Next cell")))));
        body.Add(new XElement(one + "OE", new XElement(one + "Image", new XAttribute("format", "gif"),
            new XElement(one + "Data", "R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw=="))));
        if (large)
        {
            body.Add(paragraph(new string('W', 1600)));
            for (int i = 0; i < 90; i++) body.Add(paragraph("Reference line " + i));
        }
        return new XElement(one + "Page", new XAttribute("name", "Field card"),
            color == null ? null : new XElement(one + "PageSettings", new XAttribute("color", color)), new XElement(one + "Outline", body)).ToString();
    }

    private static IEnumerable<Wpf.DependencyObject> VisualChildren(Wpf.DependencyObject parent)
    {
        int count = Wpf.Media.VisualTreeHelper.GetChildrenCount(parent);
        for (int i = 0; i < count; i++)
        {
            var child = Wpf.Media.VisualTreeHelper.GetChild(parent, i);
            yield return child;
            foreach (var grandchild in VisualChildren(child)) yield return grandchild;
        }
    }

    [DllImport("user32.dll")]
    private static extern IntPtr SendMessage(IntPtr handle, int msg, IntPtr wParam, IntPtr lParam);

    internal static void Click(Control control, bool right = false, bool processEvents = true)
    {
        var center = new Point(control.Width / 2, control.Height / 2);
        if (right)
        {
            var clientPoint = (IntPtr)((center.Y << 16) | center.X);
            SendMessage(control.Handle, 0x0204, (IntPtr)2, clientPoint); // right down (dismiss hover title)
            SendMessage(control.Handle, 0x0205, IntPtr.Zero, clientPoint); // right up
            if (control.ContextMenuStrip != null && control.ContextMenuStrip.Visible) return;
            // Right-button-up can consult the real pointer outside our offscreen
            // fixture. Deliver the context request at the intended screen point.
            var screen = control.PointToScreen(center);
            SendMessage(control.Handle, 0x007b, control.Handle, (IntPtr)((screen.Y << 16) | (screen.X & 0xffff)));
        }
        else
        {
            var point = (IntPtr)((center.Y << 16) | center.X);
            SendMessage(control.Handle, 0x0201, (IntPtr)1, point);
            SendMessage(control.Handle, 0x0202, IntPtr.Zero, point);
            if (processEvents) Application.DoEvents();
        }
    }
}
