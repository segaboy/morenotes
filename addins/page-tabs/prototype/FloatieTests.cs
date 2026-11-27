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
        CheckPaperResolver();
        CheckAnchorLimits();
        CheckPageColors();
        string path = Path.Combine(Path.GetTempPath(), "MoreTabs-floaties-" + Guid.NewGuid().ToString("N") + ".xml");
        try
        {
            ExercisePinnedControls(path, false);
            ExercisePinnedControls(path, true);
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
        const string reference = "ref", other = "other";
        string current = other, lastExport = null;
        int samples = 0, exports = 0;
        bool switchDuringSample = false;
        Color canvas = Color.LimeGreen, exported = Color.SkyBlue;
        var resolver = new FloatiePaperResolver(() => current, delegate {
            samples++;
            if (switchDuringSample) current = other;
            return canvas;
        }, id => { lastExport = id; exports++; return exported; });

        resolver.Observe(reference, () => { throw new InvalidOperationException("An inactive page requested the active editor's revision."); });
        Check(resolver.Read(reference, "r0", Color.Empty) == exported && lastExport == reference && samples == 0 && exports == 1,
            "An inactive page must export its own paper without sampling the active page.");
        current = reference;
        resolver.Observe(reference, () => "r1");
        current = other;
        Check(resolver.Read(reference, "r1", Color.Empty) == canvas && samples == 1 && exports == 1,
            "An inactive reference did not reuse its own observed green paper at the same revision.");
        Check(resolver.Read(reference, "r2", Color.Empty) == exported && exports == 2 && samples == 1,
            "A new revision reused the old observed page color.");

        // Both observation paths may outlive the editor selection while OneNote processes messages.
        current = reference;
        switchDuringSample = true;
        resolver.Observe(reference, () => "r3");
        Check(resolver.Read(reference, "r3", Color.Empty) == exported && exports == 3,
            "A page switch during observation cached another page's color.");
        current = reference;
        Check(resolver.Read(reference, "r4", Color.Empty) == exported && current == other && exports == 4,
            "A page switch during a Floatie read leaked the editor color into the reference.");

        current = reference;
        switchDuringSample = false;
        resolver.Observe(reference, () => "r5");
        canvas = Color.White;
        resolver.Observe(reference, () => "r5");
        current = other;
        Check(resolver.Read(reference, "r5", Color.Empty).IsEmpty && exports == 4,
            "Returning the page to automatic paper retained its previous green background.");

        canvas = Color.LimeGreen;
        Check(resolver.Read(reference, "r6", Color.White) == Color.White && exports == 4,
            "A different green editor or an export overrode an explicitly white reference.");
        current = reference;
        Check(resolver.Read(reference, "r6", Color.White) == canvas,
            "An explicitly white XML projection concealed the known green canvas of the same page.");
        current = other;
        Check(resolver.Read(reference, "r6", Color.White) == canvas &&
            resolver.Read(reference, "r7", Color.White) == Color.White && exports == 4,
            "White paper must keep a matching observed color only for the same page revision, without exporting.");
        current = reference;
        canvas = Color.White;
        Check(resolver.Read(reference, "r7", Color.White) == Color.White && exports == 4,
            "An explicitly white page with a neutral editor canvas lost its authored white color.");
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
        var bars = new Size(17, 17);
        foreach (bool bottom in new[] { false, true })
        {
            var icon = new Rectangle(host.Right - 18, bottom ? host.Bottom - 30 : host.Top + 30, 16, 16);
            var fitted = FloatieViewer.Fit(host, icon, bottom, new Size(80, 45), bars);
            Check(fitted.Size == new Size(80, 45) && fitted.Right == host.Right &&
                (bottom ? fitted.Bottom == icon.Top : fitted.Top == icon.Bottom),
                "A compact Floatie at the monitor's right edge lost its anchor or natural size.");
            var full = FloatieViewer.Fit(host, icon, bottom, new Size(700, 600), bars);
            Check(full.Width == host.Width && host.Contains(full) && !icon.IntersectsWith(full),
                "An oversized Floatie crossed a negative-coordinate host boundary.");
            icon.Y = bottom ? host.Top : host.Bottom - icon.Height;
            Check(FloatieViewer.Fit(host, icon, bottom, new Size(80, 45), bars).IsEmpty,
                "A Floatie appeared over its icon when the dock had no viewing space.");
        }
    }

    private static void ExercisePinnedControls(string path, bool bottom)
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
                var pinned = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Pinned);
                Check(strip.AtBottom == bottom && pinned.Floatie.Visible && !store.Read().Tabs.Any(t => t.Pinned),
                    "An empty Pinned group must offer the float ring.");
                if (!bottom)
                {
                    var picker = strip.Items.OfType<FloatiePicker>().Single();
                    PrototypeTests.ClickCaptionButton(pinned, pinned.Floatie);
                    Check(picker.DropDown.Visible, "The float ring did not show its picker.");
                    picker.HideDropDown();
                    Check(store.Read().Floaties.Count == 0, "Canceling the Floatie picker saved a reference.");
                    foreach (string id in new[] { "b/1", "b/grand", "b/1" })
                    {
                        PrototypeTests.ClickCaptionButton(pinned, pinned.Floatie);
                        PrototypeTests.PickWorkshopPage(picker, id);
                    }
                }
                var expected = new[] { "b/1", "b/grand" };
                var saved = new SessionStore(path).Read();
                Check(saved.Floaties.Select(p => p.Id).SequenceEqual(expected) && source.FloatieReads.Count == 0 &&
                    saved.Tabs.Count == 1 && !saved.Tabs[0].Pinned && saved.Bookmarks.Count == 0,
                    "Picking, re-picking or restoring a Floatie changed the working set or eagerly read page content.");
                var icons = pinned.Controls.OfType<FloatiePageButton>().Where(i => i.Visible).OrderBy(i => i.Left).ToArray();
                Check(icons.Length == 2 && icons.Select(i => ((SavedPage)i.Tag).Id).SequenceEqual(expected) &&
                    icons[0].Right <= icons[1].Left && pinned.ClientSize.Width - icons[1].Right < icons[1].Width &&
                    icons[0].AccessibleName.Contains("Dashboard"), "Floatie icons lost order, accessible titles or right alignment.");
                foreach (var surface in new[] { Color.WhiteSmoke, Color.FromArgb(25, 25, 25), SystemColors.Window })
                {
                    strip.ApplyAppearance(new HostChrome { Dpi = layout.Dpi, Surface = surface, HighContrast = surface.IsSystemColor });
                    var palette = (TabRenderer)strip.Renderer;
                    CheckBookmarkGlyph(icons[0], palette.HighContrast ? palette.Surface : palette.PinnedBand);
                }
                strip.ApplyAppearance(layout.Appearance());
                var current = strip.Items.OfType<PageTabButton>().Single();
                if (!bottom)
                {
                    AppearanceTests.TogglePin(strip, current, true);
                    Check(current.Group == pinned && pinned.Floatie.Visible && icons.All(i => i.Visible) && active == strip.ActiveTabKey,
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
                    viewer.Close();
                }
                Check(source.FloatieReads.SequenceEqual(new[] { "b/1" }) && navigations == 0 && source.Current == "a/1" &&
                    strip.ActiveTabKey == active && source.NotesCreated == 0 &&
                    !File.ReadAllText(path).Contains("fixture-only reference"), "Viewing a Floatie changed pages or saved page content.");
                if (!bottom)
                {
                    CheckReferencePaper(strip, source, icons[1]);
                    AppearanceTests.TogglePin(strip, current, false);
                    var labels = PrototypeTests.Option(strip, "Tab layout", "Show notebook labels");
                    labels.PerformClick();
                    var fallback = strip.Items.OfType<ToolStripMenuItem>().Single(i => i.Text == "Floaties");
                    fallback.ShowDropDown();
                    Check(!pinned.Visible && fallback.Placement == ToolStripItemPlacement.Overflow &&
                        fallback.DropDownItems.Cast<ToolStripItem>().Select(i => i.Text)
                            .SequenceEqual(new[] { "Add Floatie", "Dashboard", "Details" }),
                        "The overflow menu lost the Floaties when notebook labels were hidden.");
                    fallback.HideDropDown();
                    labels.PerformClick();
                }
                if (bottom)
                {
                    Click(icons[0], true);
                    var menu = icons[0].ContextMenuStrip;
                    Check(menu != null && menu.Visible, "A Floatie's right-click menu was unreachable.");
                    menu.Items.Cast<ToolStripItem>().Single(i => i.Text == "Remove Floatie").PerformClick();
                    Check(new SessionStore(path).Read().Floaties.Single().Id == "b/grand" &&
                        pinned.Controls.OfType<FloatiePageButton>().Count(i => i.Visible) == 1 && strip.ActiveTabKey == active,
                        "Removing one Floatie lost another reference or switched pages.");
                    var picker = strip.Items.OfType<FloatiePicker>().Single();
                    PrototypeTests.ClickCaptionButton(pinned, pinned.Floatie);
                    var sticky = picker.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "Microsoft Sticky Notes (classic Outlook)");
                    PickSticky(sticky);
                    var note = new SessionStore(path).Read().Floaties.Last();
                    Check(StickyNotes.IsSticky(note) && note.BookmarkTitle == "Trip / supplies" &&
                        strip.ActiveTabKey == active && source.Current == "a/1",
                        "Selecting a Sticky Note from the float ring did not preserve its reference and active tab.");
                    var referenceIcon = pinned.Controls.OfType<FloatiePageButton>().Single(icon =>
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
                            var icon = pinned.Controls.OfType<FloatiePageButton>().Single(i =>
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
        var anchor = icon.RectangleToScreen(icon.ClientRectangle);
        Check(active != pageId, "The paper test requires a different page in the main editor.");
        foreach (var example in new[] {
            new { Xml = "automatic", Declared = Color.Empty, Resolved = green, Expected = green, Reads = 1 },
            new { Xml = (string)null, Declared = Color.Empty, Resolved = Color.Empty, Expected = automatic, Reads = 1 },
            new { Xml = "#FFFFFF", Declared = Color.White, Resolved = Color.White, Expected = Color.White, Reads = 1 },
            new { Xml = "#FFFFFF", Declared = Color.White, Resolved = green, Expected = green, Reads = 1 },
            new { Xml = "#FFCCE6", Declared = Color.Empty, Resolved = green, Expected = Color.FromArgb(255, 204, 230), Reads = 0 }
        })
        {
            int reads = 0;
            string requestedPage = null, requestedRevision = null;
            Color requestedColor = Color.Empty;
            source.FloatiePaper = (id, lastModified, declared) => {
                reads++;
                requestedPage = id;
                requestedRevision = lastModified;
                requestedColor = declared;
                return id == pageId ? example.Resolved : Color.Magenta;
            };
            var xml = XElement.Parse(PageXml(false, example.Xml));
            xml.SetAttributeValue("ID", pageId);
            xml.SetAttributeValue("lastModifiedTime", revision);
            source.FloatieXml = xml.ToString();
            Click(icon);
            using (var viewer = Application.OpenForms.OfType<FloatieViewer>().Single())
            {
                Check(reads == example.Reads && (reads == 0 || requestedPage == pageId && requestedRevision == revision &&
                    requestedColor.ToArgb() == example.Declared.ToArgb()) && source.Current == active,
                    "The Floatie requested paper with a mismatched page, revision or declared color.");
                Check(viewer.BackColor.ToArgb() == palette.Surface.ToArgb(), "A Floatie's page color leaked into the Office frame.");
                CheckCallout(viewer, anchor, strip.AtBottom, example.Expected);
                viewer.Close();
            }
        }
        source.FloatiePaper = null;
        Console.WriteLine("PASS Floatie paper on an inactive page: independent green, Office default, confirmed or contradicted white, and explicit pink.");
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
                        Check(pixel.ToArgb() == band.ToArgb(), "A Floatie bookmark painted a box over the Pinned caption.");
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

    private static void Click(Control control, bool right = false)
    {
        var center = new Point(control.Width / 2, control.Height / 2);
        if (right)
        {
            // WM_CONTEXTMENU carries screen coordinates. Windows' synthesized right-button-up
            // otherwise consults the user's real pointer, which is outside our offscreen fixture.
            var screen = control.PointToScreen(center);
            SendMessage(control.Handle, 0x007b, control.Handle, (IntPtr)((screen.Y << 16) | (screen.X & 0xffff)));
        }
        else
        {
            var point = (IntPtr)((center.Y << 16) | center.X);
            SendMessage(control.Handle, 0x0201, (IntPtr)1, point);
            SendMessage(control.Handle, 0x0202, IntPtr.Zero, point);
            Application.DoEvents();
        }
    }
}
