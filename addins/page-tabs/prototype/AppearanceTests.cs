using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

internal static class AppearanceTests
{
    private static void Check(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    internal static void Controlled(PageStrip strip, NativeLayout layout, Rectangle slot)
    {
        var frame = (Form)Control.FromHandle(layout.Frame);
        Size originalFrameSize = frame.ClientSize;
        var document = Control.FromHandle(layout.Document);
        var documentBounds = document.Bounds;
        int stripBottom = strip.Host.Top + HostChrome.StripHeight(192, true, strip.AtBottom);
        // Real mouse hits at 200% need a matching frame and a clear slot above the mock document.
        frame.ClientSize = new Size(Math.Max(originalFrameSize.Width, strip.Host.Left + HostChrome.Px(950, 192)),
            Math.Max(originalFrameSize.Height, stripBottom));
        if (!strip.AtBottom)
            document.Bounds = Rectangle.FromLTRB(documentBounds.Left, stripBottom, documentBounds.Right, documentBounds.Bottom);
        var custom = Color.FromArgb(255, 0, 0);
        var customDark = SectionPalette.Native(custom, true);
        Check(customDark.R >= 63 && customDark.R <= 64 && customDark.G == 0 && customDark.B == 0 &&
            SectionPalette.Native(custom, false).ToArgb() == custom.ToArgb() &&
            SectionPalette.DarkPalette(Color.FromArgb(142, 228, 234)) == false,
            "Custom section RGB or the light native palette was not recognized.");
        var labels = strip.Items.OfType<PageTabButton>().Select(tab => tab.Text).ToArray();
        Check(labels.SequenceEqual(new[] { "Dashboard", "Schedule", "Dashboard" }) &&
            strip.Items.OfType<PageTabButton>().Select(t => t.Group.Text).SequenceEqual(new[] { "Atlas", "Atlas", "Workshop" }),
            "Interleaved pages must form notebook groups that distinguish duplicate page titles.");
        CheckGroupDividers(strip, 2);
        var workshopLabel = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == "Workshop");
        PrototypeTests.ClickNotebookPin(workshopLabel);
        Check(strip.Items.OfType<PageTabButton>().First().Group == workshopLabel, "A notebook pin failed to move its group at this dock edge.");
        PrototypeTests.ClickNotebookPin(workshopLabel);
        var schedule = strip.Items.OfType<PageTabButton>().ElementAt(1);
        var original = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
        TogglePin(strip, schedule, true);
        TogglePin(strip, original, true);
        Check(schedule.Group == original.Group && schedule.Group.Text == "Pinned" && schedule.Group.Notebook == null,
            "Pins from different notebooks must share one Pinned caption.");
        TogglePin(strip, original, false);
        CheckCaptionAlignment(strip);
        var dark = Color.FromArgb(17, 12, 8);
        foreach (uint dpi in new uint[] { 96, 120, 144, 192 }) CheckToolboxGlyphSizes(dpi);
        foreach (uint dpi in new uint[] { 96, 120, 144, 192 })
            foreach (var surface in new[] { dark, Color.FromArgb(247, 247, 247), SystemColors.Window })
            {
                bool contrast = surface.IsSystemColor;
                CheckRibbonEdges(dpi, surface);
                int inset = HostChrome.Px(contrast ? 4 : surface == dark ? 25 : 18, dpi);
                var expected = new HostChrome { Dpi = dpi, Surface = surface, Inset = inset, HighContrast = contrast, AllowAnimation = !contrast };
                using (var row = new Bitmap(HostChrome.Px(48, dpi), HostChrome.Px(43, dpi)))
                using (var g = Graphics.FromImage(row))
                using (var icon = new SolidBrush(contrast ? SystemColors.WindowText : Color.FromArgb(0, 155, 199)))
                {
                    g.Clear(surface);
                    g.FillRectangle(icon, inset, HostChrome.Px(9, dpi), HostChrome.Px(14, dpi), HostChrome.Px(20, dpi));
                    Color measured;
                    int left;
                    Check(HostChrome.FindIcon(row, dpi, out measured, out left) && left == inset && measured.ToArgb() == surface.ToArgb(),
                        "Did not measure the notebook glyph or the row color.");
                    using (var band = new SolidBrush(Color.FromArgb(0, 97, 104)))
                        g.FillRectangle(band, 0, row.Height - 3, row.Width, 3);
                    Check(SectionPalette.DarkPalette(HostChrome.ReadSectionBand(row, dpi, surface)) == true, "Native dark band was missed.");
                    g.Clear(surface);
                    Check(HostChrome.ReadSectionBand(row, dpi, surface).IsEmpty, "A blank navigation row produced a section color.");
                    Check(!HostChrome.FindIcon(row, dpi, out measured, out left), "An empty row produced a false icon anchor.");
                }
                strip.Host.Size = new Size(HostChrome.Px(950, dpi), HostChrome.StripHeight(dpi, true, strip.AtBottom));
                strip.ApplyAppearance(expected);
                int gap = strip.AtBottom ? HostChrome.Px(4, dpi) : 0;
                Check((strip.AtBottom ? strip.Host.Captions.Top : strip.Top) == gap &&
                    strip.MenuTabBounds.Contains(strip.Items[WorkingSet.PagePickerToolId].Bounds) && strip.Items[WorkingSet.PagePickerToolId].Height == strip.MenuTabBounds.Height && strip.Host.BackColor == surface,
                    "Content spacing must scale outside the caption, tabs and picker without reducing their height.");
                if (!contrast)
                {
                    var ordinary = strip.Items.OfType<PageTabButton>().Select(t => t.Group).Where(g => g.Notebook != null);
                    var atlas = ordinary.Single(g => g.Text == "Atlas");
                    var workshop = ordinary.Single(g => g.Text == "Workshop");
                    Color blue = surface == dark ? Color.FromArgb(0, 136, 240) : Color.FromArgb(0, 79, 139);
                    Check(atlas.GroupFill.ToArgb() == blue.ToArgb() && workshop.GroupFill.ToArgb() == Color.FromArgb(198, 163, 119).ToArgb() &&
                        atlas.ForeColor.ToArgb() == (surface == dark ? Color.Black : Color.White).ToArgb() && workshop.ForeColor.ToArgb() == Color.Black.ToArgb(),
                        "Notebook bands must use the native blue and tan covers and contrast text against the displayed RGB.");
                    var palette = (TabRenderer)strip.Renderer;
                    Color purple = surface == dark ? Color.FromArgb(185, 115, 211) : Color.FromArgb(91, 45, 144);
                    Check(palette.NotebookCover(Color.FromArgb(171, 156, 183)).ToArgb() == purple.ToArgb() &&
                        palette.NotebookCover(Color.Orchid) == Color.Orchid && palette.NotebookCover(Color.Empty).IsEmpty,
                        "Purple Mist must use the cover for this theme; custom and missing notebook RGBs must round-trip.");
                }
                foreach (var selected in new[] { schedule, original })
                {
                    selected.PerformClick();
                    CheckLongTitleSpacing(strip, schedule, original);
                    using (var bitmap = CheckStrip(strip, expected))
                    {
                        if (contrast) continue;
                        int stripe = selected == schedule ? (expected.DarkSections ? 0x006168 : 0x8EE4EA) :
                            (expected.DarkSections ? 0xC44A01 : 0xFFC39F);
                        int xSample = selected.Bounds.Left + HostChrome.Px(2, dpi);
                        Check((bitmap.GetPixel(xSample, FlatEdgeY(selected, strip.AtBottom, 1)).ToArgb() & 0xffffff) == stripe &&
                            bitmap.GetPixel(xSample, FlatEdgeY(selected, strip.AtBottom, HostChrome.Px(4, dpi))).ToArgb() == selected.SectionColor.ToArgb(),
                            "The active tab must pair the native stripe with its original muted fill.");
                        var title = Rectangle.Inflate(selected.Bounds, -HostChrome.Px(10, dpi), -HostChrome.Px(7, dpi));
                        title.X = selected.Bounds.Left + selected.BookmarkBounds.Right + HostChrome.Px(2, dpi);
                        title.Width = selected.Bounds.Right - selected.CloseWidth - title.Left;
                        bool foundText = false;
                        for (int y = title.Top; y < title.Bottom && !foundText; y++)
                            for (int x = title.Left; x < title.Right && !foundText; x++)
                            {
                                Color ink = bitmap.GetPixel(x, y);
                                foundText = Math.Max(ink.R, Math.Max(ink.G, ink.B)) <= 45;
                            }
                        Check(foundText, "The selected tab title did not contrast against its section color.");
                    }
                }
                using (var menuImage = CheckBookmarkMenu(strip, expected)) { }
                if (dpi == 96 && (surface == dark || contrast))
                    CheckDropFrame(strip, strip.Items.OfType<PageTabButton>().Single(t => t.Group.Text == "Workshop").Group,
                        strip.Items.OfType<PageTabButton>().Single(t => t.Group.Text == "Atlas"));
                // Schedule is pinned. Its sibling provides a two-page notebook when Schedule is unpinned.
                var atlasPage = strip.Items.OfType<PageTabButton>().Single(t => t.Group.Text == "Atlas");
                atlasPage.PerformClick();
                if (dpi == 96 && !contrast) CheckEffectRendering(strip, atlasPage, schedule);
                CheckGroupListAppearance(strip, atlasPage, schedule);
                original.PerformClick();
            }
        document.Bounds = documentBounds;
        frame.ClientSize = originalFrameSize;
        TogglePin(strip, schedule, false);
        Check(labels.SequenceEqual(strip.Items.OfType<PageTabButton>().Select(t => t.Text)),
            "Unpinning changed the relative order of the regular tabs.");
        var active = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
        TogglePin(strip, active, true);
        Check(active.Checked && active == strip.Items.OfType<PageTabButton>().First(),
            "Pinning the active tab lost its selection or left it in the regular group.");
        TogglePin(strip, active, false);
        Check(active.Checked, "Unpinning the active tab lost its selection.");
        CheckGroupDividers(strip, 2);
        strip.Attach(slot, layout);
        CheckOptions(strip, layout);
        Console.WriteLine("PASS long regular and bold titles leave clear space around the close icon at all four scales.");
        Console.WriteLine("PASS equal native-color tab stripes, muted selected fills and uniform right-hand section cells at 96, 120, 144 and 192 DPI.");
        Console.WriteLine("PASS rounded notebook backings, contrasting caption text and spacing at all four scales.");
        Console.WriteLine("PASS compact inactive page previews, section stripes, menu clicks and caption alignment at all four scales.");
        Console.WriteLine("PASS rounded MoreTabs menu, continuous bookmark list, individual collapsed notebook pills and aligned section controls.");
    }

    private static void CheckGroupListAppearance(PageStrip strip, PageTabButton active, PageTabButton second)
    {
        var label = active.Group;
        int regularRightInset = label.Padding.Right;
        Check(label.CollapseButton == null && label.ListButton == null, "A single page must display as a regular tab.");
        TogglePin(strip, second, false);
        var leading = strip.Items.OfType<PageTabButton>().First(t => t.Group == label && t.Available);
        var collapse = label.CollapseButton.Bounds;
        Check(collapse.Right == leading.Bounds.Left && collapse.Top == leading.Bounds.Top && collapse.Height == leading.Height &&
            collapse.Width == TabRenderer.DisclosureWidth(label.Dpi) && leading.PinBounds.Left == 0,
            "Collapse must occupy its own partial tab immediately before the leading page.");
        using (var bitmap = new Bitmap(strip.Width, strip.Height))
        {
            strip.DrawToBitmap(bitmap, strip.ClientRectangle);
            int arm = HostChrome.Px(3, label.Dpi), cx = collapse.Left + collapse.Width / 2, cy = collapse.Top + collapse.Height / 2;
            int fill = ((TabRenderer)strip.Renderer).Background(leading).ToArgb();
            Check(Enumerable.Range(cy - arm, 2 * arm + 1).Any(y => bitmap.GetPixel(cx, y).ToArgb() != fill),
                "The leading page needs a visible collapse arrow at " + label.Dpi + " DPI.");
        }
        PrototypeTests.ClickDisclosure(strip, label);
        // Dropping to a single page hides both controls. Restoring a second page recalls the collapsed preference.
        TogglePin(strip, second, true);
        Check(label.ListButton == null && label.CollapseButton == null, "A remembered collapse left controls on the only page.");
        TogglePin(strip, second, false);
        var list = label.ListButton;
        var icon = list.IconBounds;
        Check(active.Available && list.Available && list.Bounds.Top == active.Bounds.Top && list.Bounds.Bottom == active.Bounds.Bottom &&
            list.Bounds.Left == active.Bounds.Right && icon.Width >= HostChrome.Px(16, label.Dpi) && icon.Width <= HostChrome.Px(24, label.Dpi) &&
            list.Bounds.Right <= label.Right && label.Right - list.Bounds.Right <= regularRightInset &&
            strip.GetItemAt(new Point(icon.Left + icon.Width / 2, icon.Top + icon.Height / 2)) == list,
            "The compact list tab must fit its icon at the trailing edge of the visible page tab.");
        Check(collapse.Size == list.ExpandBounds.Size, "Expand and collapse must occupy equal-sized partial tabs.");
        CheckListButtonFill(label, label.GroupFill);
        CheckCollapsedCaptionAlignment(strip, label, regularRightInset);
        // Check the immediate result of the click before queued focus changes can dismiss the offscreen fixture's menu.
        PrototypeTests.LeftClickItem(list, processEvents: false, point: new Point(icon.Left + icon.Width / 2, icon.Top + icon.Height / 2));
        Check(list.DropDown.Visible && label.Collapsed && strip.ActiveTabKey == ((SavedTab)active.Tag).Key,
            "Clicking the group-list icon must open the menu without expanding or navigating.");
        try
        {
            CheckPreviewPages(label);
            var row = list.DropDownItems.OfType<PageMenuRow>().Single(r => r.Checked);
            var palette = (TabRenderer)strip.Renderer;
            Check(row.Font.Bold && (string)row.Tag == ((SavedTab)active.Tag).Key && row.Bounds.Width <= list.DropDown.Width,
                "The page list lost the active tab's visual or accessible selection.");
            using (var image = new Bitmap(list.DropDown.Width, list.DropDown.Height))
            {
                list.DropDown.DrawToBitmap(image, list.DropDown.ClientRectangle);
                CheckPageMenuLayout(list.DropDown, image);
                var face = PageMenuRow.FaceBounds(row, palette.Dpi);
                face.Offset(row.Bounds.Location);
                int halfStripe = HostChrome.Px(3, palette.Dpi) / 2;
                int y = strip.AtBottom ? face.Bottom - 1 - halfStripe : face.Top + halfStripe;
                Color stripe = palette.HighContrast ? SystemColors.HighlightText : palette.MarkerFor(active);
                Check(image.GetPixel(row.Bounds.Left + row.Width / 2, y).ToArgb() == stripe.ToArgb(),
                    "The menu page stripe must match the active tab and follow the dock edge at " + palette.Dpi + " DPI.");
            }
        }
        finally
        {
            list.HideDropDown();
            PrototypeTests.ClickDisclosure(strip, label);
            TogglePin(strip, second, true);
        }
    }

    private static void CheckCollapsedCaptionAlignment(PageStrip strip, NotebookTabLabel group, int regularRightInset)
    {
        int left = group.Buttons.Right - strip.Left - group.Left;
        int right = group.Width;
        Check((group.GroupFill.IsEmpty || group.Padding.Right == group.Padding.Left - left) && group.Padding.Right == regularRightInset &&
            group.Padding.Right < group.ListButton.IconBounds.Width, "The freed caption space must use the same inset at either edge.");
        for (int i = 0; i < 3; i++)
        {
            using (var caption = new Bitmap(group.Width, group.Height))
            using (var background = new Bitmap(group.Width, group.Height))
            {
                group.DrawToBitmap(caption, group.ClientRectangle);
                using (var g = Graphics.FromImage(background))
                {
                    g.Clear(group.BackColor);
                    group.PaintCaptionBackground(g, group.ClientRectangle);
                }
                int first = right, last = left;
                var browse = group.Controls.OfType<GroupNotebookButton>().Single();
                for (int x = browse.Right; x < right; x++)
                    for (int y = 0; y < caption.Height; y++)
                        if (caption.GetPixel(x, y) != background.GetPixel(x, y))
                        {
                            first = Math.Min(first, x);
                            last = Math.Max(last, x);
                        }
                int gapLeft = first - browse.Right, gapRight = right - last - 1;
                int inset = group.TextAlign == ContentAlignment.MiddleRight ? group.Padding.Right : 0;
                int tolerance = HostChrome.Px(3, group.Dpi);
                Check(first <= last && (group.TextAlign == ContentAlignment.MiddleCenter ?
                    Math.Abs(first + last + 1 - group.Width) <= tolerance :
                    Math.Abs((group.TextAlign == ContentAlignment.MiddleRight ? gapRight : gapLeft) - inset) <= tolerance),
                    "Caption " + group.Text + " at " + group.TextAlign + " and " + group.Dpi + " DPI: expected inset " +
                    inset + ", ink gaps " + gapLeft + " and " + gapRight + ", span " + (right - left) + ".");
            }
            var oldAlignment = group.TextAlign;
            Point local = new Point(group.ListButton.IconBounds.Left - group.Left + group.ListButton.IconBounds.Width / 2, group.Height / 2);
            PrototypeTests.ClickCaption(group, location: local);
            Check(group.TextAlign != oldAlignment && !group.ListButton.DropDown.Visible,
                "Clicking the reclaimed caption space on " + group.Text + " at " + group.Dpi + " DPI should cycle " + oldAlignment +
                " but observed " + group.TextAlign + ", list open=" + group.ListButton.DropDown.Visible + ", bottom=" + strip.AtBottom + ".");
        }
    }

    // Check the preview order against the dropdown, including distinct pages with the same title.
    internal static void CheckPreviewPages(NotebookTabLabel group)
    {
        var list = group.ListButton;
        var strip = (PageStrip)list.Owner;
        var palette = (TabRenderer)strip.Renderer;
        var page = strip.Items.OfType<PageTabButton>().Single(t => t.Available && t.Group == group);
        var key = ((SavedTab)page.Tag).Key;
        var menu = list.DropDown;
        Check(!menu.Items.Cast<ToolStripItem>().Any(i => i.Text == "Expand notebook tabs" || i.Text == "Expand pinned tabs" ||
            i.Text == "Separate notebook groups") && !(menu.Items[menu.Items.Count - 1] is ToolStripSeparator),
            "The tab list must omit layout commands and trailing separators.");
        using (var image = new Bitmap(menu.Width, menu.Height))
        {
            menu.DrawToBitmap(image, menu.ClientRectangle);
            foreach (var header in menu.Items.OfType<BookmarkHeader>())
            {
                var hit = header.DetachBounds;
                if (group.Pinned || group.Books.Length < 2)
                {
                    Check(hit.IsEmpty && !header.CanSelect, "A lone visible notebook or Pinned heading acquired a detach action.");
                    continue;
                }
                int text = TextRenderer.MeasureText(header.Text, header.Font, Size.Empty,
                    TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding).Width;
                Check(header.CanSelect && hit.Width >= HostChrome.Px(14, palette.Dpi) && hit.Right <= header.Width &&
                    hit.Left >= text && hit.Left <= text + HostChrome.Px(40, palette.Dpi),
                    "The detach target must follow the notebook name and remain inside the heading.");
                hit.Offset(header.Bounds.Location);
                var ink = image.GetPixel(hit.Left, hit.Top + hit.Height / 2).ToArgb();
                var center = Rectangle.Inflate(hit, -HostChrome.Px(2, palette.Dpi), -HostChrome.Px(2, palette.Dpi));
                Check(Enumerable.Range(center.Left, center.Width).Any(x => Enumerable.Range(center.Top, center.Height)
                    .Any(y => image.GetPixel(x, y).ToArgb() != ink)), "The notebook's detach target has no visible glyph.");
            }
        }
        var hidden = list.DropDownItems.OfType<PageMenuRow>().Where(r => (string)r.Tag != key).Take(2).ToArray();
        var icon = list.IconBounds;
        var expand = list.ExpandBounds;
        expand.Offset(list.Bounds.Location);
        Check(icon.Top == page.Bounds.Top && icon.Height == page.Height && icon.Right == list.Bounds.Right &&
            icon.Left == page.Bounds.Right + hidden.Length * icon.Width && expand.Right == icon.Left &&
            expand.Width == icon.Width && expand.Top == icon.Top && expand.Height == icon.Height,
            "Each visible preview must occupy one icon width between the page tab and the list glyph.");
        using (var bitmap = new Bitmap(strip.Width, strip.Height))
        {
            strip.DrawToBitmap(bitmap, strip.ClientRectangle);
            for (int i = 0; i < hidden.Length; i++)
            {
                int left = page.Bounds.Right + i * icon.Width;
                var row = hidden[i];
                Color stripe = palette.HighContrast ? palette.Ink : palette.SectionFill(row.SectionColor, row.SectionName);
                Color fill = palette.PageFill(row.SectionColor, row.SectionName, false, false, false);
                int stripeY = FlatEdgeY(page, strip.AtBottom, HostChrome.Px(1, palette.Dpi));
                int cy = page.Bounds.Top + page.Height / 2, padding = HostChrome.Px(3, palette.Dpi);
                bool ink = false;
                for (int x = left + padding; x < left + icon.Width - padding; x++)
                {
                    Check(bitmap.GetPixel(x, stripeY).ToArgb() == stripe.ToArgb(),
                        "Preview " + (i + 1) + " must show the stripe for menu page " + row.Tag + " on its dock edge.");
                    for (int y = cy - padding; y <= cy + padding; y++)
                        ink |= bitmap.GetPixel(x, y).ToArgb() != fill.ToArgb();
                }
                Check(ink == (i == hidden.Length - 1), "Only the preview adjoining the list icon should carry the expand arrow.");
            }
        }
    }

    internal static void CheckListButtonFill(NotebookTabLabel group, Color expectedBand)
    {
        var list = group.ListButton;
        var strip = (PageStrip)list.Owner;
        var palette = (TabRenderer)strip.Renderer;
        if (palette.HighContrast) return;
        using (var image = new Bitmap(strip.Width, strip.Height))
        {
            strip.DrawToBitmap(image, strip.ClientRectangle);
            var page = strip.Items.OfType<PageTabButton>().Single(t => t.Group == group && t.Available);
            int edge = HostChrome.Px(1, palette.Dpi), radius = TabRenderer.CornerRadius(palette.Dpi);
            int face = palette.GroupButtonFill(expectedBand).ToArgb();
            var icon = list.IconBounds;
            int y = FlatEdgeY(list, !strip.AtBottom, 2 * edge);
            Check(image.GetPixel(icon.Left + 2 * edge, y).ToArgb() == face &&
                image.GetPixel(list.Bounds.Right - radius, y).ToArgb() == face &&
                image.GetPixel(list.Bounds.Right - 1, FlatEdgeY(list, !strip.AtBottom, 0)).ToArgb() != face,
                "The group-list tab must have a square leading edge and a rounded trailing corner facing the caption.");
            bool underPage = false;
            int backing = icon.Left == page.Bounds.Right ? face : palette.PageFill(Color.Empty, null, false, false, false).ToArgb();
            for (int x = page.Bounds.Right - radius; x < page.Bounds.Right; x++)
                if (image.GetPixel(x, y).ToArgb() == backing) underPage = true;
            bool multiplePages = strip.Items.OfType<PageTabButton>().Count(t => t.Group == group) > 1;
            Check(underPage == multiplePages && strip.GetItemAt(new Point(page.Bounds.Right - 1, y)) == page,
                "The trailing page corner should show the list tab underneath only when the group contains more pages.");
            if (group.Animation == null)
                using (var caption = new Bitmap(group.Width, group.Height))
                using (var g = Graphics.FromImage(caption))
                {
                    g.Clear(group.BackColor);
                    group.PaintBand(g, group.Height, strip.AtBottom ? 0 : group.Height - group.EffectBounds.Height);
                    Check(caption.GetPixel(group.Width - radius, strip.AtBottom ? group.Height - 1 : 0).ToArgb() == expectedBand.ToArgb(),
                        "The caption beneath the list icon must carry the notebook band color.");
                }
        }
    }

    private static void CheckEffectRendering(PageStrip strip, PageTabButton tab, PageTabButton second)
    {
        PrototypeTests.CheckGroupMenuTargets(strip, tab);
        var group = tab.Group;
        TogglePin(strip, second, false);
        PrototypeTests.ClickDisclosure(strip, group);
        try
        {
            var apply = PrototypeTests.OpenGroupEffects(group);
            group.ContextMenuStrip.Close();
            using (var plain = CaptureGroupLayers(strip, group))
                foreach (var choice in apply.DropDownItems.OfType<ToolStripMenuItem>().Where(i => i.Text != "None"))
                {
                    choice.PerformClick();
                    CheckEffectLayers(strip, tab, plain, choice.Text);
                }
            apply.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "None").PerformClick();
        }
        finally
        {
            PrototypeTests.ClickDisclosure(strip, group);
            TogglePin(strip, second, true);
        }
    }

    private static Bitmap CaptureGroupLayers(PageStrip strip, NotebookTabLabel group)
    {
        var image = new Bitmap(strip.Host.Width, strip.Host.Height);
        strip.Host.DrawToBitmap(image, strip.Host.ClientRectangle);
        // DrawToBitmap paints overlapping siblings in reverse order. The toolbox is frontmost on screen.
        group.Buttons.DrawToBitmap(image, group.Buttons.Bounds);
        return image;
    }

    // The fixture window is offscreen. Record its actual WM_PAINT deliveries into a private
    // DC so animation tests can read pixels without moving the mouse or capturing the desktop.
    private sealed class FramePaintSamples : NativeWindow, IDisposable
    {
        private readonly Bitmap bitmap;
        private readonly Point probe;
        internal readonly List<int> Colors = new List<int>();

        internal FramePaintSamples(Control control, Point probe)
        {
            this.probe = probe;
            bitmap = new Bitmap(control.Width, control.Height);
            AssignHandle(control.Handle);
        }
        protected override void WndProc(ref Message m)
        {
            if (m.Msg != 0x000F || m.WParam != IntPtr.Zero) { base.WndProc(ref m); return; }
            using (var g = Graphics.FromImage(bitmap))
            {
                IntPtr dc = g.GetHdc();
                try
                {
                    var paint = Message.Create(Handle, m.Msg, dc, IntPtr.Zero);
                    base.WndProc(ref paint);
                }
                finally { g.ReleaseHdc(dc); }
            }
            ValidateRect(Handle, IntPtr.Zero);
            Colors.Add(bitmap.GetPixel(probe.X, probe.Y).ToArgb());
        }
        public void Dispose() { ReleaseHandle(); bitmap.Dispose(); }
        [DllImport("user32.dll")] private static extern bool ValidateRect(IntPtr window, IntPtr rect);
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string cls, string title);
    [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr window, int command);
    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr window, int message, IntPtr key, IntPtr point);

    private static IntPtr DragPreviewFor(Control source)
    {
        var owner = NativeLayout.RootOf(source.Handle);
        var window = IntPtr.Zero;
        while ((window = FindWindowEx(IntPtr.Zero, window, null, "MoreTabs notebook drag preview")) != IntPtr.Zero)
            if (GetWindow(window, 4) == owner) return window; // GW_OWNER
        return IntPtr.Zero;
    }

    private static void CheckDragPreview(NotebookTabLabel source, Point grab, Point cursor, Rectangle sourceBounds)
    {
        var window = DragPreviewFor(source);
        sourceBounds.Offset(cursor.X - grab.X, cursor.Y - grab.Y);
        Check(window != IntPtr.Zero && source.RectangleToScreen(NativeLayout.Bounds(window, source.Handle)) == sourceBounds,
            "The drag silhouette lost the source group's size or pointer grab offset.");
        var coordinates = (IntPtr)((cursor.Y << 16) | (cursor.X & 0xffff));
        Check(source.Capture && SendMessage(window, 0x0084, IntPtr.Zero, coordinates) == (IntPtr)(-1) &&
            SendMessage(window, 0x0021, IntPtr.Zero, IntPtr.Zero) == (IntPtr)3, "The silhouette can intercept input or activate.");
    }

    // Capturing the offscreen caption can queue a mouse move from the real desktop.
    // Hold the synthetic pointer still while WinForms dispatches real timer and paint messages.
    internal sealed class StationaryPointer : IMessageFilter, IDisposable
    {
        private readonly IntPtr caption;
        internal StationaryPointer(Control caption)
        {
            this.caption = caption.Handle;
            Application.AddMessageFilter(this);
        }
        public bool PreFilterMessage(ref Message m) { return m.HWnd == caption && m.Msg == 0x0200; }
        public void Dispose() { Application.RemoveMessageFilter(this); }
    }

    private static void CheckDropFrame(PageStrip strip, NotebookTabLabel source, PageTabButton tab)
    {
        var target = tab.Group;
        var area = target.EffectBounds;
        var palette = (TabRenderer)strip.Renderer;
        var bandPoint = new Point(tab.Bounds.Left + tab.Width / 2, strip.Height / 2);
        var band = strip.PointToScreen(bandPoint);
        area.Offset(strip.Location);
        int tabX = strip.Left + tab.Bounds.Left + tab.Width / 2;
        var probe = new Point(tabX, strip.AtBottom ? area.Bottom - 2 : area.Top + 1);
        var sourceColor = palette.HighContrast ? SystemColors.Highlight : source.GroupFill;
        string active = strip.ActiveTabKey;
        using (var plain = CaptureGroupLayers(strip, target))
        {
            Check(source.Cursor == source.Parent.Cursor && source.Pin.Cursor == source.Parent.Cursor &&
                source.CloseGroup.Cursor == source.Parent.Cursor, "A group and its buttons must inherit the host pointer.");
            var grab = source.PointToScreen(new Point(source.Width / 3, source.Height / 2));
            var sourceBounds = strip.RectangleToScreen(source.EffectBounds);
            PrototypeTests.SendCaptionDrag(source, 0x0201, grab);
            Check(DragPreviewFor(source) == IntPtr.Zero, "A normal mouse press showed the drag silhouette.");
            try
            {
                using (var paints = new FramePaintSamples(strip, new Point(probe.X - strip.Left, probe.Y - strip.Top)))
                using (var stationary = new StationaryPointer(source))
                {
                    PrototypeTests.SendCaptionDrag(source, 0x0200, band);
                    Check(!target.DropReady, "Entering an eligible group armed the drop before the hold.");
                    var wait = System.Diagnostics.Stopwatch.StartNew();
                    while (!target.DropReady && wait.ElapsedMilliseconds < 2000)
                    {
                        Application.DoEvents();
                        System.Threading.Thread.Sleep(5);
                    }
                    Application.DoEvents();
                    Check(target.DropReady && paints.Colors.Count != 0 && paints.Colors.Last() == sourceColor.ToArgb(),
                        "The stationary drag did not paint the ready frame without another mouse move. Ready=" + target.DropReady +
                        ", capture=" + source.Capture + ", preview=" + (DragPreviewFor(source) != IntPtr.Zero) + ", paints=" + paints.Colors.Count +
                        ", last=" + paints.Colors.LastOrDefault().ToString("X8") + ", expected=" + sourceColor.ToArgb().ToString("X8") +
                        ", bottom=" + strip.AtBottom + ", high contrast=" + palette.HighContrast + ".");
                    var intermediate = paints.Colors.Where(c => c != sourceColor.ToArgb() && c != plain.GetPixel(probe.X, probe.Y).ToArgb()).Distinct().Count();
                    Check(palette.HighContrast ? intermediate == 1 : intermediate >= 4, "The visible drop frame skipped the expected animation steps.");
                }
                Check(source.Cursor == Cursors.SizeAll, "The move cursor must stay visible during a group drag.");
                CheckDragPreview(source, grab, band, sourceBounds);
                // Passing over Pinned cancels the first dwell. Re-entering starts a fresh one.
                var pinned = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(g => g.Pinned);
                var pinnedPoint = pinned.PointToScreen(new Point(pinned.Width / 2, pinned.Height / 2));
                PrototypeTests.SendCaptionDrag(source, 0x0200, pinnedPoint);
                CheckDragPreview(source, grab, pinnedPoint, sourceBounds);
                using (var cleared = CaptureGroupLayers(strip, target))
                    Check(!target.DropReady && cleared.GetPixel(probe.X, probe.Y) == plain.GetPixel(probe.X, probe.Y), "Leaving the target left its frame behind.");
                PrototypeTests.SendCaptionDrag(source, 0x0200, band);
                System.Threading.Thread.Sleep(GroupDrag.HoldMilliseconds + 30);
                PrototypeTests.SendCaptionDrag(source, 0x0200, band);
                Check(target.DropReady, "Holding over the exposed group band did not arm the drop.");
                using (var ready = CaptureGroupLayers(strip, target))
                {
                    int midY = area.Top + area.Height / 2;
                    var edges = new[] { new Point(tabX, area.Top + 1), new Point(tabX, area.Bottom - 2),
                        new Point(area.Left + 1, midY), new Point(area.Right - 2, midY) };
                    foreach (var point in edges)
                        Check(ready.GetPixel(point.X, point.Y).ToArgb() == sourceColor.ToArgb(),
                            "Drop frame lost its incoming color over the tab, caption or toolbox at " + point + " (bottom=" + strip.AtBottom + ").");
                    Check(ready.GetPixel(tabX, midY) == plain.GetPixel(tabX, midY), "The drop frame covered the destination interior.");
                }
            }
            finally { source.Capture = false; }
            Check(source.Cursor == source.Parent.Cursor, "Finishing a group drag must restore the host pointer.");
            Check(DragPreviewFor(source) == IntPtr.Zero, "Losing capture left the drag silhouette on screen.");
            PrototypeTests.SendCaptionDrag(source, 0x0201, grab);
            PrototypeTests.SendCaptionDrag(source, 0x0200, band);
            PrototypeTests.SendCaptionDrag(source, 0x0202, band);
            Check(DragPreviewFor(source) == IntPtr.Zero && !source.Capture, "Releasing the mouse left the drag silhouette on screen.");
            using (var canceled = CaptureGroupLayers(strip, target))
                Check(!target.DropReady && target.Visible && strip.ActiveTabKey == active && canceled.GetPixel(probe.X, probe.Y) == plain.GetPixel(probe.X, probe.Y),
                    "Losing mouse capture combined the notebooks or left their drop indicator visible.");
        }
    }

    private static void CheckEffectLayers(PageStrip strip, PageTabButton tab, Bitmap plain, string effect)
    {
        var group = tab.Group;
        var area = group.EffectBounds;
        area.Offset(strip.Location);
        var tabFace = tab.Bounds;
        var listFace = group.ListButton.Bounds;
        tabFace.Offset(strip.Location);
        listFace.Offset(strip.Location);
        // Sample the stripe, title/icon and fill inside each antialiased outline.
        int radius = TabRenderer.CornerRadius(tab.Dpi);
        tabFace.Inflate(-radius, -1);
        listFace.Inflate(-radius, -1);
        group.Animation.Frame = 0;
        using (var first = CaptureGroupLayers(strip, group))
        {
            group.Animation.Frame = GroupAnimation.FrameCount / 3;
            using (var next = CaptureGroupLayers(strip, group))
            {
                int moving = 0;
                for (int y = 0; y < first.Height; y++)
                    for (int x = 0; x < first.Width; x++)
                    {
                        Color a = first.GetPixel(x, y), b = next.GetPixel(x, y);
                        if (!area.Contains(x, y) || tabFace.Contains(x, y) || listFace.Contains(x, y) || group.Buttons.Bounds.Contains(x, y))
                        {
                            if (a != b || a != plain.GetPixel(x, y))
                                throw new InvalidOperationException(effect + " changed a control or painted outside its group at " + new Point(x, y) +
                                    "; group " + area + ", page " + tabFace + ", list " + listFace + ", toolbox " + group.Buttons.Bounds +
                                    ", plain/first/next " + plain.GetPixel(x, y) + " / " + a + " / " + b);
                        }
                        else if (a != b) moving++;
                    }
                Check(moving > 10, effect + " must remain visible on the exposed group background.");
            }
        }
    }

    private static void CheckRibbonEdges(uint dpi, Color face)
    {
        int width = HostChrome.Px(24, dpi), left = HostChrome.Px(8, dpi), right = HostChrome.Px(5, dpi);
        using (var edge = new Bitmap(width, 1))
        using (var g = Graphics.FromImage(edge))
        using (var brush = new SolidBrush(face))
        {
            g.Clear(face);
            Check(HostChrome.RibbonInset(edge, false, dpi) == 0 && HostChrome.RibbonInset(edge, true, dpi) == 0,
                "A flush ribbon acquired a gutter.");
            g.Clear(Color.DimGray);
            g.FillRectangle(brush, left, 0, width - left - right, 1);
            var shadow = Color.FromArgb(100, 100, 100);
            edge.SetPixel(left - 1, 0, shadow);
            edge.SetPixel(width - right, 0, shadow);
            Check(HostChrome.RibbonInset(edge, false, dpi) == left && HostChrome.RibbonInset(edge, true, dpi) == right,
                "The measured ribbon span included its shadow or lost an asymmetric gutter.");
        }
    }

    private static void CheckLongTitleSpacing(PageStrip strip, params PageTabButton[] tabs)
    {
        var titles = tabs.Select(tab => tab.Text).ToArray();
        try
        {
            // Both titles exceed the width limit, in regular and bold type.
            foreach (var tab in tabs) tab.Text = "Weekly planning and follow-up for the next review meeting";
            strip.PerformLayout();
            using (var image = new Bitmap(strip.Width, strip.Height))
            {
                strip.DrawToBitmap(image, strip.ClientRectangle);
                var palette = (TabRenderer)strip.Renderer;
                foreach (var tab in tabs)
                {
                    int fill = palette.Background(tab).ToArgb();
                    var body = TabBody(tab, strip.AtBottom, palette.HighContrast);
                    int cy = body.Top + (body.Height - 1) / 2, right = tab.Bounds.Right;
                    int cx = right - (tab.CloseBounds.Width + 1) / 2;
                    // Check the ellipsis side throughout the cross, and the straight part of the outer edge.
                    for (int y = cy - HostChrome.Px(5, tab.Dpi); y <= cy + HostChrome.Px(5, tab.Dpi); y++)
                        for (int dx = HostChrome.Px(6, tab.Dpi); dx <= HostChrome.Px(12, tab.Dpi); dx++)
                            Check(image.GetPixel(cx - dx, y).ToArgb() == fill &&
                                (Math.Abs(y - cy) > HostChrome.Px(2, tab.Dpi) || image.GetPixel(cx + dx, y).ToArgb() == fill),
                                String.Format("Close spacing at {0} DPI, bottom={1}, tab {2}, dx {3}, y {4}: {5:X8}/{6:X8}, expected {7:X8}.",
                                    tab.Dpi, strip.AtBottom, tab.Bounds, dx, y, image.GetPixel(cx-dx,y).ToArgb(), image.GetPixel(cx+dx,y).ToArgb(), fill));
                }
            }
        }
        finally { for (int i = 0; i < tabs.Length; i++) tabs[i].Text = titles[i]; }
    }

    private static void CheckOptions(PageStrip strip, NativeLayout layout)
    {
        var gear = strip.Items.OfType<StripMenuButton>().Single(item => item.AccessibleName == "MoreTabs options");
        var star = (BookmarkButton)strip.Items[0];
        var next = strip.GetItemAt(star.Bounds.Right, star.Bounds.Top + star.Height / 2);
        Check(next != null && next != star && next.Bounds.Left == star.Bounds.Right &&
            strip.GetItemAt(star.Bounds.Right - 1, star.Bounds.Top + star.Height / 2) == star,
            "MoreTabs and its neighboring tool must provide adjacent, distinct click targets.");
        gear.ShowDropDown();
        var group = PrototypeTests.Option(strip, "Tab layout", "Group tabs by notebook");
        var labels = PrototypeTests.Option(strip, "Tab layout", "Show notebook labels");
        var themes = PrototypeTests.Option(strip, "Appearance");
        var notebook = PrototypeTests.Option(strip, "Appearance", "Notebook Colors");
        var fall = PrototypeTests.Option(strip, "Appearance", "Fall");
        var roboCop = PrototypeTests.Option(strip, "Appearance", "RoboCop");
        var alf = PrototypeTests.Option(strip, "Appearance", "ALF");
        var christmas = PrototypeTests.Option(strip, "Appearance", "Christmas");
        var racecar = PrototypeTests.Option(strip, "Appearance", "Racecar");
        var colors = PrototypeTests.Option(strip, "Appearance", "Enable themes");
        Check(gear.DropDownItems.Cast<ToolStripItem>().Select(i => i.Text).SequenceEqual(new[] { "Appearance", "Tab layout", "Toolbar buttons", "Page destinations" }) &&
            gear.DropDownItems.OfType<SettingsCategory>().All(i => !String.IsNullOrEmpty(i.AccessibleDescription)) &&
            group.Checked && labels.Checked && notebook.Text == "Notebook Colors" && fall.Text == "Fall" && roboCop.Text == "RoboCop" &&
            christmas.Text == "Christmas" && racecar.Text == "Racecar" && notebook.Checked && !fall.Checked && colors.Checked,
            "The Themes submenu must open with Notebook Colors selected.");
        gear.HideDropDown();
        var selected = strip.ActiveTabKey;
        var grouped = strip.Items.OfType<PageTabButton>().ToArray();
        var tools = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == "Tools");
        colors.PerformClick();
        Check(!notebook.Enabled && !fall.Enabled && !roboCop.Enabled && !alf.Enabled && !christmas.Enabled && !racecar.Enabled && !colors.Checked,
            "Themes off must disable all palette choices.");
        CheckGroupDividers(strip, 2);
        foreach (var surface in new[] { Color.White, Color.FromArgb(18,18,18) })
        {
            strip.ApplyAppearance(new HostChrome { Dpi = layout.Dpi, Surface = surface });
            var palette = (TabRenderer)strip.Renderer;
            Check(grouped.All(t => t.Group.GroupFill.IsEmpty && t.Group.ForeColor == palette.Ink) &&
                tools.GroupFill == palette.ToolsBand && tools.ForeColor == palette.NotebookInk(palette.ToolsBand),
                "Turning off notebook colors must preserve the neutral Tools band across theme changes.");
        }
        colors.PerformClick();
        CheckGroupDividers(strip, 2);
        using (var image = new Bitmap(strip.Width, strip.Height))
        {
            strip.DrawToBitmap(image, strip.ClientRectangle);
            var firstTab = grouped[0];
            int gap = grouped[1].Bounds.Left - firstTab.Bounds.Right;
            Check(firstTab.Group == grouped[1].Group && gap > 0 &&
                firstTab.Group.CollapseButton.Bounds.Left + strip.Left - firstTab.Group.Buttons.Right == gap &&
                firstTab.Group.CollapseButton.Bounds.Right == firstTab.Bounds.Left &&
                firstTab.Group.Buttons.Left == strip.Left + firstTab.Group.Left && firstTab.Group.Right - grouped[1].Bounds.Right == gap &&
                image.GetPixel(firstTab.Bounds.Right, strip.Height / 2).ToArgb() == Color.FromArgb(0, 136, 240).ToArgb(),
                "The toolbox starts the band and leaves one inter-tab gap before the first tab.");
        }
        TogglePin(strip, grouped[2], true);
        int fullDocument = layout.DocumentBounds.Height;
        labels.PerformClick();
        CheckGroupDividers(strip, 2);
        Check(colors.Enabled && colors.Checked && group.Checked && labels.Enabled && !labels.Checked &&
            !strip.Host.Captions.Visible && !grouped[2].Group.Visible &&
            strip.Host.Height == HostChrome.StripHeight(layout.Dpi, false, strip.AtBottom) &&
            strip.Top == HostChrome.ContentGap(layout.Dpi, strip.AtBottom) &&
            layout.DocumentBounds.Height == fullDocument + HostChrome.CaptionHeight(layout.Dpi) &&
            layout.StillReserved(strip.Host.StripBounds), String.Format(
                "Hiding captions with pins: colors {0}/{1}, grouping {2}, labels {3}/{4}, visible {5}/{6}, strip {7}px, document {8}px (was {9}px), reserved {10}.",
                colors.Enabled, colors.Checked, group.Checked, labels.Enabled, labels.Checked, strip.Host.Captions.Visible,
                grouped[2].Group.Visible, strip.Host.Height, layout.DocumentBounds.Height, fullDocument, layout.StillReserved(strip.Host.StripBounds)));
        group.PerformClick();
        CheckGroupDividers(strip, 2);
        Check(!labels.Enabled && themes.Enabled && strip.Items.OfType<PageTabButton>().First() == grouped[2],
            "Disabling grouping must keep pins first and disable the caption controls.");
        group.PerformClick();
        Check(labels.Enabled && !labels.Checked && themes.Enabled && !strip.WantsCaptionRow,
            "Regrouping lost the preference to keep labels hidden.");
        labels.PerformClick();
        Check(grouped[2].Group.Visible && colors.Enabled && colors.Checked && layout.DocumentBounds.Height == fullDocument,
            "Showing labels must restore the Pinned caption, the color preference and the original document height.");
        TogglePin(strip, grouped[2], false);
        group.PerformClick();
        Check(strip.Items.OfType<PageTabButton>().SequenceEqual(new[] { grouped[0], grouped[2], grouped[1] }) &&
            !labels.Enabled && !labels.Checked && colors.Enabled && colors.Checked &&
            !strip.Host.Captions.Visible && layout.DocumentBounds.Height == fullDocument + HostChrome.CaptionHeight(layout.Dpi),
            "Ungrouping must restore opening order and remove the caption row.");
        CheckGroupDividers(strip, 1);
        group.PerformClick();
        Check(strip.ActiveTabKey == selected && strip.Items.OfType<PageTabButton>().SequenceEqual(grouped) &&
            labels.Checked && colors.Checked && strip.Host.Captions.Visible && layout.DocumentBounds.Height == fullDocument,
            "Regrouping must restore the labels and colors without changing the active page.");
        strip.ApplyAppearance(new HostChrome { Dpi = layout.Dpi, Surface = SystemColors.Window, HighContrast = true });
        Check(colors.Enabled && notebook.Checked && labels.Enabled && labels.Checked && grouped.All(t => t.Group.GroupFill.IsEmpty),
            "High contrast must preserve the theme preference and use system caption colors.");
        foreach (var theme in PrototypeTests.AvailableThemes(strip))
            if (theme != MoreTabsTheme.NotebookColors)
                CheckCustomTheme(strip, layout, notebook, PrototypeTests.Option(strip, "Appearance", theme.Name), colors);
        strip.Attach(layout.Reserve(), layout);
        Console.WriteLine("PASS shared Bookmarks and Settings tab, settings dependencies, remembered preferences and reclaimed document height with pins.");
    }

    private static void CheckCustomTheme(PageStrip strip, NativeLayout layout, ToolStripMenuItem notebook, ToolStripMenuItem choice, ToolStripMenuItem enable)
    {
        string selected = strip.ActiveTabKey;
        choice.PerformClick();
        var theme = (ThemeDefinition)choice.Tag;
        Check(choice.Checked && !notebook.Checked && ((TabRenderer)strip.Renderer).Theme == theme,
            "Selecting a theme must immediately replace Notebook Colors.");
        foreach (var surface in new[] { Color.FromArgb(17,12,8), Color.FromArgb(82,79,76), Color.FromArgb(232,228,224), Color.WhiteSmoke, Color.White, SystemColors.Window })
        {
            bool contrast = surface.IsSystemColor;
            var chrome = new HostChrome { Dpi = layout.Dpi, Surface = surface, Inset = 25, HighContrast = contrast };
            strip.ApplyAppearance(chrome);
            var palette = (TabRenderer)strip.Renderer;
            var active = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
            var group = strip.Items.OfType<PageTabButton>().First(t => t.Group.Notebook != null).Group;
            using (var face = new Bitmap(active.Width, active.Height))
            using (var g = Graphics.FromImage(face))
            {
                palette.DrawButtonBackground(new ToolStripItemRenderEventArgs(g, active));
                int left = active.BookmarkBounds.Right + HostChrome.Px(2, palette.Dpi);
                int end = Math.Min(active.CloseBounds.Left, left + HostChrome.Px(22, palette.Dpi));
                for (int y = active.Height / 2 - 2; y <= active.Height / 2 + 2; y++)
                    for (int x = left + 1; x < end; x++)
                        Check(face.GetPixel(x, y) == face.GetPixel(left, y), theme.Name + " painted an emblem in the active title area.");
                var text = new ToolStripItemTextRenderEventArgs(g, active, active.Text, Rectangle.Empty, palette.Ink,
                    active.Font, TextFormatFlags.SingleLine);
                palette.DrawItemText(text);
                Check(text.TextRectangle.Left == left && text.TextRectangle.Right == active.CloseBounds.Left,
                    theme.Name + " reserved emblem space in the active title.");
            }
            var color = palette.MarkerFor(active);
            Check(palette.Theme == theme && palette.NotebookMenu.Theme == palette.Theme &&
                palette.Surface == surface && color == (contrast ? SystemColors.HighlightText : palette.SectionFill(Color.Fuchsia, active.SectionName)) &&
                (contrast ? group.GroupFill.IsEmpty : group.GroupFill == palette.NotebookCover(Color.Empty, group.Notebook.GroupKey)) &&
                palette.MutedSection(Color.Lime, active.SectionName) == palette.MutedSection(Color.Blue, active.SectionName),
                theme + " used a stored OneNote color or lost its host appearance.");
            using (var image = new Bitmap(strip.Width, strip.Height))
            {
                strip.DrawToBitmap(image, strip.ClientRectangle);
                int x = active.Bounds.Left + active.Width / 2;
                Check(image.GetPixel(x, FlatEdgeY(active, strip.AtBottom, 1)).ToArgb() == color.ToArgb(),
                    "The active page stripe did not paint the selected theme accent.");
                var inactive = strip.Items.OfType<PageTabButton>().First(t => !t.Checked && !t.Selected && t.Placement == ToolStripItemPlacement.Main);
                int inset = HostChrome.Px(2, layout.Dpi);
                var face = image.GetPixel(inactive.Bounds.Left + inactive.Width / 2, FlatEdgeY(inactive, !strip.AtBottom, inset));
                bool light = !contrast && surface.R >= 200;
                int expected = light ? Color.White.ToArgb() : palette.Tab.ToArgb();
                Check(face.ToArgb() == expected && (!light || image.GetPixel(x, FlatEdgeY(active, !strip.AtBottom, inset)).ToArgb() != expected),
                    theme + " lost its inactive face or the filled selection on " + surface + ".");
                CheckToolsFace(strip, image, inactive, inset);
            }
            var picker = PrototypeTests.ClickPicker(strip);
            try
            {
                var book = picker.DropDownItems.OfType<PickerRow>().First();
                book.ShowDropDown();
                Check(picker.DropDown.Renderer == palette.NotebookMenu && book.DropDown.Renderer == palette.NotebookMenu,
                    "Nested pickers lost the selected theme.");
            }
            finally { strip.Items.OfType<BookmarkButton>().Single().HideDropDown(); }
            using (CheckBookmarkMenu(strip, chrome)) { }
        }
        enable.PerformClick();
        Check(!choice.Enabled && !choice.Checked && ((TabRenderer)strip.Renderer).Theme == MoreTabsTheme.NotebookColors,
            "Disabling themes must remove the custom styling.");
        enable.PerformClick();
        Check(choice.Checked && strip.ActiveTabKey == selected, "Enabling themes lost the saved choice or selected page.");
        notebook.PerformClick();
        Check(notebook.Checked && !choice.Checked && ((TabRenderer)strip.Renderer).Theme == MoreTabsTheme.NotebookColors,
            "Returning to Notebook Colors did not restore native colors.");
        Console.WriteLine("PASS {0} on black, dark gray, colorful/light, white and high contrast, live theme switching, nested pickers and enable/disable.", theme);
    }

    internal static void CheckNotebookPicker(PageStrip strip, string longTitle)
    {
        foreach (uint dpi in new uint[] { 96, 144, 192 })
        foreach (var surface in new[] { Color.FromArgb(17, 12, 8), Color.WhiteSmoke, SystemColors.Window })
        {
            var chrome = new HostChrome { Dpi = dpi, Surface = surface, HighContrast = surface.IsSystemColor };
            strip.ApplyAppearance(chrome);
            var picker = PrototypeTests.ClickPicker(strip);
            try
            {
                var menu = picker.DropDown;
                var rows = menu.Items.OfType<PickerRow>().ToArray();
                var palette = (TabRenderer)menu.Renderer;
                Check(rows.Length == 62 && rows[0].AccessibleName == "Atlas" && rows[1].AccessibleName == "Workshop" &&
                    rows[2].AccessibleName == longTitle && rows[2].ToolTipText == longTitle && menu.ShowItemToolTips &&
                    palette.Surface.ToArgb() == ((TabRenderer)strip.Renderer).NotebookMenu.Surface.ToArgb() &&
                    menu.Width == HostChrome.Px(242, dpi) && rows[0].Height == HostChrome.Px(28, dpi) &&
                    menu.Height < rows.Sum(row => row.Height) && rows.Last().HasDropDownItems,
                    "Notebook order, compact dimensions, long names or the scrollable list changed at " + dpi + " DPI.");
                using (var image = new Bitmap(menu.Width, menu.Height))
                {
                    menu.DrawToBitmap(image, menu.ClientRectangle);
                    Color blue = surface == Color.WhiteSmoke ? Color.FromArgb(0, 79, 139) : Color.FromArgb(0, 136, 240);
                    var expected = new[] { blue, palette.Ink, Color.FromArgb(49, 138, 117) };
                    for (int i = 0; i < expected.Length; i++)
                    {
                        var b = rows[i].Bounds;
                        int y = b.Top + b.Height / 2;
                        Color ink = palette.HighContrast && rows[i].Selected ? SystemColors.HighlightText : palette.Ink;
                        Color bg = rows[i].Selected ? palette.Hover : palette.Surface;
                        int left = b.Left + rows[i].BookmarkBounds.Width;
                        Check(image.GetPixel(left + HostChrome.Px(14, dpi), y).ToArgb() ==
                            (palette.HighContrast ? ink : expected[i]).ToArgb() &&
                            image.GetPixel(left + HostChrome.Px(32, dpi), y).ToArgb() == bg.ToArgb(),
                            "Missing notebook cover or neutral gap before the name at " + dpi + " DPI.");
                    }
                }
                rows[0].ShowDropDown();
                var sections = rows[0].DropDown;
                var section = sections.Items.OfType<PickerRow>().First();
                Check(sections.Renderer == palette && sections.Width == menu.Width && section.Height == rows[0].Height,
                    "The section submenu must match the notebook menu's theme and metrics.");
                using (var image = new Bitmap(sections.Width, sections.Height))
                {
                    sections.DrawToBitmap(image, sections.ClientRectangle);
                    var b = section.Bounds;
                    int x = b.Left + section.BookmarkBounds.Width + HostChrome.Px(17, dpi), y = b.Top + b.Height / 2;
                    Color color = palette.HighContrast ? (section.Selected ? SystemColors.HighlightText : palette.Ink) :
                        palette.DarkSections ? Color.FromArgb(0, 97, 104) : Color.FromArgb(142, 228, 234);
                    Color background = section.Selected ? palette.Hover : palette.Surface;
                    Check(image.GetPixel(x, y).ToArgb() == color.ToArgb() &&
                        image.GetPixel(x, y + HostChrome.Px(7, dpi)).ToArgb() == background.ToArgb(),
                        "The section marker lost its native section color or its notched edge.");
                }
            }
            finally { strip.Items.OfType<BookmarkButton>().Single().HideDropDown(); }
        }
        Console.WriteLine("PASS compact notebook picker, native and custom covers, nicknames, long lists and high contrast at 96, 144 and 192 DPI.");
    }

    internal static Bitmap CheckBookmarkMenu(PageStrip strip, HostChrome chrome)
    {
        var pages = new[] { new SavedPage("b/design", "Design notes / B", ""), new SavedPage("a/maps", "Maps / Summer / A", ""),
            new SavedPage("b/parts", "Parts list / B", "") };
        foreach (var page in pages) strip.SaveBookmark(page);
        var star = strip.Items.OfType<BookmarkButton>().Single();
        try
        {
            star.ShowDropDown();
            var menu = star.DropDown;
            var labels = menu.Items.Cast<ToolStripItem>().Skip(1).Select(i => i.Text).ToArray();
            Check(menu.Items[0].Name == "NewTab" && labels.SequenceEqual(new[] { "Atlas", "Maps / Summer", "Workshop", "Design notes", "Parts list" }),
                "Bookmark group order, page order or titles were incorrect: " + String.Join(" | ", labels));
            var image = new Bitmap(menu.Width, menu.Height);
            try
            {
                menu.DrawToBitmap(image, menu.ClientRectangle);
                var tools = (MenuToolsRow)menu.Items[0];
                var header = menu.Items.OfType<BookmarkHeader>().First();
                var palette = (TabRenderer)menu.Renderer;
                var notebook = PageMenuRow.FaceBounds(header, palette.Dpi);
                var outer = tools.HeaderBounds;
                var pill = tools.ToolsPillBounds;
                var logo = tools.LogoBounds;
                Check(outer.Left == notebook.Left && outer.Right == notebook.Right && outer.Height == notebook.Height &&
                    outer.Top == pill.Top && outer.Bottom == pill.Bottom && outer.Right == pill.Right &&
                    tools.ToolBounds("NewTab").Right == pill.Right && !logo.IsEmpty && outer.Contains(logo) &&
                    logo.Left == outer.Left + TabRenderer.CornerRadius(palette.Dpi) && logo.Right < pill.Left,
                    "The logo and tools must share a bookmark-width header with a full-height, right-aligned tools pill.");
                outer.Offset(tools.Bounds.Location);
                pill.Offset(tools.Bounds.Location);
                logo.Offset(tools.Bounds.Location);
                foreach (int x in new[] { outer.Left, outer.Right - 1 })
                    foreach (int y in new[] { outer.Top, outer.Bottom - 1 })
                        Check(image.GetPixel(x, y).ToArgb() == palette.Surface.ToArgb(), "The header must round all four corners.");
                int middleY = pill.Top + pill.Height / 2;
                int headerColor = image.GetPixel(logo.Right - 1, outer.Top + HostChrome.Px(2, palette.Dpi)).ToArgb();
                if (tools.SceneBounds.IsEmpty)
                    Check(image.GetPixel(pill.Left, middleY).ToArgb() != headerColor &&
                        image.GetPixel(pill.Left, pill.Top + HostChrome.Px(2, palette.Dpi)).ToArgb() == headerColor,
                        "The solid tools pill must expose the header at its rounded corner.");
                int ink = 0;
                for (int x = logo.Left + logo.Width / 4; x < logo.Right; x++)
                    for (int y = logo.Top; y < logo.Bottom; y++)
                        if (image.GetPixel(x, y).ToArgb() != headerColor) ink++;
                Check(ink > logo.Width, "The rendered menu header is missing the MoreTabs wordmark.");
                var rows = menu.Items.OfType<PageMenuRow>().ToArray();
                Check(rows.Select(r => r.SectionName).SequenceEqual(new[] { "Route plans", "Sketches", PrototypeTests.LongSectionName }),
                    "Bookmarks lost their host section names.");
                CheckPageMenuLayout(menu, image);
                return image;
            }
            catch { image.Dispose(); throw; }
        }
        finally
        {
            star.HideDropDown();
            foreach (var page in pages) strip.RemoveBookmark(page);
        }
    }

    private static void CheckPageMenuLayout(ToolStripDropDown menu, Bitmap image)
    {
        var palette = (TabRenderer)menu.Renderer;
        CheckNotebookPills(menu, image);
        var rows = menu.Items.OfType<PageMenuRow>().ToArray();
        int column = rows.Max(r => r.MeasuredSectionWidth), edge = HostChrome.Px(1, palette.Dpi);
        var first = PageMenuRow.FaceBounds(rows[0], palette.Dpi);
        first.Offset(rows[0].Bounds.Location);
        foreach (var row in rows)
        {
            var face = PageMenuRow.FaceBounds(row, palette.Dpi);
            face.Offset(row.Bounds.Location);
            int cell = face.Right - row.SectionWidth, y = face.Top + face.Height / 2;
            var color = palette.SectionFill(row.SectionColor, row.SectionName);
            var close = row.CloseBounds;
            var pin = row.PinBounds;
            var bookmark = row.BookmarkBounds;
            Check(close.Width >= HostChrome.Px(12, palette.Dpi) && close.Left >= 0 && close.Right <= pin.Left &&
                pin.Width >= HostChrome.Px(12, palette.Dpi) && (row.Tag is string ?
                pin.Right <= bookmark.Left && bookmark.Width >= HostChrome.Px(12, palette.Dpi) : bookmark.IsEmpty),
                "A menu row lost its X, pin or context-specific bookmark control at " + palette.Dpi + " DPI.");
            foreach (var glyph in new[] {close, pin, bookmark, row.SectionCloseBounds, row.PickerBounds}.Where(g => !g.IsEmpty))
            {
                int center = row.Bounds.Left + glyph.Left + glyph.Width / 2, radius = HostChrome.Px(5, palette.Dpi);
                var pixels = from x in Enumerable.Range(center - radius, 2 * radius + 1)
                             from py in Enumerable.Range(y - radius, 2 * radius + 1)
                             select image.GetPixel(x, py).ToArgb();
                Check(pixels.Distinct().Skip(1).Any(), "A menu row action has no visible glyph at " + palette.Dpi + " DPI.");
            }
            Check(row.SectionWidth == column && face.Left == first.Left && face.Right == first.Right &&
                image.GetPixel(cell + 2 * edge, y).ToArgb() == color.ToArgb() &&
                image.GetPixel(face.Right - 3 * edge, y).ToArgb() == color.ToArgb(),
                "Each page needs its full section color across the shared right column.");
            int textLeft = cell + row.SectionCloseBounds.Width + HostChrome.Px(7, palette.Dpi);
            bool startsAtInset = Enumerable.Range(textLeft, HostChrome.Px(5, palette.Dpi)).Any(x =>
                Enumerable.Range(y - face.Height / 4, face.Height / 2).Any(py => image.GetPixel(x, py).ToArgb() != color.ToArgb()));
            Check(startsAtInset, "Section text must begin at the shared left inset, including short names beside a long one.");
        }
        foreach (var header in menu.Items.OfType<BookmarkHeader>())
        {
            var face = PageMenuRow.FaceBounds(header, palette.Dpi);
            face.Offset(header.Bounds.Location);
            int y = face.Top + face.Height / 2;
            int fillX = (header.PickerBounds.IsEmpty ? face.Right : header.Bounds.Left + header.PickerBounds.Left) - 5 * edge;
            Color fill = header.Notebook == null ? image.GetPixel(fillX, y) :
                palette.NotebookFill(palette.NotebookCover(header.Notebook.Color, header.Notebook.GroupKey));
            Color border = palette.HighContrast ? palette.NotebookInk(fill) : palette.GroupButtonFill(fill);
            Check(header.CanSelect == !header.PickerBounds.IsEmpty && header.DetachBounds.IsEmpty && header.AccessibleName == header.Text &&
                rows.All(r => r.PickerBounds.IsEmpty == header.PickerBounds.IsEmpty &&
                    (r.PickerBounds.IsEmpty || r.Bounds.Left + r.PickerBounds.Left == header.Bounds.Left + header.PickerBounds.Left)) &&
                face.Left == first.Left && face.Right == first.Right &&
                image.GetPixel(face.Left, y).ToArgb() == border.ToArgb() &&
                image.GetPixel(fillX, y).ToArgb() == fill.ToArgb(),
                "The notebook header must have aligned controls, matching insets and a shaded border at " + palette.Dpi + " DPI.");
        }
    }

    internal static void CheckNotebookPills(ToolStripDropDown menu, Bitmap image)
    {
        var palette = (TabRenderer)menu.Renderer;
        bool bookmarks = menu.Items[0] is MenuToolsRow;
        if (bookmarks) PickerCreationTests.CheckOutline(menu);
        var items = menu.Items.Cast<ToolStripItem>().Where(i => i.Available && (i is BookmarkHeader || i is PageMenuRow)).ToArray();
        var previous = Rectangle.Empty;
        int edge = HostChrome.Px(1, palette.Dpi), radius = TabRenderer.CornerRadius(palette.Dpi);
        int surface = palette.Surface.ToArgb();
        for (int i = 0; i < items.Length; i++)
        {
            var item = items[i];
            bool first = bookmarks ? i == 0 : item is BookmarkHeader;
            bool last = i + 1 == items.Length || (!bookmarks && items[i + 1] is BookmarkHeader);
            var face = PageMenuRow.FaceBounds(item, palette.Dpi);
            face.Offset(item.Bounds.Location);
            string location = item.Text + " at " + palette.Dpi + " DPI";
            if (!previous.IsEmpty)
                Check(face.Left == previous.Left && face.Right == previous.Right &&
                    (first ? previous.Bottom < face.Top : previous.Bottom == face.Top),
                    "A notebook pill has incorrect spacing or row alignment on " + location + ".");
            if (first)
                Check(image.GetPixel(face.Left, face.Top).ToArgb() == surface &&
                    image.GetPixel(face.Right - 1, face.Top).ToArgb() == surface,
                    "The notebook header must have rounded top corners on " + location + ".");
            if (last)
                Check(image.GetPixel(face.Left, face.Bottom - 1).ToArgb() == surface &&
                    image.GetPixel(face.Right - 1, face.Bottom - 1).ToArgb() == surface,
                    "The final row must have rounded bottom corners on " + location + ".");
            // Probe inside the common side border, in the colored notebook or section lane, clear of text and icons.
            foreach (int y in new[] { first ? -1 : face.Top + edge, last ? -1 : face.Bottom - 1 - edge })
            {
                if (y < 0) continue;
                int interior = image.GetPixel(face.Right - 2 * radius, y).ToArgb();
                Check(image.GetPixel(face.Right - 2 * edge - 1, y).ToArgb() == interior,
                    "A square corner at a join in the notebook pill was clipped on " + location + ".");
            }
            if (!first && !palette.HighContrast)
            {
                int x = face.Right - 2 * radius;
                Check(image.GetPixel(x, face.Top - 1).ToArgb() != surface && image.GetPixel(x, face.Top).ToArgb() != surface,
                    "A line of menu background separates adjacent notebook rows on " + location + ".");
            }
            previous = face;
        }
    }

    private static int FlatEdgeY(ToolStripItem tab, bool bottom, int distance)
    {
        return bottom ? tab.Bounds.Bottom - 1 - distance : tab.Bounds.Top + distance;
    }
    internal static void CheckGroupDividers(PageStrip strip, int? expectedGroups = null)
    {
        var items = strip.Items.Cast<ToolStripItem>().Where(i => i.Available && i.Placement == ToolStripItemPlacement.Main &&
            (i is ToolStripSeparator || i is PageTabButton)).ToArray();
        var groups = items.OfType<PageTabButton>().Select(t => t.Group).Distinct().ToArray();
        Check(!strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Any(label =>
            label.Pinned && label.Visible && !groups.Contains(label)), "An empty Pinned shelf occupied strip space.");
        var picker = strip.Items[WorkingSet.PagePickerToolId];
        Check(picker.Placement == ToolStripItemPlacement.Main && picker.Bounds.Left == strip.Items[WorkingSet.MoreTabsToolId].Bounds.Right &&
            items.OfType<PageTabButton>().All(t => t.Bounds.Left >= strip.MenuTabBounds.Right) &&
            (!expectedGroups.HasValue || groups.Length == expectedGroups.Value),
            "The page picker must follow MoreTabs on the strip, ahead of the page tabs.");
        if (PrototypeTests.Option(strip, "Appearance", "Enable themes").Checked && strip.WantsCaptionRow && !((TabRenderer)strip.Renderer).HighContrast)
        {
            Check(!strip.Items.OfType<ToolStripSeparator>().Any(s => s.Available), "Colored bands must replace every strip divider.");
            var tools = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == "Tools");
            int right = tools.Right;
            int gap = 2 * HostChrome.Px(1, ((TabRenderer)strip.Renderer).Dpi);
            foreach (var group in groups)
            {
                Check(group.Left - right == gap, "A hidden divider left excess space before " + group.Text + ".");
                right = group.Right;
            }
            if (strip.MoreTabs.Available)
                Check(strip.MoreTabs.Bounds.Left - right >= gap, "The overflow button must clear the last notebook band.");
            return;
        }
        int separators = groups.Length + (strip.MoreTabs.Available ? 1 : 0);
        Check(items.OfType<ToolStripSeparator>().Count() == separators &&
            (separators == 0 || items.First() is ToolStripSeparator),
            "A divider must separate adjacent groups or commands without trailing the final group.");
        for (int i = 0; i < items.Length; i++)
        {
            var tab = items[i] as PageTabButton;
            if (tab == null) continue;
            var nextTab = items.Skip(i + 1).OfType<PageTabButton>().FirstOrDefault();
            bool needsDivider = nextTab == null ? strip.MoreTabs.Available : nextTab.Group != tab.Group;
            Check((i + 1 < items.Length && items[i + 1] is ToolStripSeparator) == needsDivider,
                "A divider is missing or splits tabs from the same group.");
        }
    }
    internal static void CheckCaptionArrows(NotebookTabLabel group)
    {
        // At rest the action uses just the foreground stroke. The hover background is transient.
        int size = HostChrome.Px(22, group.Dpi);
        using (var glyph = new Bitmap(size, size))
        using (var graphics = Graphics.FromImage(glyph))
        {
            group.Palette.PaintGroupGlyph(graphics, new Rectangle(0, 0, size, size), GroupGlyph.Separate,
                Color.Black, Color.White, false);
            for (int y = 0; y < size; y++)
                for (int x = 0; x < size; x++)
                {
                    Color pixel = glyph.GetPixel(x, y);
                    Check(pixel.A == 0 || pixel.R == 0, "The resting detach icon acquired a filled badge.");
                }
        }
        using (var image = new Bitmap(group.Width, group.Height))
        using (var background = new Bitmap(group.Width, group.Height))
        {
            group.DrawToBitmap(image, group.ClientRectangle);
            using (var g = Graphics.FromImage(background))
            {
                g.Clear(group.BackColor);
                group.PaintCaptionBackground(g, group.ClientRectangle);
            }
            int previousRight = group.Padding.Left;
            for (int i = 0; i < group.Books.Length; i++)
            {
                var hit = group.DetachBounds(i);
                Check(hit.Left >= previousRight && hit.Width >= HostChrome.Px(10, group.Dpi) &&
                    group.ClientRectangle.Contains(hit), "Overlapping or clipped detach arrow for " + group.Books[i].Name +
                    " in " + group.Size + " at " + group.Dpi + " DPI: " + hit + ".");
                previousRight = hit.Right;
                int ink = 0;
                for (int y = hit.Top; y < hit.Bottom; y++)
                    for (int x = hit.Left; x < hit.Right; x++)
                    {
                        Color a = image.GetPixel(x, y), b = background.GetPixel(x, y);
                        if (Math.Abs(a.R - b.R) + Math.Abs(a.G - b.G) + Math.Abs(a.B - b.B) > 140) ink++;
                    }
                Check(ink >= HostChrome.Px(5, group.Dpi), "The strip detach arrow for " + group.Books[i].Name + " was invisible.");
            }
        }
    }

    internal static void CheckExpandedMemberBands(PageStrip strip, NotebookTabLabel group)
    {
        var pages = strip.Items.OfType<PageTabButton>().Where(t => t.Group == group && t.Available)
            .ToLookup(t => ((SavedTab)t.Tag).Page.Notebook.Id);
        bool blend = group.Gradient;
        var alignment = group.TextAlign;
        using (var image = new Bitmap(group.Width, 1))
        using (var graphics = Graphics.FromImage(image))
        try
        {
            group.Gradient = false;
            group.PaintSegments(graphics, 0, 1);
            int start = 0, radius = TabRenderer.CornerRadius(group.Dpi);
            for (int i = 0; i < group.Books.Length; i++)
            {
                var book = group.Books[i];
                if (!pages.Contains(book.Id))
                {
                    Check(group.DetachBounds(i).IsEmpty, "An overflowed notebook retained a caption action.");
                    continue;
                }
                var first = pages[book.Id].First();
                var last = pages[book.Id].Last();
                int end = Math.Min(group.Width, last.Bounds.Right + last.Margin.Right - group.Left);
                if (group.BandColors != null)
                {
                    for (int x = start; x < end; x++)
                        Check(image.GetPixel(x, 0).ToArgb() == group.BandColors[i].ToArgb(),
                            "An expanded notebook's color extends outside its tabs.");
                    if (start == 0) Check(group.Buttons.BackColor.ToArgb() == group.Palette.GroupButtonFill(group.BandColors[i]).ToArgb(),
                        "The toolbox lost the leading visible notebook color.");
                }
                int spanStart = start;
                start = end;
                var icon = group.Controls.OfType<GroupNotebookButton>().Single(b => b.Book.Id == book.Id);
                int right = last.Bounds.Right - group.Left - radius;
                foreach (var align in new[] { ContentAlignment.MiddleLeft, ContentAlignment.MiddleCenter, ContentAlignment.MiddleRight })
                {
                    group.TextAlign = align;
                    Rectangle browse, name, detach;
                    group.MemberCaption(i, out browse, out name, out detach);
                    Check(icon.Bounds == browse && browse.Left >= spanStart && name.Left >= browse.Right &&
                        detach.Left == name.Right && (align == ContentAlignment.MiddleLeft ? name.Left == browse.Right :
                        align == ContentAlignment.MiddleRight ? detach.Right == right :
                        Math.Abs(name.Left + name.Right - spanStart - end) <= 1),
                        "An expanded member's icon, title or detach action moved outside its alignment.");
                }
            }
            Check(start == group.Width, "The expanded notebook colors stopped before the end of the group.");
        }
        finally { group.Gradient = blend; group.TextAlign = alignment; }
    }

    private static void CheckToolboxGlyphSizes(uint dpi)
    {
        using (var band = new Panel())
        using (var font = HostChrome.CaptionFont(dpi))
        using (var standard = new NotebookTabLabel(true))
        using (var combined = new NotebookTabLabel(true) { IsCombined = true })
        {
            standard.Text = "Atlas";
            combined.Text = "My projects / Drawings"; // Includes ascenders and descenders.
            var palette = new TabRenderer(Color.White, dpi, false, false, MoreTabsTheme.NotebookColors);
            foreach (var label in new[] { standard, combined })
            {
                band.Controls.Add(label);
                band.Controls.Add(label.Buttons);
                label.Dpi = dpi;
                label.Palette = palette;
                label.Font = font;
                label.BackColor = label.Buttons.BackColor = Color.White;
                label.Buttons.ForeColor = Color.Black;
                var bounds = new Rectangle(0, 0, label.Buttons.GridWidth(dpi), HostChrome.StripHeight(dpi));
                var content = new Rectangle(0, HostChrome.Px(3, dpi), bounds.Width, HostChrome.Px(18, dpi));
                label.Buttons.Place(bounds, content);
                using (var reference = new Bitmap(bounds.Width, label.CloseGroup.Height))
                using (var graphics = Graphics.FromImage(reference))
                {
                    graphics.Clear(Color.White);
                    palette.PaintCloseGlyph(graphics, content, Color.Black, Color.White, false);
                    Check(GlyphSize(label.CloseGroup) == InkSize(reference),
                        "Group and page close glyphs must have the same size at " + dpi + " DPI.");
                }
            }
            Check(new[]{standard, combined}.All(g => g.Buttons.Width == HostChrome.Px(16, dpi) && HasToolboxHitTargets(g)),
                "Notebook toolboxes must stack Close above Pin.");
            var separate = SeparateGlyphSize(palette);
            foreach (var label in new[] { standard, combined })
            {
                foreach (bool pinned in new[] { false, true })
                {
                    label.Pin.Checked = pinned;
                    var pin = GlyphSize(label.Pin);
                    Check(Math.Abs(pin.Height - separate.Height) <= 1,
                        "Group pin " + pin + " must match Separate " + separate + " in height at " + dpi + " DPI.");
                }
            }
        }
    }

    internal static bool HasToolboxHitTargets(NotebookTabLabel label)
    {
        var grid = label.Buttons;
        if (grid == null || grid.Controls.Count != 2 || label.CloseGroup == null || label.Pin == null) return false;
        bool bottomDock = label.Parent.Dock == DockStyle.Top;
        var upper = bottomDock ? label.Pin.Bounds : label.CloseGroup.Bounds;
        var lower = bottomDock ? label.CloseGroup.Bounds : label.Pin.Bounds;
        return upper.Location == Point.Empty && upper.Width == grid.Width && upper.Height > 0 &&
            lower.Left == 0 && lower.Width == grid.Width && upper.Bottom == lower.Top && lower.Bottom == grid.Height &&
            Math.Abs(upper.Height - lower.Height) <= 1;
    }

    private static Size GlyphSize(Control button)
    {
        using (var image = new Bitmap(button.Width, button.Height))
        {
            button.DrawToBitmap(image, button.ClientRectangle);
            return InkSize(image);
        }
    }

    private static Size SeparateGlyphSize(TabRenderer palette)
    {
        int size = HostChrome.Px(22, palette.Dpi);
        using (var image = new Bitmap(size, size))
        using (var g = Graphics.FromImage(image))
        {
            g.Clear(Color.White);
            palette.PaintGroupGlyph(g, new Rectangle(0, 0, size, size), GroupGlyph.Separate, Color.Black, Color.White, false);
            return InkSize(image);
        }
    }

    private static Size InkSize(Bitmap image)
    {
        int left = image.Width, top = image.Height, right = -1, bottom = -1;
        for (int y = 0; y < image.Height; y++)
            for (int x = 0; x < image.Width; x++)
            {
                if (image.GetPixel(x, y).R > 190) continue;
                left = Math.Min(left, x);
                right = Math.Max(right, x);
                top = Math.Min(top, y);
                bottom = Math.Max(bottom, y);
            }
        Check(right >= left && bottom >= top, "An expected group glyph was blank.");
        return new Size(right - left + 1, bottom - top + 1);
    }

    private static void CheckPinAppearance(NotebookTabLabel label, Color fill, uint dpi)
    {
        var pin = label.Pin;
        var control = pin.Bounds;
        var grid = label.Buttons;
        int difference = Math.Abs(grid.ForeColor.R - grid.BackColor.R) + Math.Abs(grid.ForeColor.G - grid.BackColor.G) + Math.Abs(grid.ForeColor.B - grid.BackColor.B);
        Check(HasToolboxHitTargets(label) && control.Width >= HostChrome.Px(16, dpi), "The pin must span the lower toolbox row.");
        using (var band = new Bitmap(pin.Width, pin.Height))
        using (var pixels = new Bitmap(pin.Width, pin.Height))
        {
            bool original = pin.Checked;
            try
            {
                using (var graphics = Graphics.FromImage(band)) grid.PaintBacking(graphics, pin.Location);
                foreach (bool active in new[] { false, true })
                {
                    pin.Checked = active;
                    pin.DrawToBitmap(pixels, pin.ClientRectangle);
                    int top = pin.Height, bottom = -1;
                    for (int y = 0; y < pin.Height; y++)
                        for (int x = 0; x < pin.Width; x++)
                        {
                            Color pixel = pixels.GetPixel(x, y);
                            Color background = band.GetPixel(x, y);
                            if (y == 0 || y == pin.Height - 1 || x <= 1 || x >= pin.Width - 2)
                            {
                                Check(pixel.ToArgb() == background.ToArgb(), String.Format(
                                    "Pin edge mismatch at {0} DPI on {1}, x={2}, y={3}: actual {4:X8}, band {5:X8}, fill {6:X8}, surface {7:X8}.",
                                    dpi, label.Text, x, y, pixel.ToArgb(), background.ToArgb(), fill.ToArgb(), label.BackColor.ToArgb()));
                            }
                            if (x < HostChrome.Px(3, dpi) || x >= pin.Width - HostChrome.Px(3, dpi)) continue;
                            if (Math.Abs(pixel.R-background.R) + Math.Abs(pixel.G-background.G) + Math.Abs(pixel.B-background.B) < difference / 3) continue;
                            top = Math.Min(top, y);
                            bottom = Math.Max(bottom, y);
                        }
                    int height = bottom - top + 1, target = SeparateGlyphSize(label.Palette).Height;
                    Check(bottom >= top && Math.Abs(top - (pin.Height - bottom - 1)) <= 3 && Math.Abs(height - target) <= 2,
                        String.Format("Group pin (pinned={0}) at {1} DPI: height {2}, Separate {3}, top/bottom padding {4}/{5}.",
                            active, dpi, height, target, top, pin.Height - bottom - 1));
                }
            }
            finally { pin.Checked = original; }
        }
    }
    private static Rectangle TabBody(PageTabButton tab, bool bottom, bool highContrast)
    {
        int stripe = HostChrome.Px(3, tab.Dpi), border = highContrast ? 1 : HostChrome.Px(1, tab.Dpi);
        return Rectangle.FromLTRB(tab.Bounds.Left, tab.Bounds.Top + (bottom ? border : stripe),
            tab.Bounds.Right, tab.Bounds.Bottom - (bottom ? stripe : border));
    }

    private static Bitmap CheckStrip(PageStrip strip, HostChrome chrome)
    {
        strip.PerformLayout();
        var first = strip.Items.OfType<PageTabButton>().First(b => b.Placement == ToolStripItemPlacement.Main);
        var star = strip.Items[0] as BookmarkButton;
        var nextTool = strip.GetItemAt(star.Bounds.Right, star.Bounds.Top + star.Height / 2);
        var dividers = strip.Items.OfType<ToolStripSeparator>().Where(s => s.Available).ToArray();
        Check(star != null && star.Available && star.AccessibleName == "MoreTabs" && !star.ShowDropDownArrow &&
            star.DisplayStyle == ToolStripItemDisplayStyle.None, "Expected an icon-only bookmark menu.");
        CheckGroupDividers(strip);
        Check(strip.MenuTabBounds.Right <= first.Bounds.Left, "Tools must precede the tabs.");
        var active = strip.Items.OfType<PageTabButton>().Single(b => b.Checked);
        var palette = (TabRenderer)strip.Renderer;
        bool bottom = strip.AtBottom;
        Check(nextTool != null && star.Bounds.Right == nextTool.Bounds.Left && star.Bounds.Top == nextTool.Bounds.Top &&
            star.Height == nextTool.Height && strip.MenuTabBounds.Top == first.Bounds.Top &&
            strip.MenuTabBounds.Bottom == first.Bounds.Bottom, "Tools and page tabs must share their top and bottom edges.");
        var bitmap = new Bitmap(strip.Width, strip.Height);
        using (var backdrop = new Bitmap(strip.Host.Width, strip.Host.Height))
        try
        {
            using (var g = Graphics.FromImage(backdrop))
            {
                g.Clear(palette.Surface);
                strip.Host.PaintTabBackdrop(g, strip.Host.ClientRectangle, Point.Empty);
            }
            strip.DrawToBitmap(bitmap, strip.ClientRectangle);
            // The Tools buttons have no text or image fallback. Check their actual painted centers.
            foreach (var command in strip.Items.Cast<ToolStripItem>().Where(i => i.Available && (i.Name == "Settings" || i is ToolButton)))
            {
                int size = HostChrome.Px(16, chrome.Dpi);
                int x0 = command.Bounds.Left + (command.Width - size) / 2;
                int y0 = command.Bounds.Top + (command.Height - size) / 2;
                var background = palette.Background(command);
                int ink = palette.TextColor(command).ToArgb(), solid = 0;
                int marks = 0;
                for (int y = y0; y < y0 + size; y++)
                    for (int x = x0; x < x0 + size; x++)
                    {
                        var pixel = bitmap.GetPixel(x, y);
                        if (pixel.ToArgb() == ink) solid++;
                        if (Math.Abs(pixel.R - background.R) + Math.Abs(pixel.G - background.G) +
                            Math.Abs(pixel.B - background.B) >= 120) marks++;
                    }
                Check(marks >= size && solid >= HostChrome.Px(4, chrome.Dpi),
                    command.AccessibleName + " icon must have a visible, solid core at " + chrome.Dpi + " DPI.");
            }
            Rectangle b = active.Bounds;
            int edge = HostChrome.Px(1, chrome.Dpi);
            Check(strip.Items.OfType<ToolButton>().Last(tool => tool.Available).Bounds.Right == strip.MenuTabBounds.Right,
                "The Tools group must end at the last command after moving + to Bookmarks.");
            var band = strip.Host.Captions;
            var tools = band.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == "Tools" && l.Notebook == null);
            var ring = tools.Controls.OfType<FloatiePicker>().Single();
            Check(ring.Visible && ring.Right == tools.Width - tools.Padding.Right && ring.Top == 0 &&
                ring.Width == FloatieShelf.CellWidth(chrome.Dpi) && ring.Height == tools.Height,
                "The Add Floatie control did not occupy the last caption slot at " + chrome.Dpi + " DPI.");
            using (var glyph = new Bitmap(ring.Width, ring.Height))
            {
                ring.DrawToBitmap(glyph, ring.ClientRectangle);
                int size = TabRenderer.GlyphSize(chrome.Dpi);
                var box = new Rectangle((ring.Width - size) / 2, (ring.Height - size) / 2, size, size);
                int marks = 0;
                for (int y = 0; y < glyph.Height; y++)
                for (int x = 0; x < glyph.Width; x++)
                {
                    if (glyph.GetPixel(x, y).ToArgb() != ring.ForeColor.ToArgb()) continue;
                    Check(box.Contains(x, y), "The Floatie ring exceeded the caption glyph size.");
                    marks++;
                }
                Check(marks >= size / 2, "The Floatie ring lost its visible outline.");
            }
            int toolsPad = 2 * edge;
            Color toolsFill = palette.ToolsBand;
            Color toolsInk = chrome.HighContrast ? SystemColors.ControlText : palette.NotebookInk(toolsFill);
            Check(tools.Visible && tools.ForeColor == toolsInk && tools.Font.Style == FontStyle.Regular && tools.GroupFill == toolsFill &&
                (chrome.HighContrast ? toolsFill == SystemColors.Control : toolsFill.R == toolsFill.G && toolsFill.G == toolsFill.B &&
                    toolsFill.ToArgb() != palette.Surface.ToArgb()) &&
                tools.Left == (bottom ? 0 : Math.Max(0, star.Bounds.Left - toolsPad)) &&
                tools.Left + tools.Padding.Left == star.Bounds.Left + TabRenderer.CornerRadius(chrome.Dpi) &&
                tools.Right == strip.MenuTabBounds.Right + toolsPad &&
                strip.Items.OfType<ToolButton>().Where(t => t.Available).All(t => t.Bounds.Top == star.Bounds.Top && t.Height == star.Height),
                "Tools misalignment at " + chrome.Dpi + " DPI: label " + tools.Bounds + ", group " + strip.MenuTabBounds +
                ", star " + star.Bounds + ", first command " + strip.Items.OfType<ToolButton>().First().Bounds + ".");
            Check(band.Left == strip.Left && (bottom ? band.Bottom == strip.Top : band.Top == strip.Bottom),
                "The notebook captions must sit on the side of the tabs facing the page.");
            using (var captions = new Bitmap(band.Width, band.Height))
            {
                band.DrawToBitmap(captions, band.ClientRectangle);
                Func<int, int, int> background = (x, y) => backdrop.GetPixel(band.Left + x, band.Top + y).ToArgb();
                int toolsOuter = bottom ? 0 : band.Height - 1, toolsJoin = bottom ? band.Height - 1 : 0;
                Check(captions.GetPixel(tools.Left, toolsOuter).ToArgb() == background(tools.Left, toolsOuter) &&
                    captions.GetPixel(tools.Right - 1, toolsOuter).ToArgb() == background(tools.Right - 1, toolsOuter) &&
                    captions.GetPixel(tools.Right - 1, toolsJoin).ToArgb() == toolsFill.ToArgb() &&
                    captions.GetPixel(tools.Left + tools.Width / 2, toolsOuter).ToArgb() == toolsFill.ToArgb() &&
                    bitmap.GetPixel(tools.Right - 1, strip.Height / 2).ToArgb() == toolsFill.ToArgb(),
                    "Tools must have one continuous neutral band, rounded toward the editor.");
                foreach (var group in strip.Items.OfType<PageTabButton>().Where(t => t.Placement == ToolStripItemPlacement.Main).GroupBy(t => t.Group))
                {
                    var label = group.Key;
                    var box = label.Bounds;
                    bool pinned = group.All(t => ((SavedTab)t.Tag).Pinned);
                    bool colored = !chrome.HighContrast && (pinned || label.Notebook != null && !label.Notebook.Color.IsEmpty);
                    int pad = colored ? 2 * edge : 0;
                    int firstItemLeft = label.CollapseButton == null ? group.First().Bounds.Left : label.CollapseButton.Bounds.Left;
                    Check(label.Visible && !label.CanSelect && label.AccessibleName == label.Text && label.Font.Style == FontStyle.Regular &&
                        label.Font.Size < first.Font.Size &&
                        HasToolboxHitTargets(label) && label.Buttons.Left == strip.Left + box.Left &&
                        label.Buttons.Top == strip.Host.Padding.Top && label.Buttons.Height == strip.Height + box.Height &&
                        firstItemLeft + strip.Left - label.Buttons.Right == 2 * edge &&
                        box.Left + label.Padding.Left == firstItemLeft + TabRenderer.CornerRadius(chrome.Dpi) &&
                        box.Right - label.Padding.Right == group.Last().Bounds.Right - TabRenderer.CornerRadius(chrome.Dpi) &&
                        box.Right - pad == group.Last().Bounds.Right &&
                        box.Height == label.Font.Height + HostChrome.Px(3, chrome.Dpi) &&
                        group.All(t => t.Bounds.Top == 0 && t.Bounds.Bottom == strip.Height - pad),
                        "The caption must center in the full space between the tab and band edges, with equal end padding.");
                    Color fill = !colored ? palette.Surface : pinned ? palette.PinnedBand : palette.NotebookCover(label.Notebook.Color);
                    var face = palette.GroupButtonFill(fill);
                    var tabBody = TabBody(group.First(), bottom, chrome.HighContrast);
                    var closeBody = label.Buttons.CloseGlyphBounds;
                    Check(label.Buttons.Top + label.CloseGroup.Top + closeBody.Top == strip.Top + tabBody.Top &&
                        closeBody.Height == tabBody.Height, "The group X and page actions must share their vertical centerline.");
                    Check(label.Buttons.BackColor.ToArgb() == face.ToArgb() &&
                        (chrome.HighContrast || face.GetBrightness() < fill.GetBrightness() || fill.ToArgb() == Color.Black.ToArgb()) &&
                        label.Buttons.ForeColor == (chrome.HighContrast ? palette.Ink : palette.NotebookInk(face)),
                        "Group icons must contrast with their shaded button face.");
                    if (colored)
                    {
                        var grid = label.Buttons;
                        using (var buttons = new Bitmap(grid.Width, grid.Height))
                        {
                            grid.DrawToBitmap(buttons, grid.ClientRectangle);
                            int outerY = bottom ? 0 : grid.Height - 1;
                            Check(buttons.GetPixel(grid.Width / 2, 0).ToArgb() == face.ToArgb() &&
                                buttons.GetPixel(grid.Width / 2, grid.Height - 1).ToArgb() == face.ToArgb() &&
                                buttons.GetPixel(0, grid.Height / 2).ToArgb() == face.ToArgb() &&
                                buttons.GetPixel(0, outerY).ToArgb() == backdrop.GetPixel(grid.Left, grid.Top + outerY).ToArgb() &&
                                buttons.GetPixel(grid.Width - 1, outerY).ToArgb() == face.ToArgb(),
                                "The toolbox must follow the outside left corner and have a straight right edge.");
                        }
                    }
                    if (colored)
                    {
                        var tab = group.First().Bounds;
                        int x = tab.Left + tab.Width / 2, y = tab.Top + tab.Height / 2;
                        for (int i = 1; i <= pad; i++)
                            Check(bitmap.GetPixel(firstItemLeft - i, y).ToArgb() == fill.ToArgb() && bitmap.GetPixel(tab.Right - 1 + i, y).ToArgb() == fill.ToArgb() &&
                                bitmap.GetPixel(x, tab.Bottom - 1 + i).ToArgb() == fill.ToArgb(),
                                "The notebook color must frame the sides and bottom of the first page tab.");
                    }
                    if (pinned && colored)
                        Check(fill.ToArgb() != palette.ToolsBand.ToArgb(), "The Pinned and Tools bands must be distinct.");
                    Color ink = colored ? palette.NotebookInk(fill) : palette.Ink;
                    int outer = bottom ? box.Top : box.Bottom - 1, seam = bottom ? box.Bottom - 1 : box.Top;
                    var inside = new Point(box.Right - label.Padding.Right - 2 * edge, outer + (bottom ? edge : -edge));
                    Check(captions.GetPixel(box.Left, outer).ToArgb() == background(box.Left, outer) &&
                        captions.GetPixel(box.Right - 1, outer).ToArgb() == background(box.Right - 1, outer) &&
                        captions.GetPixel(box.Right - 1, seam).ToArgb() == fill.ToArgb() &&
                        captions.GetPixel(inside.X, inside.Y).ToArgb() == fill.ToArgb() &&
                        bitmap.GetPixel(box.Right - 1, bottom ? 0 : strip.Height - 1).ToArgb() == fill.ToArgb(),
                        String.Format("Notebook backing for {0} at {1} DPI (bottom={2}): corners {3:X8}/{4:X8}, seam {5:X8}, outer {6:X8}, strip {7:X8}; expected surface {8:X8}, fill {9:X8}.",
                            label.Text, chrome.Dpi, bottom, captions.GetPixel(box.Left, outer).ToArgb(), captions.GetPixel(box.Right - 1, outer).ToArgb(),
                            captions.GetPixel(box.Right - 1, seam).ToArgb(), captions.GetPixel(inside.X, inside.Y).ToArgb(),
                            bitmap.GetPixel(box.Right - 1, bottom ? 0 : strip.Height - 1).ToArgb(), palette.Surface.ToArgb(), fill.ToArgb()));
                    if (colored)
                        for (int i = 0; i < pad; i++)
                            Check(bitmap.GetPixel(box.Right - 1 - i, strip.Height / 2).ToArgb() == fill.ToArgb(),
                                "The notebook fill must be visible after the last tab.");
                    int firstInk = box.Bottom, lastInk = -1;
                    bool solidInk = false;
                    int inkDistance = Math.Abs(ink.R-fill.R) + Math.Abs(ink.G-fill.G) + Math.Abs(ink.B-fill.B);
                    for (int x = box.Left + label.Padding.Left; x < box.Right - label.Padding.Right; x++)
                        for (int y = box.Top; y < box.Bottom; y++)
                        {
                            Color pixel = captions.GetPixel(x, y);
                            if (pixel.ToArgb() == ink.ToArgb()) solidInk = true;
                            int distance = Math.Abs(pixel.R-fill.R) + Math.Abs(pixel.G-fill.G) + Math.Abs(pixel.B-fill.B);
                            if (distance < inkDistance / 3) continue;
                            firstInk = Math.Min(firstInk, y);
                            lastInk = Math.Max(lastInk, y);
                        }
                    Check(solidInk && Math.Abs((firstInk - box.Top) - (box.Bottom - 1 - lastInk)) <= HostChrome.Px(3, chrome.Dpi),
                        "Caption ink falls off center for " + label.Text + " at " + chrome.Dpi + " DPI: " + firstInk + ".." + lastInk + " in " + box.Height + " pixels.");
                    if (label.Pin != null)
                        CheckPinAppearance(label, fill, chrome.Dpi);
                }
            }
            Color starBackground = palette.Background(star);
            Color nextBackground = palette.Background(nextTool);
            int markWidth = palette.MenuEmblemSize;
            var toolBody = TabBody(first, bottom, chrome.HighContrast);
            int markLeft = star.Bounds.Left + (star.Width - markWidth) / 2;
            int markTop = toolBody.Top + (toolBody.Height - markWidth) / 2;
            int starCenter = markLeft + markWidth / 2;
            using (var emblem = new Bitmap(markWidth, markWidth))
            {
                using (var g = Graphics.FromImage(emblem))
                {
                    palette.Artwork.DrawIcon(g, new Rectangle(0, 0, markWidth, markWidth));
                }
                int ink = 0, matches = 0;
                for (int x = 0; x < markWidth; x++)
                    for (int y = 0; y < markWidth; y++)
                    {
                        var expected = emblem.GetPixel(x, y);
                        // Compare the opaque part of the emblem independently of the tab face under its antialiased edges.
                        if (expected.A < 252) continue;
                        ink++;
                        var actual = bitmap.GetPixel(markLeft + x, markTop + y);
                        if (Math.Abs(actual.R - expected.R) <= 4 && Math.Abs(actual.G - expected.G) <= 4 &&
                            Math.Abs(actual.B - expected.B) <= 4) matches++;
                    }
                Check(ink > markWidth * markWidth / 4 && matches >= ink * .95,
                    "The MoreTabs emblem at " + chrome.Dpi + " DPI matched " + matches + "/" + ink +
                    " pixels at (" + markLeft + "," + markTop + "), button " + star.Bounds + ", inset " + strip.LeadingToolInset +
                    ", body " + toolBody + ", bottom dock " + bottom + ", high contrast " + chrome.HighContrast + ".");
            }
            for (int x = strip.MenuTabBounds.Left; x < strip.MenuTabBounds.Right; x++)
                for (int y = 0; y < HostChrome.Px(3, chrome.Dpi); y++)
                    Check(bitmap.GetPixel(x, FlatEdgeY(star, bottom, y)).ToArgb() == toolsFill.ToArgb(),
                        "The Tools stripe must span the full shared tab in its surrounding band color.");
            Check(bitmap.GetPixel(starCenter, FlatEdgeY(star, bottom, HostChrome.Px(3, chrome.Dpi))).ToArgb() == starBackground.ToArgb() &&
                bitmap.GetPixel(star.Bounds.Left, FlatEdgeY(star, !bottom, 0)).ToArgb() == toolsFill.ToArgb() &&
                bitmap.GetPixel(strip.MenuTabBounds.Right - 1, FlatEdgeY(star, !bottom, 0)).ToArgb() == toolsFill.ToArgb() &&
                bitmap.GetPixel(star.Bounds.Right - 1, FlatEdgeY(star, !bottom, 2 * edge)).ToArgb() == starBackground.ToArgb() &&
                bitmap.GetPixel(nextTool.Bounds.Left, FlatEdgeY(star, !bottom, 2 * edge)).ToArgb() == nextBackground.ToArgb(),
                "Only the two outside corners of the shared Tools tab should be rounded.");
            var resting = strip.Items.OfType<PageTabButton>().First(t => !t.Checked && !t.Selected && t.Placement == ToolStripItemPlacement.Main);
            CheckToolsFace(strip, bitmap, resting, 2 * edge);
            if (!chrome.HighContrast)
            {
                int middle = star.Bounds.Top + star.Height / 2;
                var border = bitmap.GetPixel(resting.Bounds.Left, middle).ToArgb();
                Check(bitmap.GetPixel(star.Bounds.Left, middle).ToArgb() == border &&
                    bitmap.GetPixel(strip.MenuTabBounds.Right - 1, middle).ToArgb() == border &&
                    bitmap.GetPixel(nextTool.Bounds.Left, FlatEdgeY(star, !bottom, 0)).ToArgb() == border,
                    "The shared Tools perimeter must match the inactive page tab outline.");
            }
            foreach (var divider in dividers)
            {
                int x = divider.Bounds.Left + divider.Width / 2;
                var left = strip.Items[strip.Items.IndexOf(divider) - 1];
                var right = strip.Items[strip.Items.IndexOf(divider) + 1];
                int y = divider.Bounds.Top + divider.Height / 2;
                if (left.Placement == ToolStripItemPlacement.Main && right.Placement == ToolStripItemPlacement.Main)
                {
                    var leftTab = left as PageTabButton;
                    var rightTab = right as PageTabButton;
                    int leftGap = x - (leftTab == null ? tools.Right : leftTab.Group.Right);
                    int rightGap = (rightTab == null ? right.Bounds.Left : rightTab.Group.Left) - x - 1;
                    Check(leftGap > 0 && (leftGap == rightGap || (right == strip.MoreTabs && rightGap >= leftGap)),
                        "Divider gaps in pixels: left " + leftGap + ", right " + rightGap);
                    for (int gap = 1; gap <= leftGap; gap++)
                        Check(bitmap.GetPixel(x - gap, y).ToArgb() == palette.Surface.ToArgb() &&
                            bitmap.GetPixel(x + gap, y).ToArgb() == palette.Surface.ToArgb(), "A divider gap contains painted pixels.");
                }
                Check(bitmap.GetPixel(x, y).ToArgb() != palette.Surface.ToArgb() &&
                    bitmap.GetPixel(x, divider.Bounds.Top + edge).ToArgb() == palette.Surface.ToArgb(),
                    "Missing or full-height group divider at " + divider.Bounds);
            }
            foreach (var tab in strip.Items.OfType<PageTabButton>().Where(t => t.Placement == ToolStripItemPlacement.Main))
            {
                Color marker = palette.MarkerFor(tab);
                for (int x = tab.Bounds.Left; x < tab.Bounds.Right; x++)
                    for (int y = 0; y < HostChrome.Px(3, chrome.Dpi); y++)
                        Check(bitmap.GetPixel(x, FlatEdgeY(tab, bottom, y)).ToArgb() == marker.ToArgb(),
                            "Missing full-width section color on " + (tab.Checked ? "active" : "inactive") + " tab.");
                Color fill = palette.Background(tab);
                if (!tab.Checked && !tab.Selected && !tab.Pressed && !chrome.HighContrast && chrome.Surface.R >= 200)
                    Check(fill.ToArgb() == Color.White.ToArgb(), "An open, inactive page tab on a light Office surface must be white.");
                if (!chrome.HighContrast)
                {
                    int midY = tab.Bounds.Top + tab.Height / 2;
                    Color border = bitmap.GetPixel(tab.Bounds.Left, midY);
                    Check(border.GetBrightness() < fill.GetBrightness() &&
                        bitmap.GetPixel(tab.Bounds.Right - 1, midY).ToArgb() == border.ToArgb() &&
                        bitmap.GetPixel(tab.Bounds.Left + tab.Width / 2, FlatEdgeY(tab, !bottom, 0)).ToArgb() == border.ToArgb(),
                        "Each page tab needs a darker outline on both sides and along its rounded edge.");
                }
                var close = tab.CloseBounds;
                Check(!tab.PinBounds.IsEmpty && tab.PinBounds.Right <= tab.BookmarkBounds.Left &&
                    !tab.BookmarkBounds.IsEmpty && tab.BookmarkBounds.Right <= close.Left && tab.PinBounds.Left == 0,
                    "The page face must begin with Pin followed by Bookmark.");
                var body = TabBody(tab, bottom, chrome.HighContrast);
                int cx = tab.Bounds.Left + close.Left + (close.Width - 1) / 2, cy = body.Top + (body.Height - 1) / 2;
                int arm = HostChrome.Px(2, chrome.Dpi);
                Check(tab.Padding.Right >= close.Width && bitmap.GetPixel(cx-arm, cy-arm).ToArgb() != fill.ToArgb() &&
                    bitmap.GetPixel(cx+arm, cy-arm).ToArgb() != fill.ToArgb() && bitmap.GetPixel(cx, cy).ToArgb() != fill.ToArgb(),
                    "A page tab is missing a visible close glyph or space between the title and the glyph.");
                int firstInk = body.Bottom, lastInk = body.Top - 1;
                for (int y = body.Top; y < body.Bottom; y++)
                    for (int x = cx - 2 * arm; x <= cx; x++)
                        if (bitmap.GetPixel(x, y).ToArgb() != fill.ToArgb())
                        {
                            firstInk = Math.Min(firstInk, y);
                            lastInk = Math.Max(lastInk, y);
                        }
                Check(firstInk <= lastInk && Math.Abs((firstInk - body.Top) - (body.Bottom - 1 - lastInk)) <= 1,
                    "The close icon must have equal padding between the section stripe and the rounded border at " + chrome.Dpi + " DPI.");
                Check(fill.ToArgb() != marker.ToArgb() && bitmap.GetPixel(tab.Bounds.Left + 2 * edge,
                    FlatEdgeY(tab, bottom, HostChrome.Px(3, chrome.Dpi))).ToArgb() == fill.ToArgb(), "Incorrect section stripe thickness.");
                Check(bitmap.GetPixel(tab.Bounds.Left + 2 * edge, FlatEdgeY(tab, bottom, HostChrome.Px(3, chrome.Dpi) + edge)).ToArgb() == fill.ToArgb() &&
                    bitmap.GetPixel(tab.Bounds.Left + tab.Width / 2, FlatEdgeY(tab, !bottom, 2 * edge)).ToArgb() == fill.ToArgb(),
                    "Tab body fill does not match its selection state.");
            }
            Color behind = active.Group.GroupFill.IsEmpty ? palette.Surface : active.Group.GroupFill;
            Check(bitmap.GetPixel(b.Left + edge - 1, FlatEdgeY(active, !bottom, 0)).ToArgb() == behind.ToArgb() &&
                bitmap.GetPixel(b.Right - edge, FlatEdgeY(active, !bottom, 0)).ToArgb() == behind.ToArgb(),
                "The active tab's corners facing the editor are not rounded.");
            return bitmap;
        }
        catch { bitmap.Dispose(); throw; }
    }

    private static void CheckToolsFace(PageStrip strip, Bitmap image, PageTabButton inactive, int inset)
    {
        var face = image.GetPixel(inactive.Bounds.Left + inactive.Width / 2, FlatEdgeY(inactive, !strip.AtBottom, inset));
        foreach (var tool in strip.Items.Cast<ToolStripItem>().Where(t => strip.IsToolsTabItem(t) &&
            t.Placement == ToolStripItemPlacement.Main && t.Available && !t.Selected && !t.Pressed && t.Width > 2 * inset + 2))
        {
            var button = tool as ToolStripButton;
            if (button != null && button.Checked) continue;
            // A glyph can extend into the top or bottom scanline, especially at fractional scaling.
            var interior = Rectangle.Inflate(tool.Bounds, -inset, -inset);
            int matching = 0;
            for (int y = interior.Top; y < interior.Bottom; y++)
                for (int x = interior.Left; x < interior.Right; x++)
                    if (image.GetPixel(x, y).ToArgb() == face.ToArgb()) matching++;
            Check(((TabRenderer)strip.Renderer).Background(tool).ToArgb() == face.ToArgb() &&
                matching > interior.Width * interior.Height / 5, tool.Name + " did not paint the resting page-tab fill.");
        }
    }

    private static void CheckCaptionAlignment(PageStrip strip)
    {
        var labels = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Where(l => l.Visible).ToArray();
        var tools = labels.Single(l => l.Text == "Tools");
        var pinned = labels.Single(l => l.Pinned);
        var notebook = labels.First(l => l.Notebook != null);
        var bounds = labels.Select(l => l.Bounds).ToArray();
        string active = strip.ActiveTabKey;
        var expected = new[] { ContentAlignment.MiddleLeft, ContentAlignment.MiddleCenter, ContentAlignment.MiddleRight, ContentAlignment.MiddleLeft };
        var sources = new[] { tools, notebook, pinned, tools };
        for (int i = 0; i < expected.Length; i++)
        {
            PrototypeTests.ClickCaption(sources[i], right: i == 0);
            Check(labels.All(l => l.TextAlign == expected[i]) && labels.Select(l => l.Bounds).SequenceEqual(bounds) && active == strip.ActiveTabKey,
                "Clicking " + sources[i].Text + " must give every label " + expected[i] + " alignment without moving or selecting tabs.");
            using (var image = new Bitmap(tools.Width, tools.Height))
            {
                tools.DrawToBitmap(image, tools.ClientRectangle);
                int textEnd = tools.Controls.OfType<FloatiePicker>().Single().Left;
                int left = textEnd, right = -1;
                for (int x = tools.Padding.Left; x < textEnd; x++)
                    for (int y = 0; y < tools.Height; y++)
                        if (image.GetPixel(x, y).ToArgb() == tools.ForeColor.ToArgb())
                        {
                            left = Math.Min(left, x);
                            right = Math.Max(right, x);
                        }
                int leftSpace = left - tools.Padding.Left, rightSpace = textEnd - right - 1;
                int tolerance = HostChrome.Px(3, ((TabRenderer)strip.Renderer).Dpi);
                Check(right >= left && (expected[i] == ContentAlignment.MiddleCenter ? Math.Abs(leftSpace - rightSpace) <= tolerance :
                    expected[i] == ContentAlignment.MiddleRight ? rightSpace <= tolerance : leftSpace <= tolerance),
                    "Painted Tools text missed its " + expected[i] + " alignment.");
            }
        }
        Console.WriteLine("PASS all group labels cycle together on left click and stay put on right click.");
    }

    internal static void Live(PageStrip strip, NativeLayout layout, string fixtureDirectory)
    {
        var chrome = layout.Appearance(true);
        strip.ApplyAppearance(chrome);
        var schedule = strip.Items.OfType<PageTabButton>().ElementAt(1);
        var active = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
        if (!chrome.HighContrast && !chrome.SectionBand.IsEmpty && !active.SectionColor.IsEmpty)
            Check(((TabRenderer)strip.Renderer).MarkerFor(active).ToArgb() == chrome.SectionBand.ToArgb(),
                "The selected tab stripe differs from OneNote's visible section band.");
        TogglePin(strip, schedule, true);
        using (CheckStrip(strip, chrome)) { }
        using (var bitmap = new Bitmap(strip.Host.Width, strip.Host.Height))
        {
            strip.Host.DrawToBitmap(bitmap, strip.Host.ClientRectangle);
            bitmap.Save(Path.Combine(fixtureDirectory, "MoreTabs-strip.png"), ImageFormat.Png);
        }
        TogglePin(strip, schedule, false);
        Check(active.Checked, "Unpinning switched the active tab.");
        CheckGroupDividers(strip);
        Console.WriteLine("PASS MoreTabs emblem, group boundaries and pin/unpin from the tab with the active tab preserved.");
        Console.WriteLine("PASS tab rendering in OneNote: surface #{0:X6}, MoreTabs emblem X={1}px ({2}), DPI {3}; square top and rounded lower corners.",
            chrome.Surface.ToArgb() & 0xffffff, chrome.Inset, !layout.VerticalTabs && chrome.Measured ? "measured notebook icon" : "default inset", chrome.Dpi);
    }
    internal static void TogglePin(PageStrip strip, PageTabButton button, bool pin)
    {
        var slot = (SavedTab)button.Tag;
        var list = button.Group.ListButton;
        if (list != null && list.Available && (!button.Available || list.DropDown.Visible))
        {
            bool open = list.DropDown.Visible;
            if (!open) list.ShowDropDown();
            var row = list.DropDownItems.OfType<PageMenuRow>().Single(r => (string)r.Tag == slot.Key);
            PrototypeTests.ClickInlineTarget(row, row.PinBounds);
            if (!open && !list.IsDisposed)
            {
                list.HideDropDown();
                Application.DoEvents(); // The last row can release its list button after mouse-up.
            }
        }
        else if (button.Available) PrototypeTests.ClickInlineTarget(button, button.PinBounds);
        else
        {
            strip.MoreTabs.ShowDropDown();
            var row = strip.MoreTabs.DropDownItems.OfType<PageTabButton>().Single(r => ((SavedTab)r.Tag).Key == slot.Key);
            PrototypeTests.ClickInlineTarget(row, row.PinBounds);
            strip.MoreTabs.HideDropDown();
        }
        Check(((SavedTab)button.Tag).Pinned == pin, "The tab pin did not change " + slot.Page.BookmarkTitle + ".");
    }
}
