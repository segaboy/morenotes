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
        CheckAnchorLimits();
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
        Console.WriteLine("PASS Floaties: pinless picker, duplicate picks, saved references, both dock positions, read-only content, scrolling and removal.");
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
                var current = strip.Items.OfType<PageTabButton>().Single();
                if (!bottom)
                {
                    AppearanceTests.TogglePin(strip, current, true);
                    Check(current.Group == pinned && pinned.Floatie.Visible && icons.All(i => i.Visible) && active == strip.ActiveTabKey,
                        "Pinning a page hid the Floaties or replaced the active tab.");
                }
                source.FloatieXml = PageXml(bottom);
                Click(icons[0]);
                using (var viewer = Application.OpenForms.OfType<FloatieViewer>().Single())
                {
                    var anchor = icons[0].RectangleToScreen(icons[0].ClientRectangle);
                    Check(frame.RectangleToScreen(frame.ClientRectangle).Contains(viewer.Bounds) &&
                        (bottom ? viewer.Bottom == anchor.Top : viewer.Top == anchor.Bottom) &&
                        !anchor.IntersectsWith(viewer.Bounds), "The Floatie crossed its anchor or the OneNote frame.");
                    viewer.Viewport.UpdateLayout();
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
                    var originalLocation = viewer.Location;
                    var movement = new Size(11, 7);
                    frame.Location += movement;
                    strip.RefreshActive();
                    Check(viewer.Visible && viewer.Location == originalLocation + movement,
                        "Moving the editor detached a Floatie from its icon.");
                    viewer.Close();
                }
                Check(source.FloatieReads.SequenceEqual(new[] { "b/1" }) && navigations == 0 && source.Current == "a/1" &&
                    strip.ActiveTabKey == active && source.NotesCreated == 0 &&
                    !File.ReadAllText(path).Contains("fixture-only reference"), "Viewing a Floatie changed pages or saved page content.");
                if (!bottom)
                {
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
                }
            }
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

    private static string PageXml(bool large)
    {
        XNamespace one = "http://schemas.microsoft.com/office/onenote/2013/onenote";
        Func<string, XElement> paragraph = s => new XElement(one + "OE", new XElement(one + "T", new XCData(s)));
        var body = new XElement(one + "OEChildren", paragraph("<b>fixture-only reference</b>"));
        var cell = new XElement(one + "Cell", new XElement(one + "OEChildren", paragraph("Table cell")));
        body.Add(new XElement(one + "OE", new XElement(one + "Table", new XElement(one + "Row", cell))));
        body.Add(new XElement(one + "OE", new XElement(one + "Image", new XAttribute("format", "gif"),
            new XElement(one + "Data", "R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw=="))));
        if (large)
        {
            body.Add(paragraph(new string('W', 1600)));
            for (int i = 0; i < 90; i++) body.Add(paragraph("Reference line " + i));
        }
        return new XElement(one + "Page", new XAttribute("name", "Field card"), new XElement(one + "Outline", body)).ToString();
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
