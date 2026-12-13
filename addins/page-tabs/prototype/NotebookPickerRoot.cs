using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;

// One instance per opening. Insert discovered rows without replacing the user's open submenu.
internal sealed class NotebookPickerRoot
{
    private static readonly string[] Labels = { "Bookmarked - OneDrive", "Bookmarked - Local", "Bookmarked - Closed notebooks",
        "OneDrive", "Local", "Closed notebooks" };
    private readonly HierarchyPickerMenu menu;
    private readonly int footer;
    private readonly IPages pages;
    private readonly BookmarkPicker bookmarks;
    private readonly Func<XElement, ToolStripMenuItem> makeRow;
    private readonly HashSet<string> paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> ids = new HashSet<string>(StringComparer.Ordinal);
    private readonly ToolStripLabel[] headers = new ToolStripLabel[Labels.Length];
    private readonly int[] counts = new int[Labels.Length];
    private bool openListRead;
    private bool discoveryFinished;
    private int commands;
    private ToolStripItem emptyClosed;

    internal NotebookPickerRoot(HierarchyPickerMenu menu, int footer, IPages pages, BookmarkPicker bookmarks,
        Func<XElement, ToolStripMenuItem> makeRow)
    {
        this.menu = menu; this.footer = footer; this.pages = pages; this.bookmarks = bookmarks; this.makeRow = makeRow;
    }

    private void Add(IEnumerable<XElement> nodes)
    {
        menu.SuspendLayout();
        try
        {
            foreach (var source in nodes.Where(n => n.Name.LocalName == "Notebook"))
            {
                var node = source;
                string path = NotebookDiscovery.Location((string)node.Attribute("path"));
                if (node.Attribute("ID") == null && path.Length > 0)
                {
                    node = new XElement(node);
                    node.SetAttributeValue("ID", NotebookDiscovery.PathId + path);
                }
                var book = BookmarkNotebook.FromXml(node);
                if (book == null || (path.Length != 0 && paths.Contains(path)) || !ids.Add(book.Id)) continue;
                if (path.Length != 0) paths.Add(path);
                var row = (PickerRow)makeRow(node);
                int bucket = Bucket(book);
                Insert(row, bucket);
                row.Deleted = delegate { Remove(row, bucket); ShowEmptyClosed(); };
                row.BookmarkChanged = delegate {
                    int next = Bucket(book);
                    if (next == bucket) return;
                    menu.SuspendLayout();
                    try
                    {
                        Remove(row, bucket);
                        Insert(row, next);
                        bucket = next;
                    }
                    finally { menu.ResumeLayout(true); }
                };
            }
        }
        finally { menu.ResumeLayout(true); }
    }

    private int Bucket(BookmarkNotebook book)
    {
        int group = openListRead && book.Id.StartsWith(NotebookDiscovery.PathId, StringComparison.Ordinal) ? 2 :
            NotebookDiscovery.Cloud(book.Path) ? 0 : 1;
        return (bookmarks.IsBookmarked(book) ? 0 : 3) + group;
    }

    private void Remove(PickerRow row, int bucket)
    {
        menu.Items.Remove(row);
        if (--counts[bucket] != 0) return;
        headers[bucket].Dispose();
        headers[bucket] = null;
    }

    private void Insert(PickerRow row, int bucket)
    {
        if ((bucket == 2 || bucket == 5) && emptyClosed != null)
        {
            emptyClosed.Dispose();
            emptyClosed = null;
            headers[5].Dispose();
            headers[5] = null;
        }
        int start = commands;
        for (int i = 0; i < bucket; i++) if (headers[i] != null) start += 1 + counts[i];
        if (headers[bucket] == null)
        {
            headers[bucket] = new NotebookGroupLabel(menu, Labels[bucket]);
            menu.Items.Insert(start, headers[bucket]);
        }
        menu.Items.Insert(start + 1 + counts[bucket]++, row);
    }

    private void Append(ToolStripItem item) { menu.Items.Insert(menu.Items.Count - footer, item); }

    private void SizeCommand(ToolStripItem item)
    {
        uint dpi = ((TabRenderer)menu.Renderer).Dpi;
        item.AutoSize = false;
        item.Margin = Padding.Empty;
        item.Size = PickerRow.ItemSize(menu);
        if (item is ToolStripSeparator)
            item.Height = HostChrome.Px(7, dpi);
        else
        {
            item.TextAlign = ContentAlignment.MiddleLeft;
            int inset = HostChrome.Px(8, dpi);
            item.Padding = new Padding(inset, 0, inset, 0);
        }
    }

    private ToolStripMenuItem MessageRow(string text, bool enabled = false)
    {
        var item = new ToolStripMenuItem(text) { Enabled = enabled };
        SizeCommand(item);
        return item;
    }

    private void ShowEmptyClosed()
    {
        if (!discoveryFinished || counts[2] + counts[5] != 0 || headers[5] != null) return;
        int index = commands + counts.Sum() + headers.Count(h => h != null);
        headers[5] = new NotebookGroupLabel(menu, Labels[5]);
        menu.Items.Insert(index, headers[5]);
        emptyClosed = MessageRow("No known closed notebooks");
        menu.Items.Insert(index + 1, emptyClosed);
    }

    internal async void Load()
    {
        for (int i = menu.Items.Count - footer; i < menu.Items.Count; i++) SizeCommand(menu.Items[i]);
        var creation = pages as INotebookCreation;
        if (creation != null)
        {
            menu.Items.Insert(0, new PickerCreateCommand(menu, "New notebook...", null, creation.CreateNotebook,
                node => Add(new[] { node })));
            commands++;
        }
        try { Add(pages.PickerChildren("")); openListRead = true; }
        catch (Exception ex)
        {
            if (!(ex is COMException || ex is UnauthorizedAccessException || ex is XmlException)) throw;
            Append(MessageRow("Could not refresh open notebooks"));
        }
        var provider = pages as INotebookDiscovery;
        if (provider != null)
        {
            var cloudStatus = MessageRow("Checking OneDrive...");
            Append(cloudStatus);
            var browse = MessageRow("Open local notebook...", true);
            browse.Click += delegate { BrowseLocal(provider); };
            Append(browse);
            using (var cancel = new CancellationTokenSource())
            {
                ToolStripDropDownClosedEventHandler closed = delegate { cancel.Cancel(); };
                EventHandler disposed = delegate { cancel.Cancel(); };
                menu.Closed += closed;
                menu.Disposed += disposed;
                try
                {
                    await Task.WhenAll(LoadLocal(provider, cancel.Token), LoadCloud(provider, cloudStatus, cancel.Token));
                    if (cancel.IsCancellationRequested) return;
                }
                catch (OperationCanceledException) { return; }
                finally { menu.Closed -= closed; menu.Disposed -= disposed; }
            }
            discoveryFinished = true;
            ShowEmptyClosed();
        }
        if (ids.Count == 0 && provider == null && commands == 0) menu.Items.Insert(0, MessageRow("No notebooks found"));
    }

    private async Task LoadLocal(INotebookDiscovery provider, CancellationToken cancel)
    {
        try
        {
            var nodes = await provider.LocalNotebooks(paths.ToArray(), cancel);
            cancel.ThrowIfCancellationRequested();
            Add(nodes);
        }
        catch (Exception ex)
        {
            if (!(ex is IOException || ex is UnauthorizedAccessException)) throw;
            if (!cancel.IsCancellationRequested) Append(MessageRow("Could not read local notebook folder"));
        }
    }

    private async Task LoadCloud(INotebookDiscovery provider, ToolStripMenuItem status, CancellationToken cancel)
    {
        try
        {
            var result = await provider.CloudNotebooks(false, cancel);
            cancel.ThrowIfCancellationRequested();
            Add(result.Elements("Notebook"));
            if ((string)result.Attribute("status") != "connect")
            {
                menu.Items.Remove(status);
                status.Dispose();
                return;
            }
            status.Text = "Sign in at the MoreTabs cloud icon";
        }
        catch (InvalidOperationException ex)
        {
            if (cancel.IsCancellationRequested) return;
            status.Text = "Check OneDrive at the MoreTabs cloud icon";
            status.ToolTipText = ex.Message;
        }
        status.Enabled = false;
    }

    private static void BrowseLocal(INotebookDiscovery provider)
    {
        using (var dialog = new FolderBrowserDialog { Description = "Select a local OneNote notebook folder", ShowNewFolderButton = false })
        {
            if (dialog.ShowDialog() != DialogResult.OK) return;
            try
            {
                if (NotebookDiscovery.HasContents(dialog.SelectedPath) && provider.OpenExistingNotebook(dialog.SelectedPath) != null) return;
            }
            catch (COMException) { }
            MessageBox.Show("OneNote could not open this folder as a notebook.", "MoreTabs");
        }
    }
}

internal sealed class NotebookGroupLabel : ToolStripLabel
{
    private Font headingFont;

    internal NotebookGroupLabel(string text) : base(text)
    {
        AccessibleRole = AccessibleRole.StaticText;
        AccessibleName = text;
        AutoSize = false;
        Margin = Padding.Empty;
    }
    internal NotebookGroupLabel(HierarchyPickerMenu menu, string text) : this(text) { SetMetrics(menu); }

    internal void SetMetrics(HierarchyPickerMenu menu)
    {
        if (headingFont == null || !headingFont.FontFamily.Equals(menu.Font.FontFamily) ||
            headingFont.SizeInPoints != menu.Font.SizeInPoints)
        {
            var previous = headingFont;
            Font = headingFont = new Font(menu.Font, menu.Font.Style | FontStyle.Bold);
            if (previous != null) previous.Dispose();
        }
        uint dpi = ((TabRenderer)menu.Renderer).Dpi;
        Height = Math.Max(HostChrome.Px(23, dpi), Font.Height + HostChrome.Px(4, dpi));
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var menu = (HierarchyPickerMenu)Owner;
        var palette = (TabRenderer)menu.Renderer;
        Color face = palette.HighContrast ? SystemColors.Control : TabRenderer.Blend(palette.Surface, menu.Accent, 24);
        Color ink = palette.HighContrast ? SystemColors.ControlText : palette.NotebookInk(face);
        using (var brush = new SolidBrush(face)) e.Graphics.FillRectangle(brush, 0, 0, Width, Height);
        int inset = HostChrome.Px(8, palette.Dpi);
        TextRenderer.DrawText(e.Graphics, Text, Font, new Rectangle(inset, 0, Math.Max(0, Width - 2 * inset), Height), ink,
            TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter |
            TextFormatFlags.EndEllipsis | TextFormatFlags.PreserveGraphicsTranslateTransform | TextFormatFlags.PreserveGraphicsClipping);
    }

    protected override void Dispose(bool disposing)
    {
        base.Dispose(disposing);
        if (disposing && headingFont != null) headingFont.Dispose();
    }
}
