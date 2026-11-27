using System;
using System.Collections.Generic;
using System.Drawing;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

internal sealed class StickyFloatiePicker : Form
{
    private readonly Action<SavedPage> keep;
    private readonly bool cloud;
    private readonly Func<List<SavedPage>> listClassic;
    private readonly ListBox notes = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false, FormattingEnabled = true };
    private readonly Label status = new Label { Dock = DockStyle.Fill, AutoSize = true, UseMnemonic = false };
    private readonly Button add = new Button { Text = "&Add Floatie", AutoSize = true, Enabled = false };
    private readonly Button retry = new Button { Text = "&Retry", AutoSize = true, Visible = false };
    private readonly CancellationTokenSource lifetime = new CancellationTokenSource();
    private bool loading;

    internal StickyFloatiePicker(Action<SavedPage> keep, TabRenderer palette, bool cloud, Func<List<SavedPage>> listClassic)
    {
        this.keep = keep;
        this.cloud = cloud;
        this.listClassic = listClassic;
        Text = AccessibleName = cloud ? "Choose a synced Sticky Note" : "Choose a Sticky Note from classic Outlook";
        notes.AccessibleName = cloud ? "Synced Sticky Notes" : "Sticky Notes from classic Outlook";
        BackColor = palette.Surface;
        ForeColor = palette.Ink;
        ShowInTaskbar = false;
        MinimizeBox = MaximizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.None;
        Font = SystemFonts.MessageBoxFont;
        ClientSize = new Size(HostChrome.Px(380, palette.Dpi), HostChrome.Px(285, palette.Dpi));
        MinimumSize = new Size(HostChrome.Px(260, palette.Dpi), HostChrome.Px(170, palette.Dpi));
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3,
            Padding = new Padding(HostChrome.Px(10, palette.Dpi)) };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        status.Text = "Loading Sticky Notes…";
        status.Margin = new Padding(0, 0, 0, HostChrome.Px(6, palette.Dpi));
        notes.ForeColor = palette.Ink;
        notes.BackColor = palette.Tab;
        notes.Format += delegate(object sender, ListControlConvertEventArgs e) {
            var page = e.ListItem as SavedPage;
            if (page != null) e.Value = page.BookmarkTitle;
        };
        notes.SelectedIndexChanged += delegate { add.Enabled = notes.SelectedItem is SavedPage; };
        notes.MouseDoubleClick += delegate(object sender, MouseEventArgs e) {
            if (e.Button == MouseButtons.Left && notes.IndexFromPoint(e.Location) != ListBox.NoMatches) AddSelection();
        };
        add.Click += delegate { AddSelection(); };
        retry.Click += async delegate { await LoadNotes(); };
        var close = new Button { Text = "Cancel", AutoSize = true, DialogResult = DialogResult.Cancel };
        close.Click += delegate { Close(); };
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = false,
            FlowDirection = FlowDirection.RightToLeft };
        foreach (var button in new[] { close, add, retry })
        {
            button.UseVisualStyleBackColor = false;
            button.BackColor = palette.Tab;
            button.ForeColor = palette.Ink;
            button.FlatStyle = FlatStyle.Flat;
            buttons.Controls.Add(button);
        }
        layout.Controls.Add(status, 0, 0);
        layout.Controls.Add(notes, 0, 1);
        layout.Controls.Add(buttons, 0, 2);
        Controls.Add(layout);
        AcceptButton = add;
        CancelButton = close;
        Shown += async delegate { await LoadNotes(); };
    }

    private async Task LoadNotes()
    {
        if (loading) return;
        loading = true;
        var token = lifetime.Token;
        try
        {
            retry.Visible = add.Enabled = false;
            notes.Items.Clear();
            status.Text = "Loading Sticky Notes…";
            var saved = await (cloud ? CloudStickyNotes.ListAsync(token) : StickyNotes.RunAsync(listClassic, token));
            if (token.IsCancellationRequested || IsDisposed) return;
            notes.Items.AddRange(saved.ToArray());
            if (saved.Count == 0)
            {
                status.Text = cloud ? "No synced Sticky Notes were found for this account." :
                    "No Sticky Notes were found in this Outlook profile.";
                retry.Visible = true;
                retry.Focus();
                return;
            }
            status.Text = "Choose a note to add to Pinned.";
            notes.SelectedIndex = 0;
            notes.Focus();
        }
        catch (OperationCanceledException)
        {
            if (token.IsCancellationRequested || IsDisposed) return;
            status.Text = "Sign-in was canceled.";
            retry.Visible = true;
            retry.Focus();
        }
        catch (InvalidOperationException error)
        {
            if (token.IsCancellationRequested || IsDisposed) return;
            status.Text = error.Message;
            retry.Visible = true;
            retry.Focus();
        }
        finally { loading = false; }
    }

    private void AddSelection()
    {
        var page = notes.SelectedItem as SavedPage;
        if (page == null) return;
        keep(page);
        if (!IsDisposed) Close();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing && !lifetime.IsCancellationRequested)
        {
            lifetime.Cancel();
            lifetime.Dispose();
        }
        base.Dispose(disposing);
    }
}
