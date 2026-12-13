using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// The user's brief stays in this window until they explicitly copy the prompt.
internal sealed class ThemePromptDialog : Form
{
    private const string Instructions =
        "Create a MoreTabs theme using this guide. If you can’t open it, ask me for a copy.\r\n" +
        "https://raw.githubusercontent.com/segaboy/morenotes/main/addins/page-tabs/themes/README.md\r\n" +
        "\r\n" +
        "Use a 128 × 128 icon and matching bookmark colors in palette slot four. Fill in any missing details, validate the theme and attach one downloadable .moretabstheme file.";
    private const string Placeholder = "[Describe the theme you want here.]";
    private readonly RichTextBox instructions, idea;
    private readonly Label status;
    private readonly Font body, heading, title;
    private readonly uint dpi;

    private int Px(int value) { return HostChrome.Px(value, dpi); }

    internal ThemePromptDialog(TabRenderer palette, Action<string> copyText = null)
    {
        dpi = palette.Dpi;
        Text = "Create your own theme – MoreTabs";
        StartPosition = FormStartPosition.Manual;
        ShowIcon = ShowInTaskbar = MinimizeBox = false;
        AutoScaleMode = AutoScaleMode.None;
        BackColor = palette.Surface;
        ForeColor = palette.Ink;
        body = new Font("Segoe UI", Px(14), FontStyle.Regular, GraphicsUnit.Pixel);
        heading = new Font(body, FontStyle.Bold);
        title = new Font("Segoe UI", Px(22), FontStyle.Bold, GraphicsUnit.Pixel);
        Font = body;
        ClientSize = new Size(Px(724), Px(506));
        AutoScroll = true;
        var accent = palette.HighContrast ? SystemColors.Highlight : palette.Artwork.WordmarkInk(BackColor);
        var line = palette.HighContrast ? ForeColor : TabRenderer.Blend(BackColor, ForeColor, 32);
        var sheet = new Panel { Dock = DockStyle.Fill, MinimumSize = new Size(Px(540), Px(436)), Size = ClientSize };
        Controls.Add(sheet);
        const AnchorStyles across = AnchorStyles.Left | AnchorStyles.Right;
        const AnchorStyles top = AnchorStyles.Top | across, bottom = AnchorStyles.Bottom | across;
        var logo = new Panel { Size = new Size(MenuLogo.WidthForHeight(Px(23)), Px(23)), Top = Px(24),
            Anchor = AnchorStyles.Right | AnchorStyles.Top };
        logo.Left = sheet.Width - Px(24) - logo.Width;
        logo.Paint += delegate(object sender, PaintEventArgs e) {
            MenuLogo.Draw(e.Graphics, logo.ClientRectangle, BackColor, palette);
        };
        sheet.Controls.Add(logo);
        AddLabel(sheet, "Create your own theme", title, 17, 34, top).Width = logo.Left - Px(36);
        AddLabel(sheet, "This prompt works with most AI tools. For best results, choose one that generates high-quality images and can attach downloadable files.", body, 59, 57, top).ForeColor = palette.MutedInk;

        AddLabel(sheet, "Prompt for your AI", heading, 115, 23, top);
        instructions = AddEditor(sheet, "Prompt for your AI", 143, 154, top | AnchorStyles.Bottom, line, accent, 3);
        instructions.Text = Instructions;
        AddLabel(sheet, "Your theme idea", heading, 314, 22, bottom);
        AddLabel(sheet, "A few words are enough. Try “a moonlit forest with golden fireflies.”", body, 338, 24, bottom).ForeColor = palette.MutedInk;
        idea = AddEditor(sheet, "Your theme idea", 368, 64, bottom, line, accent, 0);
        var copy = new Button { Text = "Copy prompt", TabIndex = 1, Font = heading, FlatStyle = FlatStyle.Flat,
            Anchor = AnchorStyles.Right | AnchorStyles.Bottom, Bounds = new Rectangle(Px(458), Px(450), Px(142), Px(36)),
            BackColor = accent, ForeColor = palette.HighContrast ? SystemColors.HighlightText : palette.NotebookInk(accent) };
        copy.FlatAppearance.BorderSize = 0;
        copy.Click += delegate { CopyPrompt(copyText ?? Clipboard.SetText); };
        var close = new Button { Text = "Close", TabIndex = 2, FlatStyle = FlatStyle.Flat,
            Anchor = AnchorStyles.Right | AnchorStyles.Bottom, Bounds = new Rectangle(Px(612), Px(450), Px(88), Px(36)) };
        close.FlatAppearance.BorderColor = line;
        close.Click += delegate { Close(); };
        sheet.Controls.AddRange(new Control[] { copy, close });
        CancelButton = close;
        status = AddLabel(sheet, "", body, 446, 54, bottom);
        status.Width = copy.Left - Px(36);
        status.ForeColor = palette.MutedInk;
        instructions.TextChanged += delegate { UpdateHint(); };
        idea.TextChanged += delegate { UpdateHint(); };
        UpdateHint();
        ActiveControl = idea;
    }

    private Label AddLabel(Control parent, string text, Font font, int y, int height, AnchorStyles anchor)
    {
        var label = new Label { Text = text, Font = font, UseMnemonic = false, Anchor = anchor,
            Bounds = new Rectangle(Px(22), Px(y), parent.Width - Px(44), Px(height)) };
        parent.Controls.Add(label);
        return label;
    }

    private RichTextBox AddEditor(Control parent, string name, int y, int height, AnchorStyles anchor, Color line, Color accent, int order)
    {
        var border = new Panel { TabIndex = order, Anchor = anchor, BackColor = line, Padding = new Padding(Px(1)),
            Bounds = new Rectangle(Px(24), Px(y), parent.Width - Px(48), Px(height)) };
        var inset = new Panel { BackColor = BackColor, Dock = DockStyle.Fill, Padding = new Padding(Px(10), Px(7), Px(4), Px(7)) };
        var editor = new RichTextBox { AccessibleName = name, DetectUrls = false, BorderStyle = BorderStyle.None,
            BackColor = BackColor, ForeColor = ForeColor, Dock = DockStyle.Fill, ScrollBars = RichTextBoxScrollBars.Vertical };
        editor.Enter += delegate { border.BackColor = accent; };
        editor.Leave += delegate { border.BackColor = line; };
        inset.Controls.Add(editor);
        border.Controls.Add(inset);
        parent.Controls.Add(border);
        return editor;
    }

    private void UpdateHint()
    {
        status.Text = String.IsNullOrWhiteSpace(idea.Text) ? "Add your idea here or after you paste the prompt." :
            "Copy both parts, then paste them into your AI tool.";
    }

    private void CopyPrompt(Action<string> copy)
    {
        string brief = idea.Text.Trim();
        try
        {
            string prompt = instructions.Text.TrimEnd() + "\n\nMy theme idea\n" + (brief.Length == 0 ? Placeholder : brief);
            copy(prompt.Replace("\n", Environment.NewLine));
            status.Text = brief.Length == 0 ? "Copied. Replace the bracketed line with your idea." : "Copied. Paste the prompt into your AI tool.";
        }
        catch (ExternalException) { status.Text = "Clipboard busy. Please try copying again."; }
    }

    internal void ShowFor(IntPtr frame)
    {
        var work = Screen.FromHandle(frame).WorkingArea;
        var owner = NativeLayout.ClientScreenBounds(frame);
        MinimumSize = new Size(Math.Min(work.Width, Px(580)), Math.Min(work.Height, Px(490)));
        Size = new Size(Math.Min(Width, work.Width), Math.Min(Height, work.Height));
        Location = new Point(Math.Max(work.Left, Math.Min(work.Right - Width, owner.Left + (owner.Width - Width) / 2)),
            Math.Max(work.Top, Math.Min(work.Bottom - Height, owner.Top + (owner.Height - Height) / 2)));
        Show(new OneNoteFrameOwner(frame));
    }

    protected override void Dispose(bool disposing)
    {
        base.Dispose(disposing);
        if (disposing) { body.Dispose(); heading.Dispose(); title.Dispose(); }
    }
}
