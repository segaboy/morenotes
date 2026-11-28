using System;
using System.Drawing;
using System.Text.RegularExpressions;
using System.Windows.Forms;

internal sealed class FloatieIconPicker : Form
{
    private readonly TextBox input;
    private readonly Font emojiFont;
    internal string SelectedEmoji { get { return input.Text.Trim(); } }

    // .NET Framework StringInfo separates joined emoji and skin tones. Treat a
    // flag, keycap, or sequence of joined pictographs as one icon in a shelf cell.
    private const string Pictograph = @"(?:[\u00A9\u00AE\u203C\u2049\u2122\u2139\u2194-\u21FF\u2300-\u23FF\u24C2\u25AA-\u27BF\u2934\u2935\u2B00-\u2BFF\u3030\u303D\u3297\u3299]|[\uD83C-\uD83E][\uDC00-\uDFFF])";
    private const string Component = Pictograph + @"\uFE0F?(?:\uD83C[\uDFFB-\uDFFF])?";
    private static readonly Regex Emoji = new Regex(@"\A(?:[0-9#*]\uFE0F?\u20E3|(?:\uD83C[\uDDE6-\uDDFF]){2}|" +
        @"\uD83C\uDFF4(?:\uDB40[\uDC20-\uDC7E])+\uDB40\uDC7F|" + Component + @"(?:\u200D" + Component + @")*)\z");

    internal static bool IsIcon(string value)
    {
        return !String.IsNullOrEmpty(value) && Emoji.IsMatch(value);
    }

    internal FloatieIconPicker(SavedPage page, TabRenderer palette)
    {
        Text = "Change Floatie icon";
        AccessibleDescription = page.BookmarkTitle;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterParent;
        ShowInTaskbar = MinimizeBox = MaximizeBox = false;
        AutoScaleMode = AutoScaleMode.None;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        BackColor = palette.Surface;
        ForeColor = palette.Ink;
        Font = SystemFonts.MessageBoxFont;
        int pad = HostChrome.Px(8, palette.Dpi);
        emojiFont = new Font("Segoe UI Emoji", HostChrome.Px(19, palette.Dpi), FontStyle.Regular, GraphicsUnit.Pixel);
        var layout = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Padding = new Padding(pad), Dock = DockStyle.Fill };
        var suggestions = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty };
        var options = new[] { "🎸", "🎵", "📚", "⭐", "📌", "💡", "🏠", "💪" };
        var names = new[] { "Guitar", "Musical note", "Books", "Star", "Pushpin", "Light bulb", "House", "Flexed biceps" };
        input = new TextBox { AccessibleName = "Emoji", Text = page.FloatieEmoji ?? "", Font = emojiFont,
            Dock = DockStyle.Fill, ForeColor = palette.Ink, BackColor = palette.Tab };
        for (int i = 0; i < options.Length; i++)
        {
            string preset = options[i];
            var button = new Button { Text = preset, Font = emojiFont, AccessibleName = names[i],
                Width = HostChrome.Px(35, palette.Dpi), Height = HostChrome.Px(35, palette.Dpi), Margin = new Padding(1),
                FlatStyle = FlatStyle.Flat };
            button.FlatAppearance.BorderColor = palette.GroupButtonFill(palette.Surface);
            int size = HostChrome.Px(27, palette.Dpi);
            var image = palette.HighContrast ? null : FloatieEmojiArt.RenderColor(preset, new Size(size, size), emojiFont.Size, palette.Ink);
            if (image != null)
            {
                button.Text = "";
                button.Image = image;
                button.Disposed += delegate { image.Dispose(); };
            }
            button.Click += delegate { input.Text = preset; DialogResult = DialogResult.OK; };
            suggestions.Controls.Add(button);
        }
        var label = new Label { Text = "Paste an emoji or press Windows + period.", AutoSize = true, Margin = new Padding(2, pad, 2, 2) };
        var apply = new Button { Text = "Use emoji", AutoSize = true, DialogResult = DialogResult.OK, Enabled = IsIcon(SelectedEmoji) };
        var cancel = new Button { Text = "Cancel", AutoSize = true, DialogResult = DialogResult.Cancel };
        var actions = new FlowLayoutPanel { AutoSize = true, Anchor = AnchorStyles.Right, WrapContents = false };
        actions.Controls.AddRange(new Control[] { apply, cancel });
        input.TextChanged += delegate { apply.Enabled = IsIcon(SelectedEmoji); };
        layout.Controls.Add(suggestions);
        layout.Controls.Add(label);
        layout.Controls.Add(input);
        layout.Controls.Add(actions);
        Controls.Add(layout);
        AcceptButton = apply;
        CancelButton = cancel;
        Shown += delegate { input.Select(); input.SelectAll(); };
    }

    protected override void Dispose(bool disposing)
    {
        base.Dispose(disposing);
        if (disposing) emojiFont.Dispose();
    }
}
