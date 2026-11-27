using System;
using System.Drawing;
using System.Windows.Controls;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using System.Windows.Input;
using Wpf = System.Windows;

// The frame owns the preview. Its bounds and the anchor are in physical screen pixels.
internal sealed class FloatieViewer : Form
{
    private sealed class FrameOwner : IWin32Window
    {
        public IntPtr Handle { get; private set; }
        internal FrameOwner(IntPtr frame) { Handle = frame; }
    }

    internal readonly ScrollViewer Viewport;
    private readonly Wpf.Size naturalSize;
    private readonly uint dpi;

    internal FloatieViewer(string pageXml, string fallbackTitle, TabRenderer palette)
    {
        var page = new FloatieContent(pageXml, fallbackTitle, palette);
        page.Body.Measure(new Wpf.Size(Double.PositiveInfinity, Double.PositiveInfinity));
        naturalSize = page.Body.DesiredSize;
        dpi = palette.Dpi;
        Viewport = new ScrollViewer {
            Content = page.Body, Background = FloatieContent.Brush(palette.Surface),
            HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            CanContentScroll = false, Focusable = true
        };
        var border = new Border {
            BorderThickness = new Wpf.Thickness(1), BorderBrush = FloatieContent.Brush(palette.MutedInk),
            Child = Viewport
        };
        border.PreviewKeyDown += delegate(object sender, System.Windows.Input.KeyEventArgs args) {
            if (args.Key == Key.Escape) { args.Handled = true; Close(); }
        };
        AccessibleName = Text = page.Title;
        FormBorderStyle = FormBorderStyle.None;
        StartPosition = FormStartPosition.Manual;
        AutoScaleMode = AutoScaleMode.None;
        ShowInTaskbar = false;
        BackColor = palette.Surface;
        Controls.Add(new ElementHost { Dock = DockStyle.Fill, Child = border, AccessibleName = page.Title });
    }

    internal bool ShowAnchored(IntPtr frame, Rectangle hostClientScreen, Rectangle iconScreen, bool atBottom)
    {
        if (frame == IntPtr.Zero) return false;
        var bounds = PreviewBounds(hostClientScreen, iconScreen, atBottom);
        if (bounds.IsEmpty) return false;
        Bounds = bounds;
        Show(new FrameOwner(frame));
        Viewport.Focus();
        return true;
    }

    internal void Reanchor(Rectangle hostClientScreen, Rectangle iconScreen, bool atBottom)
    {
        if (IsDisposed) return;
        var bounds = PreviewBounds(hostClientScreen, iconScreen, atBottom);
        if (bounds.IsEmpty) Close();
        else if (Bounds != bounds) Bounds = bounds;
    }

    private Rectangle PreviewBounds(Rectangle host, Rectangle icon, bool atBottom)
    {
        var source = Wpf.PresentationSource.FromVisual(Viewport);
        double scale = source == null || source.CompositionTarget == null ? dpi / 96.0 :
            source.CompositionTarget.TransformToDevice.M11;
        var content = new Size((int)Math.Ceiling((naturalSize.Width + 2) * scale),
            (int)Math.Ceiling((naturalSize.Height + 2) * scale));
        var bars = new Size((int)Math.Ceiling(Wpf.SystemParameters.VerticalScrollBarWidth * scale),
            (int)Math.Ceiling(Wpf.SystemParameters.HorizontalScrollBarHeight * scale));
        return Fit(host, icon, atBottom, content, bars);
    }

    internal static Rectangle Fit(Rectangle host, Rectangle icon, bool atBottom, Size contentSize, Size scrollbarSize)
    {
        if (!host.IntersectsWith(icon) || icon.Width <= 0 || icon.Height <= 0) return Rectangle.Empty;
        int heightLimit = atBottom ? icon.Top - host.Top : host.Bottom - icon.Bottom;
        if (heightLimit <= 0) return Rectangle.Empty;
        bool vertical = contentSize.Height > heightLimit;
        bool horizontal = contentSize.Width + (vertical ? scrollbarSize.Width : 0) > host.Width;
        vertical = contentSize.Height + (horizontal ? scrollbarSize.Height : 0) > heightLimit;
        int width = Math.Min(host.Width, contentSize.Width + (vertical ? scrollbarSize.Width : 0));
        int height = Math.Min(heightLimit, contentSize.Height + (horizontal ? scrollbarSize.Height : 0));
        return new Rectangle(Math.Max(host.Left, Math.Min(icon.Left, host.Right - width)),
            atBottom ? icon.Top - height : icon.Bottom, width, height);
    }

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        if (keyData != Keys.Escape) return base.ProcessCmdKey(ref msg, keyData);
        Close();
        return true;
    }

    protected override void OnDeactivate(EventArgs e)
    {
        base.OnDeactivate(e);
        if (Visible && !Disposing) Close();
    }
}
