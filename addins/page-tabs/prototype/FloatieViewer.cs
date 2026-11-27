using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Controls;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using System.Windows.Input;
using Wpf = System.Windows;
using WpfButton = System.Windows.Controls.Button;

// The popup and its native window region use physical screen pixels.
// The document and header inside the region use WPF device-independent units.
internal sealed class FloatieViewer : Form
{
    private sealed class FrameOwner : IWin32Window
    {
        public IntPtr Handle { get; private set; }
        internal FrameOwner(IntPtr frame) { Handle = frame; }
    }

    internal readonly ScrollViewer Viewport;
    internal readonly WpfButton OpenTabButton;
    internal Rectangle CalloutBody { get; private set; }
    internal Point PointerTip { get; private set; }

    private readonly ElementHost host;
    private readonly Wpf.Size documentSize;
    private readonly Wpf.Size headerSize;
    private readonly uint dpi;
    private readonly Color outline;
    private GraphicsPath silhouette;
    private int cornerRadius;

    internal FloatieViewer(string pageXml, string fallbackTitle, TabRenderer palette,
        BookmarkNotebook sourceNotebook = null, Action openInTab = null)
    {
        var page = new FloatieContent(pageXml, fallbackTitle, palette);
        page.Body.Measure(new Wpf.Size(Double.PositiveInfinity, Double.PositiveInfinity));
        documentSize = page.Body.DesiredSize;
        dpi = palette.Dpi;
        outline = palette.HighContrast ? page.Foreground : Color.FromArgb(140, page.Foreground);
        Viewport = new ScrollViewer {
            Content = page.Body, Background = FloatieContent.Brush(page.Background),
            HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            CanContentScroll = false, Focusable = true
        };
        var content = new Grid { Background = Viewport.Background };
        content.RowDefinitions.Add(new RowDefinition { Height = Wpf.GridLength.Auto });
        content.RowDefinitions.Add(new RowDefinition());
        if (openInTab != null)
        {
            OpenTabButton = new FloatieTabButton(sourceNotebook, palette);
            OpenTabButton.Click += delegate {
                if (IsDisposed || Disposing) return;
                Close();
                openInTab();
            };
            OpenTabButton.Measure(new Wpf.Size(Double.PositiveInfinity, Double.PositiveInfinity));
            headerSize = OpenTabButton.DesiredSize;
            content.Children.Add(OpenTabButton);
        }
        Grid.SetRow(Viewport, 1);
        content.Children.Add(Viewport);
        content.PreviewKeyDown += delegate(object sender, System.Windows.Input.KeyEventArgs args) {
            if (args.Key == Key.Escape) { args.Handled = true; Close(); }
        };

        AccessibleName = Text = page.Title;
        FormBorderStyle = FormBorderStyle.None;
        StartPosition = FormStartPosition.Manual;
        AutoScaleMode = AutoScaleMode.None;
        ShowInTaskbar = false;
        BackColor = page.Background;
        DoubleBuffered = true;
        host = new ElementHost { Child = content, AccessibleName = page.Title };
        Controls.Add(host);
    }

    internal bool ShowAnchored(IntPtr frame, Rectangle hostClientScreen, Rectangle iconScreen, bool atBottom)
    {
        if (frame == IntPtr.Zero || !Place(hostClientScreen, iconScreen, atBottom)) return false;
        Show(new FrameOwner(frame));
        // The HWND now identifies its monitor and WPF's effective DPI.
        Reanchor(hostClientScreen, iconScreen, atBottom);
        if (IsDisposed) return false;
        Viewport.Focus();
        return true;
    }

    internal void Reanchor(Rectangle hostClientScreen, Rectangle iconScreen, bool atBottom)
    {
        if (!IsDisposed && !Place(hostClientScreen, iconScreen, atBottom)) Close();
    }

    private bool Place(Rectangle owner, Rectangle icon, bool atBottom)
    {
        var source = Wpf.PresentationSource.FromVisual(Viewport);
        double scale = source == null || source.CompositionTarget == null ? dpi / 96.0 :
            source.CompositionTarget.TransformToDevice.M11;
        uint screenDpi = (uint)Math.Round(96 * scale);
        int radius = TabRenderer.CornerRadius(screenDpi);
        int inset = HostChrome.Px(4, screenDpi);
        int tail = HostChrome.Px(8, screenDpi);
        var content = new Size(2 * inset + (int)Math.Ceiling(Math.Max(documentSize.Width, headerSize.Width) * scale),
            tail + 2 * inset + (int)Math.Ceiling((documentSize.Height + headerSize.Height) * scale));
        var bars = new Size((int)Math.Ceiling(Wpf.SystemParameters.VerticalScrollBarWidth * scale),
            (int)Math.Ceiling(Wpf.SystemParameters.HorizontalScrollBarHeight * scale));
        var bounds = Fit(owner, icon, atBottom, content, bars);
        if (bounds.Width <= 2 * inset || bounds.Height <= tail + 2 * inset) return false;
        var body = new Rectangle(0, atBottom ? 0 : tail, bounds.Width, bounds.Height - tail);
        var tip = new Point(Math.Max(0, Math.Min(bounds.Width - 1, icon.Left + icon.Width / 2 - bounds.Left)),
            atBottom ? bounds.Height - 1 : 0);
        if (Bounds != bounds) Bounds = bounds;
        if (body == CalloutBody && tip == PointerTip && radius == cornerRadius) return true;

        CalloutBody = body;
        PointerTip = tip;
        cornerRadius = radius;
        var shape = CalloutShape(body, tip, radius);
        if (silhouette != null) silhouette.Dispose();
        silhouette = shape;
        // Clipping the HWND makes the rounded corners and the space alongside the tip
        // transparent to both painting and mouse input over the underlying OneNote editor.
        Region = new Region(shape);
        host.Bounds = Rectangle.Inflate(body, -inset, -inset);
        Invalidate();
        return true;
    }

    private static GraphicsPath CalloutShape(Rectangle body, Point tip, int radius)
    {
        float left = body.Left + .5f, right = body.Right - .5f;
        float top = body.Top + .5f, bottom = body.Bottom - .5f;
        float r = Math.Min(radius, Math.Min((right - left) / 2, (bottom - top) / 2));
        float d = 2 * r;
        float half = Math.Min(radius, (right - left - d) / 2);
        float baseX = Math.Max(left + r + half, Math.Min(tip.X, right - r - half));
        var path = new GraphicsPath();
        path.AddArc(left, top, d, d, 180, 90);
        if (tip.Y < top)
        {
            path.AddLine(baseX - half, top, tip.X, tip.Y + .5f);
            path.AddLine(tip.X, tip.Y + .5f, baseX + half, top);
        }
        path.AddArc(right - d, top, d, d, 270, 90);
        path.AddArc(right - d, bottom - d, d, d, 0, 90);
        if (tip.Y > bottom)
        {
            path.AddLine(baseX + half, bottom, tip.X, tip.Y + .5f);
            path.AddLine(tip.X, tip.Y + .5f, baseX - half, bottom);
        }
        path.AddArc(left, bottom - d, d, d, 90, 90);
        path.CloseFigure();
        return path;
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
        // Start the card a little left of its icon so the pointer usually falls on a flat edge.
        int preferredLeft = icon.Left - Math.Min(icon.Width, width / 4);
        return new Rectangle(Math.Max(host.Left, Math.Min(preferredLeft, host.Right - width)),
            atBottom ? icon.Top - height : icon.Bottom, width, height);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        if (silhouette == null) return;
        e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
        using (var pen = new Pen(outline)) e.Graphics.DrawPath(pen, silhouette);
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

    protected override void Dispose(bool disposing)
    {
        if (disposing && silhouette != null) { silhouette.Dispose(); silhouette = null; }
        base.Dispose(disposing);
    }
}
