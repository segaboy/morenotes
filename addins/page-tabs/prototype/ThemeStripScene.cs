using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

// Cache one composited layer for the whole strip. Each child window paints only its visible slice.
internal sealed class ThemeStripScene : IDisposable
{
    private Bitmap image, source;
    private Bitmap effectLayer, composite;
    private byte[] basePixels, effectPixels;
    private GroupAnimation lastEffect;
    private int lastFrame = -1;
    private Point lastTip;
    private int lastRadius;
    private bool lastBottom;

    internal void Paint(Graphics g, Rectangle bounds, Rectangle clip, TabRenderer palette, bool bottom, Point tip, GroupAnimation effect = null, bool animate = true)
    {
        var visible = Rectangle.Intersect(bounds, clip);
        if (visible.IsEmpty || visible.Width <= 0 || visible.Height <= 0) return;
        var art = palette.Artwork.StripPanorama;
        int radius = Math.Min(TabRenderer.CornerRadius(palette.Dpi), Math.Min(bounds.Width / 2, bounds.Height));
        tip.X = Math.Max(0, Math.Min(bounds.Width, tip.X));
        if (image == null || image.Size != bounds.Size || art != source ||
            tip != lastTip || bottom != lastBottom || radius != lastRadius)
        {
            var next = Render(art, bounds.Size, tip, radius, bottom);
            Dispose();
            image = next;
            source = art;
            lastTip = tip;
            lastBottom = bottom;
            lastRadius = radius;
        }
        var slice = new Rectangle(visible.Left - bounds.Left, visible.Top - bounds.Top, visible.Width, visible.Height);
        Bitmap layer = effect == null ? image : EffectFrame(effect, animate, palette.Dpi);
        g.DrawImage(layer, visible, slice, GraphicsUnit.Pixel);
    }

    // Blend inside the cached panorama's alpha mask so particles share its fade and rounded corners.
    private Bitmap EffectFrame(GroupAnimation effect, bool animate, uint dpi)
    {
        int frame = animate ? effect.Frame : 0;
        if (lastEffect == effect && lastFrame == (animate ? effect.VisibleFrame : 0)) return composite;
        var area = new Rectangle(Point.Empty, image.Size);
        if (effectLayer == null)
        {
            effectLayer = new Bitmap(image.Width, image.Height, PixelFormat.Format32bppPArgb);
            composite = new Bitmap(image.Width, image.Height, PixelFormat.Format32bppPArgb);
            basePixels = new byte[image.Width * image.Height * 4];
            effectPixels = new byte[basePixels.Length];
            CopyPixels(image, basePixels, false);
        }
        using (var g = Graphics.FromImage(effectLayer))
        {
            g.Clear(Color.Transparent);
            int previous = effect.Frame;
            try { effect.Frame = frame; effect.Paint(g, area, Point.Empty, area.Height, dpi); }
            finally { effect.Frame = previous; }
        }
        CopyPixels(effectLayer, effectPixels, false);
        for (int i = 0; i < basePixels.Length; i += 4)
        {
            int coverage = basePixels[i + 3], keep = 255 - effectPixels[i + 3];
            for (int c = i; c < i + 3; c++)
                effectPixels[c] = (byte)((effectPixels[c] * coverage + basePixels[c] * keep + 127) / 255);
            effectPixels[i + 3] = (byte)coverage;
        }
        CopyPixels(composite, effectPixels, true);
        lastEffect = effect;
        lastFrame = animate ? effect.VisibleFrame : 0;
        return composite;
    }

    private static void CopyPixels(Bitmap bitmap, byte[] pixels, bool write)
    {
        var data = bitmap.LockBits(new Rectangle(Point.Empty, bitmap.Size), write ? ImageLockMode.WriteOnly : ImageLockMode.ReadOnly, bitmap.PixelFormat);
        try
        {
            if (write) Marshal.Copy(pixels, 0, data.Scan0, pixels.Length);
            else Marshal.Copy(data.Scan0, pixels, 0, pixels.Length);
        }
        finally { bitmap.UnlockBits(data); }
    }

    private static Bitmap Render(Bitmap art, Size size, Point tip, int radius, bool bottom)
    {
        var area = new Rectangle(Point.Empty, size);
        using (var scene = new Bitmap(size.Width, size.Height, PixelFormat.Format32bppArgb))
        {
            // Narrow windows crop from the left so the theme's focal point stays in view.
            using (var g = Graphics.FromImage(scene)) ThemeSprites.DrawPanorama(g, art, area, anchorRight: true);
            ApplyFade(scene, tip, radius, bottom);
            var result = new Bitmap(size.Width, size.Height, PixelFormat.Format32bppPArgb);
            using (var g = Graphics.FromImage(result))
            using (var shape = TabRenderer.TabOutline(size.Width, size.Height, radius, bottom))
            using (var brush = new TextureBrush(scene, WrapMode.Clamp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.Half;
                if (radius == 0) g.FillRectangle(brush, area);
                else g.FillPath(brush, shape);
            }
            return result;
        }
    }

    private static void ApplyFade(Bitmap scene, Point tip, int radius, bool bottom)
    {
        const double minimumOpacity = .22;
        var data = scene.LockBits(new Rectangle(Point.Empty, scene.Size), ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
        try
        {
            var pixels = new byte[data.Stride * scene.Height];
            Marshal.Copy(data.Scan0, pixels, 0, pixels.Length);
            for (int y = 0; y < scene.Height; y++)
            {
                // Follow the same quarter circle as the trailing tab or caption at the free edge of the dock.
                double fromFreeEdge = bottom ? y + .5 - tip.Y : tip.Y - y - .5;
                double dy = Math.Min(radius, Math.Max(0, radius - fromFreeEdge));
                double edge = tip.X - radius + Math.Sqrt(radius * radius - dy * dy);
                double fadeWidth = Math.Max(1, (scene.Width - edge) * .75);
                int end = Math.Min(scene.Width, (int)Math.Ceiling(edge + fadeWidth));
                for (int x = 0, a = y * data.Stride + 3; x < end; x++, a += 4)
                {
                    double t = Math.Min(1, Math.Max(0, (x + .5 - edge) / fadeWidth));
                    double smooth = t * t * (3 - 2 * t);
                    pixels[a] = (byte)Math.Round(pixels[a] * (minimumOpacity + (1 - minimumOpacity) * smooth));
                }
            }
            Marshal.Copy(pixels, 0, data.Scan0, pixels.Length);
        }
        finally { scene.UnlockBits(data); }
    }

    public void Dispose()
    {
        if (image != null) { image.Dispose(); image = null; }
        if (effectLayer != null) { effectLayer.Dispose(); composite.Dispose(); effectLayer = composite = null; }
        basePixels = effectPixels = null;
        lastEffect = null;
        lastFrame = -1;
    }
}
