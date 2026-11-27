using System;
using System.Drawing;
using System.Drawing.Drawing2D;

// A single row of colors from OneNote's navigation background, in native header coordinates.
internal sealed class NavigationBackdrop : IEquatable<NavigationBackdrop>
{
    private readonly Color[] colors;
    private readonly ColorBlend blend;

    private NavigationBackdrop(Color[] colors)
    {
        this.colors = colors;
        var positions = new float[colors.Length];
        for (int i = 0; i < positions.Length; i++) positions[i] = i / (float)(positions.Length - 1);
        blend = new ColorBlend { Colors = colors, Positions = positions };
    }

    internal static NavigationBackdrop FromSamples(Color[] samples, out Color representative)
    {
        representative = Color.Empty;
        int first = Array.FindIndex(samples, c => !c.IsEmpty);
        if (first < 0) return null;
        var colors = new Color[samples.Length];
        int previous = first;
        for (int i = 0; i <= first; i++) colors[i] = samples[first];
        for (int i = first + 1; i < samples.Length; i++)
        {
            if (samples[i].IsEmpty) continue;
            for (int j = previous + 1; j < i; j++)
                colors[j] = Interpolate(samples[previous], samples[i], (j - previous) / (double)(i - previous));
            colors[i] = samples[i];
            previous = i;
        }
        for (int i = previous + 1; i < colors.Length; i++) colors[i] = colors[previous];
        representative = Interpolate(colors[(colors.Length - 1) / 2], colors[colors.Length / 2], 0.5);
        int rgb = colors[0].ToArgb();
        return Array.Exists(colors, c => c.ToArgb() != rgb) ? new NavigationBackdrop(colors) : null;
    }

    private static Color Interpolate(Color a, Color b, double amount)
    {
        return Color.FromArgb(a.R + (int)Math.Round((b.R - a.R) * amount),
            a.G + (int)Math.Round((b.G - a.G) * amount), a.B + (int)Math.Round((b.B - a.B) * amount));
    }

    internal void Paint(Graphics graphics, Rectangle area, int originX, int width)
    {
        if (area.Width <= 0 || area.Height <= 0 || width <= 0) return;
        int end = originX + width;
        if (area.Left < originX)
            using (var left = new SolidBrush(colors[0]))
                graphics.FillRectangle(left, area.Left, area.Top, Math.Min(area.Right, originX) - area.Left, area.Height);
        if (area.Right > end)
            using (var right = new SolidBrush(colors[colors.Length - 1]))
                graphics.FillRectangle(right, Math.Max(area.Left, end), area.Top, area.Right - Math.Max(area.Left, end), area.Height);
        var middle = Rectangle.Intersect(area, new Rectangle(originX, area.Top, width, area.Height));
        if (middle.IsEmpty || middle.Width == 0) return;
        using (var brush = new LinearGradientBrush(new Point(originX, 0), new Point(end, 0), colors[0], colors[colors.Length - 1]))
        {
            brush.InterpolationColors = blend;
            graphics.FillRectangle(brush, middle);
        }
    }

    public bool Equals(NavigationBackdrop other)
    {
        if (ReferenceEquals(this, other)) return true;
        if (other == null || colors.Length != other.colors.Length) return false;
        for (int i = 0; i < colors.Length; i++)
            if (colors[i].ToArgb() != other.colors[i].ToArgb()) return false;
        return true;
    }
    public override bool Equals(object obj) { return Equals(obj as NavigationBackdrop); }
    public override int GetHashCode()
    {
        int hash = 17;
        foreach (var color in colors) hash = unchecked(hash * 31 + color.ToArgb());
        return hash;
    }
}
