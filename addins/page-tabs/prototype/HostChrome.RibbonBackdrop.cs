using System;
using System.Drawing;

internal sealed partial class HostChrome
{
    // A hidden navigation row cannot supply screen pixels. OneNote also paints
    // its window material above the ribbon and outside each edge of the ribbon card.
    internal static bool TryReadRibbonBackdrop(IntPtr ribbon, uint dpi, out Rectangle bounds,
        out Color surface, out NavigationBackdrop profile)
    {
        bounds = ScreenBounds(ribbon);
        surface = Color.Empty;
        profile = null;
        if (bounds.Width < Px(96, dpi) || bounds.Height < Px(40, dpi)) return false;

        int depth = Math.Max(3, Px(3, dpi));
        var samples = new Color[17];
        var gutters = new Color[2];
        if (!ReadBandStations(ribbon, bounds, bounds.Top + Px(3, dpi), depth, Px(3, dpi), samples) ||
            !ReadBandStations(ribbon, bounds, bounds.Bottom - Px(24, dpi), depth, Px(2, dpi), gutters)) return false;
        if (ResolveRibbonBackdrop(samples, gutters[0], gutters[1], out surface, out profile)) return true;

        // The Colorful title bar can be solid OneNote purple above a tinted
        // document, and White can paint an opaque white title. Check the card
        // actually has exposed margins at both ends before trusting their pixels.
        if (!HasOpaqueTitle(samples)) return false;
        Size insets;
        if (!TryReadRibbonInsets(ribbon, bounds.Size, dpi, out insets) ||
            Math.Min(insets.Width, insets.Height) <= Px(2, dpi)) return false;
        var lowerGutters = new Color[2];
        return ReadBandStations(ribbon, bounds, bounds.Bottom - Px(12, dpi), depth, Px(2, dpi), lowerGutters) &&
            ResolveBrandedRibbonBackdrop(samples, gutters, lowerGutters, out surface, out profile);
    }

    internal static bool ResolveRibbonBackdrop(Color[] samples, Color leftGutter, Color rightGutter,
        out Color surface, out NavigationBackdrop profile)
    {
        surface = Color.Empty;
        profile = null;
        if (samples.Length < 3 || leftGutter.IsEmpty || rightGutter.IsEmpty) return false;
        Color left = samples[0], right = samples[samples.Length - 1];
        // A ribbon card, title accent or overlaid control can have a uniform
        // top edge. Confirm both ends against the gutters near the navigation,
        // allowing for a small vertical change in the wallpaper tint.
        if (left.IsEmpty || right.IsEmpty || Distance(left, leftGutter) > 18 || Distance(right, rightGutter) > 18) return false;

        // Anchor the curve to the material closest to the page. A flat title
        // can still sit above a subtly tinted navigation area.
        var nearPage = new Color[samples.Length];
        for (int i = 0; i < samples.Length; i++)
        {
            var c = samples[i];
            if (c.IsEmpty) continue;
            double position = i / (double)(samples.Length - 1);
            nearPage[i] = Color.FromArgb(Shift(c.R, leftGutter.R - left.R, rightGutter.R - right.R, position),
                Shift(c.G, leftGutter.G - left.G, rightGutter.G - right.G, position),
                Shift(c.B, leftGutter.B - left.B, rightGutter.B - right.B, position));
        }
        return ResolveNavigationBand(nearPage, out surface, out profile);
    }

    private static int Shift(int channel, int leftDifference, int rightDifference, double position)
    {
        int delta = (int)Math.Round(leftDifference + (rightDifference - leftDifference) * position);
        return Math.Min(255, Math.Max(0, channel + delta));
    }

    private static bool HasOpaqueTitle(Color[] samples)
    {
        if (samples.Length < 3 || samples[0].IsEmpty || samples[samples.Length - 1].IsEmpty) return false;
        var first = samples[0];
        if (Distance(first, Color.FromArgb(0x77, 0x19, 0xAA)) > 8 && Distance(first, Color.White) > 4) return false;
        int visible = 0;
        foreach (var color in samples)
        {
            if (color.IsEmpty) continue;
            if (Distance(color, first) > 4) return false;
            visible++;
        }
        return visible * 3 >= 2 * samples.Length;
    }

    internal static bool ResolveBrandedRibbonBackdrop(Color[] top, Color[] upperGutters, Color[] lowerGutters,
        out Color surface, out NavigationBackdrop profile)
    {
        surface = Color.Empty;
        profile = null;
        if (!HasOpaqueTitle(top) || upperGutters.Length != 2 || lowerGutters.Length != 2) return false;
        for (int i = 0; i < lowerGutters.Length; i++)
        {
            var color = lowerGutters[i];
            int min = Math.Min(color.R, Math.Min(color.G, color.B)), max = Math.Max(color.R, Math.Max(color.G, color.B));
            if (upperGutters[i].IsEmpty || color.IsEmpty || min < 176 || max - min > 48 ||
                Distance(color, upperGutters[i]) > 6) return false;
        }
        if (Distance(lowerGutters[0], lowerGutters[1]) > 24) return false;
        // Only these endpoints were measured. Equal ends produce a solid surface.
        profile = NavigationBackdrop.FromSamples(lowerGutters, out surface);
        return true;
    }
}
