using System.Drawing;

internal static class ThemeDescriptions
{
    internal static string For(ThemeDefinition theme)
    {
        if (theme.Description != null) return theme.Description;
        switch (theme.Id)
        {
            case "NotebookColors": return "Match the colors you set in OneNote";
            case "Fall": return "Red maples by a covered bridge";
            case "Winter": return "First light on a frozen lake";
            case "Spring": return "Pink petals over a meadow stream";
            case "Summer": return "White sails on a turquoise bay";
            case "Christmas": return "A snowy village aglow at dusk";
            case "alf": return "A flying saucer over Melmac";
            case "dream-theater": return "A golden clock on a moonlit stage";
            case "marillion": return "A jester's cap in the rain";
            case "racecar": return "Racing red and checkered flags";
            case "robocop": return "Detroit at night in steel blue";
            case "summer-postcard": return "A sunny coast in teal and coral";
            case "zappa": return "Brass, tape reels and a lava lamp";
            default: return theme.PaletteDescription ?? "Custom artwork and colors";
        }
    }

    // Packages can replace the art behind named effects. Their actual palette
    // describes the theme more reliably than the names of those effect slots.
    internal static string FromPalette(int[] palette)
    {
        string primary = ColorName(palette[0]);
        for (int i = 1; i < palette.Length; i++)
        {
            string accent = ColorName(palette[i]);
            if (accent != primary) return primary + " with " + accent.ToLowerInvariant() + " accents";
        }
        return "Shades of " + primary.ToLowerInvariant();
    }

    private static string ColorName(int rgb)
    {
        var color = Color.FromArgb(rgb);
        if (color.GetSaturation() < .12f) return color.GetBrightness() < .35f ? "Charcoal" : "Gray";
        float hue = color.GetHue();
        if (hue < 7 || hue >= 352) return "Red";
        if (hue < 20) return color.GetBrightness() < .48f ? "Rust" : "Coral";
        if (hue < 35) return "Copper";
        if (hue < 54) return "Gold";
        if (hue < 85) return "Olive";
        if (hue < 165) return "Green";
        if (hue < 195) return "Teal";
        if (hue < 235) return "Blue";
        if (hue < 255) return "Indigo";
        if (hue < 310) return "Violet";
        return hue < 343 ? "Berry" : "Crimson";
    }
}
