using System;
using System.Drawing;
using System.Drawing.Drawing2D;

internal sealed class ThemeSprites
{
    private static readonly ThemeSprites notebook = new ThemeSprites(MenuLogo.NotebookIcon, "notebook-shelf.png", "notebook", 0x4128AE, 0xCABBFF);
    private static readonly ThemeSprites fall = new ThemeSprites(Load("fall-maple.png"), "fall-grove.png", "fall", 0x864012, 0xFFCA79,
        new[] { 0xA23C28, 0xB8760B, 0x626531, 0x8D3D55, 0xC45520, 0x657951 },
        new[] { 0xF49164, 0xF2C463, 0xBBBB73, 0xE897AA, 0xF5A54C, 0x9FC18B });
    private static readonly ThemeSprites christmas = new ThemeSprites(Load("christmas-tree.png"), "christmas-village.png", "christmas", 0x196246, 0x8EE4AF,
        new[] { 0x167650, 0xBD2443, 0xD69D27, 0x427F9D, 0x378D73, 0xA72C49 },
        new[] { 0x55C892, 0xF27786, 0xF6CA6C, 0x88D1EC, 0x77D9C0, 0xEF8799 });
    private static readonly ThemeSprites summer = new ThemeSprites(Load("summer-sail.png"), "summer-strip.png", "summer", 0x075A70, 0x8BE4ED,
        new[] { 0x168A9E, 0xCE9639, 0x3B9496, 0xDB7851, 0x2D7099, 0x5C924E },
        new[] { 0x63D8E0, 0xF4C46A, 0x75D8BF, 0xFFAB79, 0x82BBE8, 0xB2D777 });
    private static readonly ThemeSprites spring = new ThemeSprites(Load("spring-blossom.png"), "spring-strip.png", "spring", 0x724267, 0xFAC1DC,
        new[] { 0x97638B, 0x56854A, 0xC77389, 0x4F8973, 0x927BB2, 0xBA9145 },
        new[] { 0xEEB5D2, 0xAACD7D, 0xF3A7B1, 0x81C8AA, 0xC8B0E6, 0xEDD98C });
    private static readonly ThemeSprites winter = new ThemeSprites(Load("winter-snowflake.png"), "winter-lake.png", "winter", 0x234963, 0xD4F6FC,
        new[] { 0x48748F, 0x726588, 0x367E87, 0x4D6588, 0x9A6877, 0x52796A },
        new[] { 0xA1CBDE, 0xC9B8E4, 0x8DD6DA, 0xAAC3EA, 0xE6B8BD, 0x9ED1BA });
    internal readonly Bitmap EffectSheet;
    internal readonly Rectangle[] PatternTile;
    internal ThemeSprites(Bitmap icon, Bitmap fallback, Bitmap menu, Bitmap strip, Color onLight, Color onDark,
        int[] light, int[] dark, Rectangle[] pattern, Bitmap effect, Bitmap startScene = null, Bitmap guides = null)
    {
        Icon = icon;
        Scenery = fallback;
        Panorama = menu;
        startPage = new Lazy<Bitmap>(() => startScene ?? menu);
        startGuides = new Lazy<Bitmap>(() => guides ?? LegacyGuides());
        stripPanorama = new Lazy<Bitmap>(() => strip);
        darkInk = onLight;
        lightInk = onDark;
        this.light = light;
        this.dark = dark;
        PatternTile = pattern;
        EffectSheet = effect;
    }
    private readonly int[] light, dark;
    internal readonly Bitmap Icon, Scenery, Panorama;
    private readonly Lazy<Bitmap> stripPanorama, startPage, startGuides;
    internal Bitmap StartScene { get { return startPage.Value; } }
    internal Bitmap StartGuides { get { return startGuides.Value; } }
    internal Bitmap StripPanorama { get { return stripPanorama.Value; } }

    private readonly Color darkInk, lightInk;

    private ThemeSprites(Bitmap icon, string scenery, string panorama, int darkInk, int lightInk, int[] light = null, int[] dark = null)
    {
        Icon = icon;
        this.darkInk = Color.FromArgb(255, Color.FromArgb(darkInk));
        this.lightInk = Color.FromArgb(255, Color.FromArgb(lightInk));
        Scenery = Load(scenery);
        startPage = new Lazy<Bitmap>(() => Load(panorama + "-start.jpg"));
        startGuides = new Lazy<Bitmap>(() => Load(panorama + "-guides.png"));
        Panorama = Load(panorama + "-panorama.jpg", true);
        stripPanorama = new Lazy<Bitmap>(() => Load(panorama + "-ultrawide.jpg"));
        this.light = light;
        this.dark = dark;
    }
    internal static ThemeSprites For(MoreTabsTheme theme)
    {
        switch (theme)
        {
            case MoreTabsTheme.NotebookColors: return notebook;
            case MoreTabsTheme.Fall: return fall;
            case MoreTabsTheme.Christmas: return christmas;
            case MoreTabsTheme.Summer: return summer;
            case MoreTabsTheme.Winter: return winter;
            case MoreTabsTheme.Spring: return spring;
            default: throw new ArgumentOutOfRangeException("theme", theme, "Register a menu icon, wordmark colors and scene for this theme.");
        }
    }

    internal static Bitmap Load(string name, bool optional = false)
    {
        using (var stream = typeof(ThemeSprites).Assembly.GetManifestResourceStream(name))
        {
            if (stream == null && optional) return null;
            using (var source = new Bitmap(stream)) return new Bitmap(source);
        }
    }
    // Old packs have no guide sheet. Stamp their own emblem into the page and ribbon silhouettes.
    private Bitmap LegacyGuides()
    {
        var sheet = new Bitmap(notebook.StartGuides);
        using (var mask = new Bitmap(12, 12))
        {
            using (var g = Graphics.FromImage(mask)) DrawIcon(g, new Rectangle(0, 0, 12, 12));
            for (int y = 0; y < 12; y++)
                for (int x = 0; x < 12; x++)
                {
                    int alpha = mask.GetPixel(x, y).A;
                    sheet.SetPixel(32 + 9 + x, 13 + y, Color.FromArgb(alpha, Color.White));
                    sheet.SetPixel(64 + 10 + x, 7 + y, Color.FromArgb(255 - alpha, Color.White));
                }
        }
        return sheet;
    }
    internal Color Accent(int index, bool darkSurface)
    {
        return Color.FromArgb(255, Color.FromArgb((darkSurface ? dark : light)[index]));
    }
    internal Color Swatch(string key, bool darkSurface)
    {
        return TabRenderer.PickSwatch(key, darkSurface ? dark : light);
    }
    internal Color WordmarkInk(Color background)
    {
        double surface = TabRenderer.Luminance(background) + .05;
        double darkRatio = surface / (TabRenderer.Luminance(darkInk) + .05);
        double lightRatio = (TabRenderer.Luminance(lightInk) + .05) / surface;
        if (Math.Max(darkRatio, lightRatio) >= 4.5) return darkRatio >= lightRatio ? darkInk : lightInk;
        return surface / .05 >= 1.05 / surface ? Color.Black : Color.White;
    }
    internal void DrawIcon(Graphics g, Rectangle bounds)
    {
        DrawIcon(g, Icon, bounds);
    }
    internal static void DrawIcon(Graphics g, Bitmap icon, Rectangle bounds)
    {
        double scale = Math.Min(bounds.Width / (double)icon.Width, bounds.Height / (double)icon.Height);
        if (scale <= 0) return;
        int w = Math.Max(1, (int)Math.Round(icon.Width * scale)), h = Math.Max(1, (int)Math.Round(icon.Height * scale));
        var target = new Rectangle(bounds.X + (bounds.Width - w) / 2, bounds.Y + (bounds.Height - h) / 2, w, h);
        Draw(g, icon, target, InterpolationMode.HighQualityBicubic);
    }
    internal static void DrawPanorama(Graphics g, Bitmap source, Rectangle target, bool anchorRight = false)
    {
        double scale = Math.Max(target.Width / (double)source.Width, target.Height / (double)source.Height);
        float width = (float)(target.Width / scale);
        float height = (float)(target.Height / scale);
        float left = (source.Width - width) * (anchorRight ? 1f : .5f);
        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
        g.PixelOffsetMode = PixelOffsetMode.Half;
        using (var attributes = new System.Drawing.Imaging.ImageAttributes())
        {
            attributes.SetWrapMode(WrapMode.TileFlipXY);
            g.DrawImage(source, target, left, (source.Height - height) / 2,
                width, height, GraphicsUnit.Pixel, attributes);
        }
    }
    internal static void Draw(Graphics g, Bitmap sprite, Rectangle bounds, InterpolationMode interpolation = InterpolationMode.NearestNeighbor)
    {
        var saved = g.Save();
        try
        {
            g.InterpolationMode = interpolation;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            g.DrawImage(sprite, bounds, 0, 0, sprite.Width, sprite.Height, GraphicsUnit.Pixel);
        }
        finally { g.Restore(saved); }
    }
}
