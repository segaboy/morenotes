using System;
using System.Drawing;
using System.Linq;

// The stable ID is also the working-set XML value. Existing built-in names retain their original IDs.
internal enum ThemeClass { Default, UserInstalled }

internal sealed class ThemeDefinition
{
    internal readonly string Id, Name, Description, PaletteDescription;
    internal readonly ThemeClass Class;
    internal readonly ThemeSuite Suite;
    internal readonly ArtChoice<GroupEffect> ImageEffect;
    private readonly Lazy<ThemeSprites> artwork;
    private readonly Lazy<Bitmap> icon;
    internal Bitmap Icon { get { return icon == null ? Artwork.Icon : icon.Value; } }
    internal ThemeSprites Artwork { get { return artwork.Value; } }
    internal static readonly ThemeDefinition[] BuiltIns = Enum.GetValues(typeof(MoreTabsTheme)).Cast<MoreTabsTheme>()
        .Select(kind => new ThemeDefinition(kind.ToString(), kind == MoreTabsTheme.NotebookColors ? "Notebook Colors" :
            kind.ToString(),
            ThemeSuite.For(kind), GroupEffect.None, () => ThemeSprites.For(kind), themeClass: ThemeClass.Default)).ToArray();

    internal ThemeDefinition(string id, string name, ThemeSuite suite, GroupEffect imageEffect, Func<ThemeSprites> sprites,
        bool pattern = false, bool effect = false, ThemeClass themeClass = ThemeClass.UserInstalled,
        Lazy<Bitmap> icon = null, string paletteDescription = null, string description = null)
    {
        Class = themeClass;
        Id = id;
        Name = name;
        this.icon = icon;
        PaletteDescription = paletteDescription;
        Description = description;
        Suite = new ThemeSuite(new ArtChoice<GroupPattern>(suite.Pattern.Slot, pattern ? this : null),
            new ArtChoice<GroupEffect>(suite.Effect.Slot, effect ? this : null));
        ImageEffect = imageEffect == suite.Effect ? Suite.Effect : (ArtChoice<GroupEffect>)imageEffect;
        artwork = new Lazy<ThemeSprites>(sprites);
    }

    public static implicit operator ThemeDefinition(MoreTabsTheme builtin) { return BuiltIns[(int)builtin]; }
    // A reinstalled ID has a fresh definition and must rebuild the renderer, even if the name is unchanged.
    public static bool operator ==(ThemeDefinition left, ThemeDefinition right) { return Object.ReferenceEquals(left, right); }
    public static bool operator !=(ThemeDefinition left, ThemeDefinition right) { return !Object.ReferenceEquals(left, right); }
    public override bool Equals(object other) { return Object.ReferenceEquals(this, other); }
    public override int GetHashCode() { return base.GetHashCode(); }
    public override string ToString() { return Id; }
}
