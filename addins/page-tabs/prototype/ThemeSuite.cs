using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;

internal struct ThemeSuite
{
    internal readonly ArtChoice<GroupPattern> Pattern;
    internal readonly ArtChoice<GroupEffect> Effect;

    internal ThemeSuite(ArtChoice<GroupPattern> pattern, ArtChoice<GroupEffect> effect) { Pattern = pattern; Effect = effect; }

    internal static ThemeSuite For(MoreTabsTheme theme)
    {
        switch (theme)
        {
            case MoreTabsTheme.NotebookColors: return new ThemeSuite(GroupPattern.Pinstripes, GroupEffect.InkRipple);
            case MoreTabsTheme.Fall: return new ThemeSuite(GroupPattern.MapleLeaves, GroupEffect.FallingLeaves);
            case MoreTabsTheme.Christmas: return new ThemeSuite(GroupPattern.Stars, GroupEffect.Snowfall);
            case MoreTabsTheme.Summer: return new ThemeSuite(GroupPattern.Waves, GroupEffect.InkRipple);
            case MoreTabsTheme.Winter: return new ThemeSuite(GroupPattern.Diamonds, GroupEffect.Snowfall);
            case MoreTabsTheme.Spring: return new ThemeSuite(GroupPattern.PolkaDots, GroupEffect.DriftingPetals);
            default: throw new ArgumentOutOfRangeException("theme");
        }
    }
}

// Manual choices and each suite's overrides share the same group keys. Their
// dictionaries stay separate so switching palettes never overwrites either set.
internal sealed class GroupArtwork
{
    internal readonly Dictionary<string, ArtChoice<GroupEffect>> Effects = new Dictionary<string, ArtChoice<GroupEffect>>(StringComparer.Ordinal);
    internal readonly Dictionary<string, PatternStyle> Patterns = new Dictionary<string, PatternStyle>(StringComparer.Ordinal);
    internal IEnumerable<string> Keys { get { return Effects.Keys.Concat(Patterns.Keys); } }
    internal bool HasChoices { get { return Effects.Count != 0 || Patterns.Count != 0; } }

    internal bool TryPattern(string key, CombinedGroup group, out PatternStyle style)
    {
        if (group == null) return Patterns.TryGetValue(key, out style);
        if (Patterns.TryGetValue(group.Key, out style)) return true;
        // Older combined groups can have a choice on a member only.
        foreach (string member in group.Books)
            if (Patterns.TryGetValue(member, out style)) return true;
        return false;
    }

    internal void Combine(string destination, CombinedGroup destinationGroup, string source, CombinedGroup sourceGroup, string combined)
    {
        ArtChoice<GroupEffect> effect;
        if (Effects.TryGetValue(destination, out effect) || Effects.TryGetValue(source, out effect)) Effects.Add(combined, effect);
        PatternStyle style;
        if (TryPattern(destination, destinationGroup, out style) || TryPattern(source, sourceGroup, out style))
            Patterns.Add(combined, style);
    }

    internal void RemoveGroup(string group)
    {
        Effects.Remove(group);
        Patterns.Remove(group);
    }

    internal void ReadXml(XElement container, bool allowNone, ThemeCatalog catalog, ThemeDefinition legacy)
    {
        foreach (var element in container.Elements("groupEffect"))
        {
            string key = (string)element.Attribute("key"), name = (string)element.Attribute("name");
            var effect = catalog.ReadChoice(name, legacy, t => t.Suite.Effect);
            if (!String.IsNullOrEmpty(key) && effect.HasValue && (allowNone || name != "None"))
                Effects[key] = effect.Value;
        }
        foreach (var element in container.Elements("groupPattern"))
        {
            string key = (string)element.Attribute("key"), name = (string)element.Attribute("name");
            var pattern = catalog.ReadChoice(name, legacy, t => t.Suite.Pattern);
            if (!String.IsNullOrEmpty(key) && pattern.HasValue && (allowNone || name != "None"))
                Patterns[key] = new PatternStyle(pattern.Value,
                    (bool?)element.Attribute("animate") == true);
        }
    }

    internal IEnumerable<XElement> WriteXml()
    {
        foreach (var pair in Effects.OrderBy(p => p.Key, StringComparer.Ordinal))
            yield return new XElement("groupEffect", new XAttribute("key", pair.Key), new XAttribute("name", pair.Value));
        foreach (var pair in Patterns.OrderBy(p => p.Key, StringComparer.Ordinal))
            yield return new XElement("groupPattern", new XAttribute("key", pair.Key), new XAttribute("name", pair.Value.Pattern),
                pair.Value.Animated ? new XAttribute("animate", true) : null);
    }
}
