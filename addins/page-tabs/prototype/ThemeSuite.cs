using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;

internal struct ThemeSuite
{
    internal readonly GroupPattern Pattern;
    internal readonly GroupEffect Effect;

    private ThemeSuite(GroupPattern pattern, GroupEffect effect) { Pattern = pattern; Effect = effect; }

    internal static ThemeSuite For(MoreTabsTheme theme)
    {
        switch (theme)
        {
            case MoreTabsTheme.NotebookColors: return new ThemeSuite(GroupPattern.Pinstripes, GroupEffect.InkRipple);
            case MoreTabsTheme.Fall: return new ThemeSuite(GroupPattern.MapleLeaves, GroupEffect.FallingLeaves);
            case MoreTabsTheme.RoboCop: return new ThemeSuite(GroupPattern.Crosshatch, GroupEffect.RoboCopVisor);
            case MoreTabsTheme.ALF: return new ThemeSuite(GroupPattern.PawPrints, GroupEffect.ShootingStars);
            case MoreTabsTheme.Christmas: return new ThemeSuite(GroupPattern.Stars, GroupEffect.Snowfall);
            case MoreTabsTheme.Racecar: return new ThemeSuite(GroupPattern.Checks, GroupEffect.SpeedTrails);
            default: throw new ArgumentOutOfRangeException("theme");
        }
    }
}

// Manual choices and each suite's overrides share the same group keys. Their
// dictionaries stay separate so switching palettes never overwrites either set.
internal sealed class GroupArtwork
{
    internal readonly Dictionary<string, GroupEffect> Effects = new Dictionary<string, GroupEffect>(StringComparer.Ordinal);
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
        GroupEffect effect;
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

    internal void ReadXml(XElement container, bool allowNone)
    {
        foreach (var element in container.Elements("groupEffect"))
        {
            string key = (string)element.Attribute("key"), name = (string)element.Attribute("name");
            if (!String.IsNullOrEmpty(key) && name != null && (allowNone || name != "None") && Enum.IsDefined(typeof(GroupEffect), name))
                Effects[key] = (GroupEffect)Enum.Parse(typeof(GroupEffect), name);
        }
        foreach (var element in container.Elements("groupPattern"))
        {
            string key = (string)element.Attribute("key"), name = (string)element.Attribute("name");
            if (!String.IsNullOrEmpty(key) && name != null && (allowNone || name != "None") && Enum.IsDefined(typeof(GroupPattern), name))
                Patterns[key] = new PatternStyle((GroupPattern)Enum.Parse(typeof(GroupPattern), name),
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
