using System;
using System.Collections.Generic;

// Built-in names stay compatible with earlier sessions. A package choice also carries its owner.
internal struct ArtChoice<T> : IEquatable<ArtChoice<T>> where T : struct
{
    internal readonly T Slot;
    internal readonly ThemeDefinition Provider;
    internal ArtChoice(T slot, ThemeDefinition provider) { Slot = slot; Provider = provider; }
    public static implicit operator ArtChoice<T>(T slot) { return new ArtChoice<T>(slot, null); }
    public bool Equals(ArtChoice<T> other)
    {
        return Provider == other.Provider && EqualityComparer<T>.Default.Equals(Slot, other.Slot);
    }
    public override bool Equals(object obj) { return obj is ArtChoice<T> && Equals((ArtChoice<T>)obj); }
    public override int GetHashCode() { return Slot.GetHashCode() ^ (Provider == null ? 0 : Provider.GetHashCode()); }
    public static bool operator ==(ArtChoice<T> a, ArtChoice<T> b) { return a.Equals(b); }
    public static bool operator !=(ArtChoice<T> a, ArtChoice<T> b) { return !a.Equals(b); }
    public override string ToString() { return Provider == null ? Slot.ToString() : Provider.Id + "/" + Slot; }
}
