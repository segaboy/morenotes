using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;

// OneNote can paint custom paper that its XML/HTML projection leaves automatic.
// A visual observation belongs to one page and revision. Only RGB values are retained.
internal sealed class FloatiePaperResolver
{
    private sealed class Entry
    {
        internal string Revision;
        internal Color Paper;
        internal bool FromCanvas;
    }

    private readonly Func<string> currentPage;
    private readonly Func<Color> canvas;
    private readonly Func<string, Color> exportPaper;
    private readonly Dictionary<string, Entry> cache = new Dictionary<string, Entry>(StringComparer.Ordinal);

    internal FloatiePaperResolver(Func<string> currentPage, Func<Color> canvas, Func<string, Color> exportPaper)
    {
        this.currentPage = currentPage;
        this.canvas = canvas;
        this.exportPaper = exportPaper;
    }

    internal void Observe(string id, Func<string> revision)
    {
        try
        {
            if (currentPage() != id) return;
            var paper = canvas();
            if (paper.IsEmpty) return;
            string stamp = revision();
            if (currentPage() == id) Remember(id, stamp, ObservedPaper(paper), true);
        }
        catch (COMException) { } // The window or its selected page can disappear between calls.
    }

    internal Color Read(string id, string revision, Color declared = default(Color))
    {
        if (String.IsNullOrEmpty(id)) return declared;
        try
        {
            if (currentPage() == id)
            {
                var color = canvas();
                if (!color.IsEmpty && currentPage() == id)
                {
                    color = ObservedPaper(color);
                    Remember(id, revision, color, true);
                    return color.IsEmpty ? declared : color;
                }
            }
        }
        catch (COMException) { }
        Entry entry;
        if (!String.IsNullOrEmpty(revision) && cache.TryGetValue(id, out entry) && revision == entry.Revision &&
            (entry.FromCanvas || declared.IsEmpty))
            return entry.Paper.IsEmpty ? declared : entry.Paper;
        // Preserve authored white unless the exact page's native canvas shows colored paper.
        if (!declared.IsEmpty) return declared;
        Color exported = exportPaper(id);
        Remember(id, revision, exported, false);
        return exported;
    }

    private static Color ObservedPaper(Color paper)
    {
        // An automatic canvas can switch between these colors without changing the page revision.
        // When XML explicitly requests white, Read retains it on neutral canvases.
        if (paper.ToArgb() == SystemColors.Window.ToArgb() || paper.ToArgb() == Color.White.ToArgb() ||
            paper.ToArgb() == Color.Black.ToArgb() || paper.ToArgb() == Color.FromArgb(32, 31, 30).ToArgb())
            return Color.Empty;
        return paper;
    }

    private void Remember(string id, string revision, Color paper, bool fromCanvas)
    {
        if (String.IsNullOrEmpty(revision)) return;
        if (cache.Count >= 128 && !cache.ContainsKey(id)) cache.Clear();
        cache[id] = new Entry { Revision = revision, Paper = paper, FromCanvas = fromCanvas };
    }
}
