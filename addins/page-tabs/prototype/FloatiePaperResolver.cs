using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;

internal sealed class FloatiePaperResolver
{
    private readonly Func<string> currentPage;
    private readonly Func<Color> canvas;
    // null means unavailable; Color.Empty means the native page declared automatic paper.
    private readonly Func<string, Color?> exportPaper;
    private readonly Func<int> ticks;
    private readonly Dictionary<string, string> automaticPages = new Dictionary<string, string>(StringComparer.Ordinal);
    private string neutralPage, neutralRevision;
    private int neutralSince;

    internal FloatiePaperResolver(Func<string> currentPage, Func<Color> canvas, Func<string, Color?> exportPaper,
        Func<int> ticks = null)
    {
        this.currentPage = currentPage;
        this.canvas = canvas;
        this.exportPaper = exportPaper;
        this.ticks = ticks ?? (() => Environment.TickCount);
    }

    internal void Observe(SavedPage reference, string liveId, Func<string> revision, Action<Color, string> save)
    {
        try
        {
            if (currentPage() != liveId) return;
            var sample = canvas();
            if (sample.IsEmpty) return;
            var stamp = revision();
            Color paper;
            if (currentPage() != liveId || !TryCanvas(reference, liveId, stamp, sample, out paper)) return;
            // The hierarchy and page XML can report different modification times.
            // Don't replace a verified page stamp just because we sampled the same color.
            if (paper.ToArgb() != reference.PaperColor.ToArgb() || String.IsNullOrEmpty(reference.PaperRevision))
                save(paper, stamp);
        }
        catch (COMException) { } // OneNote can close or switch pages during observation.
    }

    internal Color Read(SavedPage reference, string revision, Color declared, Action<Color, string> save)
    {
        if (!declared.IsEmpty && declared.ToArgb() != Color.White.ToArgb())
        {
            save(declared, revision);
            return declared;
        }
        string id = reference.Id;
        Color saved = reference.PaperColor;
        try
        {
            if (currentPage() == id)
            {
                var sample = canvas();
                if (!sample.IsEmpty && currentPage() == id)
                {
                    Color paper;
                    if (!TryCanvas(reference, id, revision, sample, out paper)) return saved;
                    if (!paper.IsEmpty)
                    {
                        save(paper, revision);
                        return paper;
                    }
                    // Check the native setting before persisting a neutral sample. An
                    // explicitly white page and automatic paper can paint the same pixels.
                    saved = Color.Empty;
                }
            }
        }
        catch (COMException) { }

        // A persisted color is reusable for the same known page revision. An empty
        // revision gives no assurance that the color is still current.
        string previous;
        if (!String.IsNullOrEmpty(revision))
        {
            if (!saved.IsEmpty && revision == reference.PaperRevision) return saved;
            if (saved.IsEmpty && automaticPages.TryGetValue(id, out previous) && previous == revision)
            {
                if (!reference.PaperColor.IsEmpty) save(Color.Empty, revision);
                return Color.Empty;
            }
        }
        Color? exported = exportPaper(id);
        if (exported.HasValue)
        {
            if (exported.Value.IsEmpty && !String.IsNullOrEmpty(revision))
            {
                if (automaticPages.Count >= 128) automaticPages.Clear();
                automaticPages[id] = revision;
            }
            else automaticPages.Remove(id);
            save(exported.Value, revision);
            return exported.Value;
        }
        // A transient export failure is retryable on the next click, even if
        // OneNote kept the same revision. A text-only edit may still have the old paper.
        if (saved.IsEmpty && !reference.PaperColor.IsEmpty) save(Color.Empty, revision);
        return saved.IsEmpty ? declared : saved;
    }

    private bool TryCanvas(SavedPage reference, string id, string revision, Color sample, out Color paper)
    {
        int rgb = sample.ToArgb();
        bool neutral = rgb == SystemColors.Window.ToArgb() || rgb == Color.White.ToArgb() ||
            rgb == Color.Black.ToArgb() || rgb == Color.FromArgb(32, 31, 30).ToArgb();
        paper = neutral ? Color.Empty : sample;
        if (neutral && !reference.PaperColor.IsEmpty)
        {
            // A newly displayed canvas can briefly paint the Office background. Confirm a
            // reset on a second, settled observation before discarding a known custom color.
            if (neutralPage != id || neutralRevision != revision)
            {
                neutralPage = id;
                neutralRevision = revision;
                neutralSince = ticks();
                return false;
            }
            if (unchecked((uint)(ticks() - neutralSince)) < 650) return false;
        }
        neutralPage = null;
        return true;
    }
}
