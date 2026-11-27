using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;

internal sealed class FloatiePaperResolver
{
    private readonly Func<string> currentPage;
    private readonly Func<Color> canvas;
    private readonly Func<string, Color> exportPaper;
    private readonly Func<int> ticks;
    private readonly Dictionary<string, string> exportMisses = new Dictionary<string, string>(StringComparer.Ordinal);
    private string neutralPage, neutralRevision;
    private int neutralSince;

    internal FloatiePaperResolver(Func<string> currentPage, Func<Color> canvas, Func<string, Color> exportPaper,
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
            if (currentPage() == liveId) AcceptCanvas(reference, liveId, stamp, sample, save);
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
        try
        {
            if (currentPage() == id)
            {
                var sample = canvas();
                if (!sample.IsEmpty && currentPage() == id)
                {
                    Color paper = AcceptCanvas(reference, id, revision, sample, save);
                    return paper.IsEmpty ? declared : paper;
                }
            }
        }
        catch (COMException) { }

        // A general edit changes lastModifiedTime even when paper hasn't changed. An export
        // that supplies a color can update the saved observation. An omission cannot erase it.
        Color saved = reference.PaperColor;
        if (!saved.IsEmpty && revision == reference.PaperRevision) return saved;
        string previous;
        if (String.IsNullOrEmpty(revision) || !exportMisses.TryGetValue(id, out previous) || previous != revision)
        {
            Color exported = exportPaper(id);
            if (!exported.IsEmpty)
            {
                save(exported, revision);
                return exported;
            }
            if (exportMisses.Count >= 128) exportMisses.Clear();
            exportMisses[id] = revision;
        }
        return saved.IsEmpty ? declared : saved;
    }

    private Color AcceptCanvas(SavedPage reference, string id, string revision, Color sample, Action<Color, string> save)
    {
        int rgb = sample.ToArgb();
        bool neutral = rgb == SystemColors.Window.ToArgb() || rgb == Color.White.ToArgb() ||
            rgb == Color.Black.ToArgb() || rgb == Color.FromArgb(32, 31, 30).ToArgb();
        if (neutral && !reference.PaperColor.IsEmpty)
        {
            // A newly displayed canvas can briefly paint the Office background. Confirm a
            // reset on a second, settled observation before discarding a known custom color.
            if (neutralPage != id || neutralRevision != revision)
            {
                neutralPage = id;
                neutralRevision = revision;
                neutralSince = ticks();
                return reference.PaperColor;
            }
            if (unchecked((uint)(ticks() - neutralSince)) < 650) return reference.PaperColor;
        }
        neutralPage = null;
        Color paper = neutral ? Color.Empty : sample;
        save(paper, revision);
        return paper;
    }
}
