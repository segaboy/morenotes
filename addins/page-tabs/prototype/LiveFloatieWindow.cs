using System;
using System.Runtime.InteropServices;
using One = Microsoft.Office.Interop.OneNote;

internal interface IFloatieArchivePages
{
    void PublishArchive(SavedPage page, string path);
}

internal interface ILiveFloatiePages : IFloatieArchivePages
{
    SavedPage ResolveLive(SavedPage page);
    FloatieWebArchive ReadCanvas(SavedPage page, string xml, System.Drawing.Color paper);
}

internal static class LiveFloatieWindow
{
    // An editor opened by the previous trial can outlive a MoreTabs update.
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr GetProp(IntPtr hwnd, string key);
    internal static bool IsLive(IntPtr hwnd)
    {
        return hwnd != IntPtr.Zero && GetProp(hwnd, "MoreNotes.MoreTabs.LiveFloatie") == (IntPtr)1;
    }
}

internal sealed partial class NotebookPages : ILiveFloatiePages
{
    private readonly FloatieCanvas canvasPreview = new FloatieCanvas();

    public FloatieWebArchive ReadCanvas(SavedPage page, string xml, System.Drawing.Color paper)
    {
        return canvasPreview.Read(page.Id, xml, paper, Frame, () => Current,
            () => ReadFloatie(page, false));
    }

    public void PublishArchive(SavedPage page, string path)
    {
        App.Publish(page.Id, path, One.PublishFormat.pfMHTML);
    }

    public SavedPage ResolveLive(SavedPage page)
    {
        if (page.PageGuid == Guid.Empty) return page;
        var link = PageTextLink.Parse(LinkFor(page.Id));
        if (link != null && link.Page == page.PageGuid) return page;
        var target = PageTextLink.Parse(page.Link);
        var id = target == null ? null : FindMenuPage(target);
        if (String.IsNullOrEmpty(id))
            throw new InvalidOperationException("Open the page's notebook in OneNote and try the Floatie again.");
        return new SavedPage(id, page.Caption, page.Link, page.Location, page.PaperColor, page.PaperRevision);
    }
}
