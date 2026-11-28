using System;
using System.Drawing;
using System.Linq;

internal static class StripResizeTests
{
    internal static void Run()
    {
        var pages = new PrototypeTests.TestPages();
        pages.Navigate("a/1");
        var store = new SessionStore(null);
        store.Change(s => {
            for (int i = 1; i <= 20; i++)
            {
                string key;
                s.KeepTab(new SavedPage("a/" + i, "Reference " + i, ""), out key);
            }
            return true;
        });
        using (var editor = new NativeSectionTabTests.Editor())
        using (var strip = new PageStrip(editor.Frame.Handle, pages, delegate {}, e => { throw e; }, store))
        {
            var layout = editor.Layout;
            strip.Attach(layout.Reserve(), layout);
            strip.RestoreOrSeed();
            int before = strip.Items.OfType<PageTabButton>().Count(t => t.Available);
            int layouts = 0;
            strip.Layout += delegate { layouts++; };
            for (int width = editor.Frame.ClientSize.Width - 16; width >= 440; width -= 16)
            {
                var size = new Size(width, editor.Frame.ClientSize.Height);
                editor.ResizeHost(size);
                var slot = layout.PreviewResize(size);
                strip.FollowResize(slot, layout, true);
                if (strip.Host.StripBounds != slot || slot.Width != width)
                    throw new InvalidOperationException("The preview stopped following the frame during a width drag.");
            }
            if (layouts != 0)
                throw new InvalidOperationException("The tab strip recalculated overflow during a continuous width drag.");
            strip.Attach(layout.Reserve(true), layout);
            int after = strip.Items.OfType<PageTabButton>().Count(t => t.Available);
            if (layouts == 0 || after >= before || !strip.MoreTabs.Available)
                throw new InvalidOperationException("The settled strip did not fit the remaining tabs and overflow to its final width.");
        }
        Console.WriteLine("PASS the strip follows a width drag without fitting on every change and refits overflow at the final width.");
    }
}
