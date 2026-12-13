using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;

// Some page appearances are visible only in the editor. Use that editor's exposed
// paper margins as a fallback when OneNote did not supply an explicit paper color.
internal static class NativePaper
{
    internal static IntPtr FindCanvas(IntPtr frame)
    {
        if (frame == IntPtr.Zero || !IsWindowVisible(frame) || IsIconic(frame)) return IntPtr.Zero;
        IntPtr canvas = IntPtr.Zero;
        EnumChildWindows(frame, delegate(IntPtr child, IntPtr unused) {
            if (!IsWindowVisible(child) || ClassName(child) != "OneNote::DocumentCanvas") return true;
            var workspace = FindAncestor(child, frame, "OneNote::CWorkspace");
            if (workspace == IntPtr.Zero || FindAncestor(workspace, frame, "OneNote::MainWindow") == IntPtr.Zero)
                return true;
            if (canvas != IntPtr.Zero) { canvas = IntPtr.Zero; return false; } // Ambiguous split view.
            canvas = child;
            return true;
        }, IntPtr.Zero);
        return canvas;
    }

    internal static Color Read(IntPtr frame)
    {
        var canvas = FindCanvas(frame);
        if (canvas == IntPtr.Zero) return Color.Empty;
        var bounds = NativeLayout.ClientScreenBounds(canvas);
        var client = NativeLayout.ClientScreenBounds(frame);
        var dc = GetDC(IntPtr.Zero);
        if (dc == IntPtr.Zero) return Color.Empty;
        try
        {
            return SampleVisible(bounds, client, point => {
                var hit = WindowFromPoint(point);
                if (hit != canvas && !IsChild(canvas, hit)) return Color.Empty;
                int pixel = GetPixel(dc, point.X, point.Y);
                return pixel == -1 ? Color.Empty : ColorTranslator.FromWin32(pixel);
            }, GetDpiForWindow(canvas));
        }
        finally { ReleaseDC(IntPtr.Zero, dc); }
    }

    private static IntPtr FindAncestor(IntPtr child, IntPtr frame, string name)
    {
        for (var parent = GetParent(child); parent != IntPtr.Zero && parent != frame; parent = GetParent(parent))
            if (ClassName(parent) == name) return parent;
        return IntPtr.Zero;
    }

    private static string ClassName(IntPtr window)
    {
        var name = new StringBuilder(64);
        return GetClassName(window, name, name.Capacity) > 0 ? name.ToString() : null;
    }

    internal static Color SampleVisible(Rectangle canvas, Rectangle client, Func<Point, Color> read, uint dpi)
    {
        // Hiding navigation can extend the canvas past either side of the frame.
        // Only its visible margins can supply paper, just as for FloatieCanvas.Capture.
        return Sample(Rectangle.Intersect(canvas, client), read, dpi);
    }

    internal static Color Sample(Rectangle canvas, Func<Point, Color> read, uint dpi = 96)
    {
        // Sample a little inside the viewport to clear borders and native scrollbars.
        // Comparing separated edges avoids treating a colored note or selection as paper.
        if (canvas.Width < HostChrome.Px(96, dpi) || canvas.Height < HostChrome.Px(80, dpi)) return Color.Empty;
        var votes = new Dictionary<int, int[]>();
        for (int side = 0; side < 4; side++)
            for (int i = 1; i <= 5; i++)
            {
                int inset = HostChrome.Px(10 + (i % 3) * 7, dpi);
                int insetX = Math.Min(canvas.Width / 5, inset);
                int insetY = Math.Min(canvas.Height / 5, inset);
                bool vertical = side < 2;
                int x = vertical ? (side == 0 ? insetX : canvas.Width - 1 - insetX) : i * canvas.Width / 6;
                int y = vertical ? i * canvas.Height / 6 : (side == 2 ? insetY : canvas.Height - 1 - insetY);
                var color = read(new Point(canvas.Left + x, canvas.Top + y));
                // Neutral is a real observation too: the caller uses it to notice a page
                // changed back from a custom color to automatic Office paper.
                if (color.IsEmpty) continue;
                int[] edges;
                int rgb = color.ToArgb();
                if (!votes.TryGetValue(rgb, out edges)) votes[rgb] = edges = new int[4];
                edges[side]++;
            }
        foreach (var vote in votes)
        {
            var e = vote.Value;
            if (e[0] >= 2 && e[1] >= 2 && e[2] >= 2 && e[3] >= 2 && e[0] + e[1] + e[2] + e[3] >= 15)
                return Color.FromArgb(vote.Key);
        }
        return Color.Empty;
    }

    private delegate bool EnumWindow(IntPtr window, IntPtr arg);
    [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr parent, EnumWindow callback, IntPtr arg);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr window, StringBuilder name, int size);
    [DllImport("user32.dll")] private static extern IntPtr GetParent(IntPtr window);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr window);
    [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr window);
    [DllImport("user32.dll")] private static extern bool IsChild(IntPtr parent, IntPtr child);
    [DllImport("user32.dll")] private static extern IntPtr WindowFromPoint(Point point);
    [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr window);
    [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr window, IntPtr dc);
    [DllImport("gdi32.dll")] private static extern int GetPixel(IntPtr dc, int x, int y);
}
