using System;
using System.Runtime.InteropServices;

// Keep the native navigation HWND visible to OneNote's layout engine, but
// prevent it painting or accepting hits even if Office moves it back onscreen.
internal sealed class NativeTabClip
{
    private IntPtr previous;
    private bool installed;
    private readonly string windowClass;
    internal bool Column;

    internal NativeTabClip(string windowClass) { this.windowClass = windowClass; }
    internal bool Matches(string name) { return windowClass == name; }

    internal bool Maintain(IntPtr window)
    {
        Rect box;
        if (installed && GetWindowRgnBox(window, out box) == 1) return true; // NULLREGION
        var saved = CreateRectRgn(0, 0, 0, 0);
        if (saved == IntPtr.Zero) return false;
        // Windows returns ERROR when the window uses its ordinary rectangular
        // bounds. Restoring that state requires NULL, not a rectangular HRGN.
        if (GetWindowRgn(window, saved) == 0) Free(ref saved);
        var empty = CreateRectRgn(0, 0, 0, 0);
        if (empty == IntPtr.Zero || SetWindowRgn(window, empty, true) == 0)
        {
            Free(ref empty);
            Free(ref saved);
            return false;
        }
        // Windows owns empty after SetWindowRgn succeeds. If OneNote changed
        // its region while hidden, preserve its latest shape for restoration.
        Free(ref previous);
        previous = saved;
        installed = true;
        return true;
    }

    internal void Release(IntPtr owner)
    {
        Rect box;
        if (installed && owner != IntPtr.Zero && GetWindowRgnBox(owner, out box) == 1 &&
            SetWindowRgn(owner, previous, true) != 0) previous = IntPtr.Zero;
        Free(ref previous);
        installed = false;
    }

    private static void Free(ref IntPtr region)
    {
        if (region != IntPtr.Zero) DeleteObject(region);
        region = IntPtr.Zero;
    }

    [StructLayout(LayoutKind.Sequential)] private struct Rect { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] private static extern int GetWindowRgnBox(IntPtr window, out Rect box);
    [DllImport("user32.dll")] private static extern int GetWindowRgn(IntPtr window, IntPtr region);
    [DllImport("user32.dll")] private static extern int SetWindowRgn(IntPtr window, IntPtr region, bool redraw);
    [DllImport("gdi32.dll")] private static extern IntPtr CreateRectRgn(int left, int top, int right, int bottom);
    [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr obj);
}
