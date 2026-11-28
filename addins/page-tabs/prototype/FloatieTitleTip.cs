using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// The strip is a native child of a window owned by a different process.
// A tracking tooltip can show there even before a MoreTabs control takes focus.
internal sealed class FloatieTitleTip : NativeWindow, IDisposable
{
    [StructLayout(LayoutKind.Sequential)]
    private struct ToolInfo
    {
        internal int Size, Flags;
        internal IntPtr Owner, Id;
        internal int Left, Top, Right, Bottom;
        // Use the V1 size through lpszText. Both classic and themed common controls accept it.
        internal IntPtr Instance, Text;
    }

    [DllImport("user32.dll", EntryPoint = "SendMessageW")]
    private static extern IntPtr Send(IntPtr window, int msg, IntPtr wParam, ref ToolInfo tool);
    [DllImport("user32.dll", EntryPoint = "SendMessageW")]
    private static extern IntPtr Send(IntPtr window, int msg, IntPtr wParam, IntPtr lParam);

    private const int AddTool = 0x0432, TrackPosition = 0x0412, TrackActivate = 0x0411, SetMaxWidth = 0x0418, GetBubbleSize = 0x041e;
    private FloatiePageButton source;
    private string title;
    private IntPtr nativeText;

    internal void Show(FloatiePageButton icon)
    {
        string text = icon.NoteTitle;
        if (source == icon && title == text && Handle != IntPtr.Zero) return;
        Hide();
        if (!icon.Visible || String.IsNullOrEmpty(text)) return;
        source = icon;
        title = text;
        // WS_POPUP, TTS_ALWAYSTIP, TTS_NOPREFIX. Keep literal ampersands in titles.
        CreateHandle(new CreateParams { ClassName = "tooltips_class32", Parent = icon.Handle,
            Style = unchecked((int)0x80000003), ExStyle = 0x08000008 }); // WS_EX_NOACTIVATE | WS_EX_TOPMOST
        nativeText = Marshal.StringToHGlobalUni(text);
        var tool = new ToolInfo { Size = Marshal.SizeOf(typeof(ToolInfo)), Flags = 0x00a0, // TTF_TRACK | TTF_ABSOLUTE
            Owner = icon.Handle, Id = (IntPtr)1, Text = nativeText };
        if (Send(Handle, AddTool, IntPtr.Zero, ref tool) == IntPtr.Zero) { Hide(); return; }
        var anchor = icon.RectangleToScreen(icon.ClientRectangle);
        var work = Screen.FromControl(icon).WorkingArea;
        int maxWidth = Math.Min(HostChrome.Px(420, icon.Palette.Dpi), work.Width);
        Send(Handle, SetMaxWidth, IntPtr.Zero, (IntPtr)maxWidth);
        var point = new Point(anchor.Left, anchor.Bottom);
        if (work.IntersectsWith(anchor))
        {
            int size = unchecked((int)Send(Handle, GetBubbleSize, IntPtr.Zero, ref tool).ToInt64());
            int width = size & 0xffff, height = (size >> 16) & 0xffff;
            point.X = Math.Max(work.Left, Math.Min(point.X, work.Right - width));
            if (point.Y + height > work.Bottom) point.Y = Math.Max(work.Top, anchor.Top - height);
        }
        Send(Handle, TrackPosition, IntPtr.Zero, (IntPtr)((point.Y << 16) | (point.X & 0xffff)));
        Send(Handle, TrackActivate, (IntPtr)1, ref tool);
    }

    internal void Refresh(FloatiePageButton icon) { if (source == icon) Show(icon); }

    internal void Hide(FloatiePageButton icon = null)
    {
        if (icon != null && icon != source) return;
        if (Handle != IntPtr.Zero) DestroyHandle();
        Marshal.FreeHGlobal(nativeText);
        nativeText = IntPtr.Zero;
        source = null;
        title = null;
    }

    public void Dispose() { Hide(); }
}
