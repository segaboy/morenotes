using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// Track gestures on the associated editor. Resizing needs prompt layout updates.
// A page-menu gesture defers tab-following until OneNote dismisses its popup.
internal sealed class NativeEditorActivity : NativeWindow, IDisposable
{
    private const uint PopupStart = 6, PopupEnd = 7, MoveSizeStart = 10, MoveSizeEnd = 11, LocationChange = 0x800B;
    private const int SidebarChanged = 0x8001, RepairSectionPanes = 0x8002;
    private readonly HashSet<IntPtr> popups = new HashSet<IntPtr>();
    private readonly WinEvent callback;
    private readonly IntPtr hook, locationHook, focusHook, frame, document;
    private readonly Action<IntPtr> editorFocus;
    private readonly Action wakeLayout;
    private readonly Action invalidateAppearance;
    private readonly NativeLayout layout;
    private bool movingOrSizing;
    private IntPtr displacedPane;
    private Size clientSize;
    private DateTime settleUntil;
    private readonly Action<int> markGesture;
    private readonly BookmarkPickerMenu tabPicker;
    private readonly bool mouseRegistered;
    private int? secondaryPress;
    private readonly uint thread;
    private DateTime resume;

    internal NativeEditorActivity(NativeLayout layout, Action<int> markGesture, Action wakeLayout, Action<IntPtr> editorFocus = null,
        BookmarkPickerMenu tabPicker = null)
    {
        this.layout = layout;
        frame = layout.Frame;
        document = layout.Document;
        this.markGesture = markGesture;
        this.editorFocus = editorFocus;
        this.tabPicker = tabPicker;
        this.wakeLayout = wakeLayout;
        invalidateAppearance = layout.InvalidateAppearance;
        clientSize = layout.ClientBounds.Size;
        uint process;
        thread = GetWindowThreadProcessId(frame, out process);
        callback = OnEvent;
        if (thread != 0)
        {
            hook = SetWinEventHook(PopupStart, MoveSizeEnd, IntPtr.Zero, callback, process, thread, 0);
            locationHook = SetWinEventHook(LocationChange, LocationChange, IntPtr.Zero, callback, process, thread, 0);
            if (editorFocus != null) focusHook = SetWinEventHook(0x8005, 0x8005, IntPtr.Zero, callback, process, thread, 0);
        }
        // Observe the secondary press before OneNote switches pages. Its custom popup can appear later.
        // Broadcast theme and wallpaper changes reach top-level windows. Keep this receiver hidden.
        CreateHandle(new CreateParams { Style = unchecked((int)0x80000000), ExStyle = 0x08000080 }); // POPUP, NOACTIVATE, TOOLWINDOW
        layout.NativeSidebarChanged += PostSidebarChange;
        mouseRegistered = RegisterMouse(0x100, Handle); // RIDEV_INPUTSINK
    }
    private void PostSidebarChange()
    {
        IntPtr receiver = Handle;
        if (receiver != IntPtr.Zero) PostMessage(receiver, SidebarChanged, IntPtr.Zero, IntPtr.Zero);
    }
    private void OnEvent(IntPtr handle, uint kind, IntPtr window, int obj, int child, uint threadId, uint time)
    {
        if (kind == 0x8005 && editorFocus != null) editorFocus(window);
        else if (kind == PopupStart)
        {
            if (popups.Count == 0 && GetForegroundWindow() == frame)
            {
                // Pointer input has the earlier timestamp. A keyboard-invoked menu starts a new gesture.
                if (!secondaryPress.HasValue || unchecked(time - (uint)secondaryPress.Value) > SystemInformation.DoubleClickTime)
                    markGesture(unchecked((int)time));
                secondaryPress = null;
            }
            popups.Add(window);
        }
        else if (kind == PopupEnd)
        {
            popups.Remove(window);
            resume = DateTime.UtcNow.AddMilliseconds(350);
        }
        else if (window == frame && (kind == MoveSizeStart || kind == MoveSizeEnd))
        {
            movingOrSizing = kind == MoveSizeStart;
            if (!movingOrSizing) invalidateAppearance();
            settleUntil = DateTime.UtcNow.AddMilliseconds(120);
            wakeLayout();
        }
        else if (kind == LocationChange && obj == 0 && child == 0)
        {
            // The frame already drives the preview during a resize. Ignore the many
            // notifications from OneNote's editor and page-list children until it settles.
            if (window != frame)
            {
                if (movingOrSizing || DateTime.UtcNow < settleUntil) return;
                bool displaced = window == document ? layout.DocumentDisplaced : layout.SectionTabWindowDisplaced(window);
                if (!displaced) return;
                if (window != document)
                {
                    // Office emits separate events for the row, notebook tree,
                    // page list and editor. Reconcile the batch before the next
                    // WM_TIMER, outside the accessibility callback.
                    if (displacedPane != IntPtr.Zero) return;
                    if (Handle != IntPtr.Zero && PostMessage(Handle, RepairSectionPanes, IntPtr.Zero, IntPtr.Zero))
                    {
                        displacedPane = window;
                        return;
                    }
                }
            }
            wakeLayout();
        }
    }
    internal bool TrackingResize(Size currentSize)
    {
        if (currentSize != clientSize)
        {
            clientSize = currentSize;
            settleUntil = DateTime.UtcNow.AddMilliseconds(120);
        }
        return movingOrSizing || DateTime.UtcNow < settleUntil || PageStrip.NativeSizingLoop(thread);
    }
    protected override void WndProc(ref Message m)
    {
        if (m.Msg == RepairSectionPanes)
        {
            try
            {
                if (!layout.Alive || TrackingResize(layout.ClientBounds.Size) || !layout.TryRepairSectionPanes(displacedPane))
                    wakeLayout();
            }
            catch (System.ComponentModel.Win32Exception) { wakeLayout(); } // OneNote replaced the frame mid-message.
            finally { displacedPane = IntPtr.Zero; }
            return;
        }
        if (m.Msg == SidebarChanged) { wakeLayout(); return; }
        const int settingChange = 0x001A, sysColorChange = 0x0015, displayChange = 0x007E, themeChanged = 0x031A;
        const int dwmCompositionChanged = 0x031E, dwmColorizationColorChanged = 0x0320;
        if (m.Msg == settingChange || m.Msg == themeChanged || m.Msg == sysColorChange || m.Msg == displayChange ||
            m.Msg == dwmCompositionChanged || m.Msg == dwmColorizationColorChanged)
        {
            invalidateAppearance();
            wakeLayout();
        }
        if (m.Msg == 0x00ff && ((tabPicker != null && tabPicker.Visible) || GetForegroundWindow() == frame)) // WM_INPUT
        {
            MouseInput mouse;
            uint size = MouseSize;
            if (GetRawInputData(m.LParam, 0x10000003, out mouse, ref size, (uint)(8 + 2 * IntPtr.Size)) == MouseSize &&
                mouse.Type == 0 && (mouse.ButtonFlags & 0x155) != 0)
            {
                var position = new Point(GetMessagePos());
                if (tabPicker != null && tabPicker.Visible) tabPicker.DismissOnOutsidePress(position, GetMessageTime());
                if ((mouse.ButtonFlags & (SystemInformation.MouseButtonsSwapped ? 1 : 4)) != 0 && GetForegroundWindow() == frame)
                {
                    var hit = WindowFromPoint(position);
                    if (hit == document || IsChild(document, hit))
                    {
                        secondaryPress = GetMessageTime();
                        markGesture(secondaryPress.Value);
                    }
                }
            }
        }
        base.WndProc(ref m);
    }
    internal bool Pending
    {
        get
        {
            popups.RemoveWhere(p => !IsWindowVisible(p));
            return popups.Count > 0 || DateTime.UtcNow < resume || PageStrip.MenuInputActive(frame, thread);
        }
    }
    public void Dispose()
    {
        layout.NativeSidebarChanged -= PostSidebarChange;
        if (mouseRegistered) RegisterMouse(1, IntPtr.Zero); // RIDEV_REMOVE
        if (hook != IntPtr.Zero) UnhookWinEvent(hook);
        if (locationHook != IntPtr.Zero) UnhookWinEvent(locationHook);
        if (focusHook != IntPtr.Zero) UnhookWinEvent(focusHook);
        DestroyHandle();
    }
    [StructLayout(LayoutKind.Sequential)]
    private struct RawDevice { public ushort Page, Usage; public uint Flags; public IntPtr Target; }
    [StructLayout(LayoutKind.Sequential)]
    private struct MouseInput
    {
        public uint Type, Size;
        public IntPtr Device, WParam;
        public ushort Flags, Padding, ButtonFlags, ButtonData;
        public uint RawButtons;
        public int LastX, LastY;
        public uint Extra;
    }
    private static readonly uint MouseSize = (uint)Marshal.SizeOf(typeof(MouseInput));
    private static bool RegisterMouse(uint flags, IntPtr target)
    {
        var mouse = new RawDevice { Page = 1, Usage = 2, Flags = flags, Target = target };
        return RegisterRawInputDevices(ref mouse, 1, (uint)Marshal.SizeOf(typeof(RawDevice)));
    }
    [DllImport("user32.dll")] private static extern bool RegisterRawInputDevices(ref RawDevice device, uint count, uint size);
    [DllImport("user32.dll")] private static extern uint GetRawInputData(IntPtr input, uint command, out MouseInput data, ref uint size, uint headerSize);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr window, int message, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] private static extern int GetMessagePos();
    [DllImport("user32.dll")] private static extern int GetMessageTime();
    [DllImport("user32.dll")] internal static extern IntPtr WindowFromPoint(Point p);
    [DllImport("user32.dll")] private static extern bool IsChild(IntPtr parent, IntPtr child);
    private delegate void WinEvent(IntPtr hook, uint kind, IntPtr window, int obj, int child, uint thread, uint time);
    [DllImport("user32.dll")] private static extern IntPtr SetWinEventHook(uint first, uint last, IntPtr module, WinEvent callback, uint process, uint thread, uint flags);
    [DllImport("user32.dll")] private static extern bool UnhookWinEvent(IntPtr hook);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
}
