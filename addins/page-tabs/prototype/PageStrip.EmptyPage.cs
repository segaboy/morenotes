using System;
using System.Drawing;
using System.Windows.Forms;

internal sealed partial class PageStrip
{
    internal EmptyPage StartScreen { get; private set; }
    private string emptyPageId;
    private bool keepPageCovered;
    private bool WaitingOnEmptyPage
    {
        get { return state != null && state.ShowEmptyPage && state.ClosedLastTab && state.Tabs.Count == 0; }
    }
    private Rectangle ToolScreenBounds(ToolStripItem item)
    {
        var owner = item.GetCurrentParent();
        return owner == this && item.Available && item.Placement == ToolStripItemPlacement.Main
            ? RectangleToScreen(item.Bounds) : Rectangle.Empty;
    }
    private void UpdateEmptyPage()
    {
        // Keep the old page covered while OneNote loads an explicitly picked tab.
        if (WaitingOnEmptyPage) keepPageCovered = true;
        if (!keepPageCovered) return;
        if (state == null || !state.ShowEmptyPage || attachedLayout == null || !Host.Visible || !Host.Enabled)
        {
            if (state == null || !state.ShowEmptyPage) keepPageCovered = false;
            ReleaseEmptyPage();
            return;
        }
        var canvas = attachedLayout.PageCanvas;
        if (StartScreen != null && StartScreen.Canvas != canvas) ReleaseEmptyPage();
        if (canvas == IntPtr.Zero) return;
        if (StartScreen == null)
            StartScreen = new EmptyPage(canvas, () => FocusTab(pagePicker, StartScreen.Handle));
        bool dark = appearance.DarkSections;
        var paper = highContrast ? SystemColors.Window : dark ? Color.FromArgb(33, 32, 35) : Color.FromArgb(251, 250, 249);
        var ink = highContrast ? SystemColors.WindowText : dark ? Color.FromArgb(241, 239, 244) : Color.FromArgb(49, 43, 56);
        bool nativeBand = SectionHeader != null && SectionHeader.Visible;
        if (nativeBand && SectionHeader.AccentColor != appearance.StartBand) UpdateSectionHeader();
        StartScreen.Place(attachedLayout, ToolScreenBounds(pagePicker), ToolScreenBounds(bookmarks), paper, ink, appearance, !nativeBand);
        if (GetForegroundWindow() == frame) GuardEmptyPageFocus(ForegroundFocus());
    }
    internal void GuardEmptyPageFocus(IntPtr focused)
    {
        if (StartScreen != null && StartScreen.Visible && !StartScreen.IsDisposed &&
            GetForegroundWindow() == frame && focused == ForegroundFocus()) StartScreen.GuardEditorFocus(focused);
    }
    private void ReleaseEmptyPage()
    {
        var screen = StartScreen;
        if (screen == null) return;
        StartScreen = null;
        screen.Dispose();
        if (!Disposing && SectionHeader != null && SectionHeader.Visible) UpdateSectionHeader();
    }
}
