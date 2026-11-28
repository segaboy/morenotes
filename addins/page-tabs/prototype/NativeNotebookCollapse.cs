using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Automation;

// Some Vertical Tabs layouts paint the notebook and section hierarchy on a
// shared surface. Let OneNote collapse it when its control exposes the state.
internal sealed class NativeNotebookCollapse
{
    private static readonly Condition collapseButton = new OrCondition(
        new PropertyCondition(AutomationElement.AutomationIdProperty, "NavBarCollapseNotebooksButton"),
        new PropertyCondition(AutomationElement.ClassNameProperty, "NavBarCollapseNotebooksButton"),
        new PropertyCondition(AutomationElement.AutomationIdProperty, "VTCollapseNavBarAnchorID"));
    private IntPtr owner, lastDocument;
    private DateTime nextProbe;
    private bool lastHide, accepted;
    private AutomationElement watched;
    private IntPtr watchedDocument;
    private int stateChanged;
    internal event Action StateChanged;
    // Invoke can return before the provider changes state. Never send a second
    // toggle while the first is outstanding, even if the setting has changed.
    private bool? pendingExpanded;
    internal bool NeedsRestore { get { return owner != IntPtr.Zero; } }
    internal bool ConfirmedCollapsed { get { return lastHide && accepted && !pendingExpanded.HasValue; } }

    internal bool TryCollapse(IntPtr document)
    {
        return Update(document, true, false);
    }

    internal void Restore(IntPtr document, bool finalAttempt = false)
    {
        if (NeedsRestore && owner != document) return;
        StopWatching();
        if (!NeedsRestore) { lastDocument = IntPtr.Zero; return; }
        Update(document, false, finalAttempt);
        if (!finalAttempt || !NeedsRestore) return;
        // There will be no later attachment tick. Give OneNote a short
        // opportunity to finish an outstanding transition before the strip exits.
        var elapsed = Stopwatch.StartNew();
        for (int i = 0; i < 4 && NeedsRestore && elapsed.ElapsedMilliseconds < 350; i++)
        {
            Thread.Sleep(50);
            Update(document, false, true);
        }
    }

    private bool Update(IntPtr document, bool hide, bool force)
    {
        if (document == IntPtr.Zero || (NeedsRestore && owner != document)) return false;
        bool dirty = Interlocked.Exchange(ref stateChanged, 0) != 0;
        if (!force && !dirty && lastDocument == document && lastHide == hide && DateTime.UtcNow < nextProbe) return accepted;
        lastDocument = document;
        lastHide = hide;
        nextProbe = DateTime.UtcNow.AddSeconds(3);
        accepted = hide && pendingExpanded.HasValue;
        try
        {
            var button = hide && watchedDocument == document ? watched : null;
            if (button == null) button = FindButton(document);
            Action change;
            bool expanded;
            if (button == null || !ReadCommand(button, out expanded, out change)) { StopWatching(); return accepted; }
            if (hide && watched != button) Watch(document, button);
            // Some Invoke-only providers update the displayed command without
            // raising a Name event. Checking the cached button on an idle tick
            // avoids another search through the navigation accessibility tree.
            if (hide) nextProbe = DateTime.UtcNow.AddMilliseconds(350);
            if (pendingExpanded.HasValue && pendingExpanded.Value != expanded)
            {
                nextProbe = DateTime.UtcNow.AddMilliseconds(250);
                return accepted;
            }
            pendingExpanded = null;
            bool wantExpanded = !hide;
            if (expanded != wantExpanded)
            {
                // A rebuilt provider may reuse an accessible element for a
                // different command. Recheck its identity before invoking it.
                if (hide && !IsCollapseButton(button)) { StopWatching(); return false; }
                change();
                owner = document;
                pendingExpanded = wantExpanded;
                accepted = true;
                if (!ReadCommand(button, out expanded, out change) || expanded != wantExpanded)
                {
                    nextProbe = DateTime.UtcNow.AddMilliseconds(250);
                    return true;
                }
                pendingExpanded = null;
            }
            // An initially collapsed notebook list never acquired an owner.
            // Restoration is complete only when the provider confirms expansion.
            if (!hide) owner = IntPtr.Zero;
            return accepted = true;
        }
        catch (Exception e) { if (!ProviderUnavailable(e)) throw; StopWatching(); return accepted; }
    }

    private void Watch(IntPtr document, AutomationElement button)
    {
        StopWatching();
        watched = button;
        watchedDocument = document;
        try
        {
            Automation.AddAutomationPropertyChangedEventHandler(button, TreeScope.Element, OnNativeStateChanged,
                ExpandCollapsePattern.ExpandCollapseStateProperty, AutomationElement.NameProperty);
        }
        catch (Exception e) { if (!ProviderUnavailable(e)) throw; }
    }

    private void StopWatching()
    {
        if (watched == null) return;
        var old = watched;
        watched = null;
        watchedDocument = IntPtr.Zero;
        try { Automation.RemoveAutomationPropertyChangedEventHandler(old, OnNativeStateChanged); }
        catch (Exception e) { if (!ProviderUnavailable(e)) throw; }
    }

    private void OnNativeStateChanged(object sender, AutomationPropertyChangedEventArgs args)
    {
        // UIA delivers on a provider thread. Wake the layout loop once for a
        // burst of notifications. All calls to OneNote stay on the UI thread.
        if (Interlocked.Exchange(ref stateChanged, 1) != 0) return;
        var changed = StateChanged;
        if (changed != null) changed();
    }

    private static bool IsCollapseButton(AutomationElement button)
    {
        var current = button.Current;
        string id = current.AutomationId;
        return current.IsEnabled && !current.IsOffscreen && (id == "NavBarCollapseNotebooksButton" ||
            id == "VTCollapseNavBarAnchorID" || current.ClassName == "NavBarCollapseNotebooksButton");
    }

    private static bool ProviderUnavailable(Exception e)
    {
        return e is ElementNotAvailableException || e is ElementNotEnabledException || e is InvalidOperationException ||
            e is COMException || e is UnauthorizedAccessException || e is TimeoutException || e is ArgumentException ||
            e is NotSupportedException;
    }

    private static AutomationElement FindButton(IntPtr document)
    {
        foreach (string name in new[] { "OneNote::NavigationUI", "OneNote::NavigationUIHost" })
        {
            IntPtr hwnd = IntPtr.Zero;
            for (int i = 0; i < 6; i++)
            {
                hwnd = FindWindowEx(document, hwnd, name, null);
                if (hwnd == IntPtr.Zero) break;
                if (!IsWindowVisible(hwnd) || IsHungAppWindow(hwnd)) continue;
                // Only search a native navigation provider. Do not enumerate
                // the whole frame, its documents, or notebook/page names.
                var root = AutomationElement.FromHandle(hwnd);
                var button = root.FindFirst(TreeScope.Subtree, collapseButton);
                if (button != null && button.Current.IsEnabled && !button.Current.IsOffscreen) return button;
            }
        }
        return null;
    }

    private static bool ReadCommand(AutomationElement button, out bool expanded, out Action change)
    {
        expanded = false;
        change = null;
        object pattern;
        if (button.TryGetCurrentPattern(ExpandCollapsePattern.Pattern, out pattern))
        {
            var control = (ExpandCollapsePattern)pattern;
            var state = control.Current.ExpandCollapseState;
            if (state != ExpandCollapseState.Collapsed && state != ExpandCollapseState.Expanded) return false;
            expanded = state == ExpandCollapseState.Expanded;
            change = expanded ? (Action)control.Collapse : control.Expand;
            return true;
        }
        // A simple push button sometimes exposes only the action it would
        // perform next. A generic or unrecognized localized name is ambiguous.
        if (!button.TryGetCurrentPattern(InvokePattern.Pattern, out pattern)) return false;
        var label = button.Current.Name;
        if (String.Equals(label, "Collapse sidebar", StringComparison.OrdinalIgnoreCase) ||
            String.Equals(label, "Collapse notebook list", StringComparison.OrdinalIgnoreCase)) expanded = true;
        else if (!String.Equals(label, "Expand sidebar", StringComparison.OrdinalIgnoreCase) &&
            !String.Equals(label, "Expand notebook list", StringComparison.OrdinalIgnoreCase)) return false;
        change = ((InvokePattern)pattern).Invoke;
        return true;
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string name, string title);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern bool IsHungAppWindow(IntPtr hwnd);
}
