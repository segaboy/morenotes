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
        if (!NeedsRestore) { lastDocument = IntPtr.Zero; return; }
        if (owner != document) return;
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
        if (!force && lastDocument == document && lastHide == hide && DateTime.UtcNow < nextProbe) return accepted;
        lastDocument = document;
        lastHide = hide;
        nextProbe = DateTime.UtcNow.AddSeconds(3);
        accepted = hide && pendingExpanded.HasValue;
        try
        {
            var button = FindButton(document);
            Action change;
            bool expanded;
            if (button == null || !ReadCommand(button, out expanded, out change)) return accepted;
            if (pendingExpanded.HasValue && pendingExpanded.Value != expanded)
            {
                nextProbe = DateTime.UtcNow.AddMilliseconds(250);
                return accepted;
            }
            pendingExpanded = null;
            bool wantExpanded = !hide;
            if (expanded != wantExpanded)
            {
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
        catch (Exception e) { if (!ProviderUnavailable(e)) throw; return accepted; }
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
