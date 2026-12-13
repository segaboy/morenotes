using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

internal enum GroupDropAction { Combine, Before, After }
internal delegate NotebookTabLabel GroupHitTest(Point pointer, NotebookTabLabel source, out GroupDropAction action);

// Capture stays on the source caption so crossing native child-window boundaries
// never turns the release into a tab click or changes the OneNote page.
internal sealed class GroupDrag : IDisposable
{
    internal const int HoldMilliseconds = 500;
    internal const int GapMilliseconds = 100;
    private readonly GroupHitTest hitTest;
    private readonly Action<string, string, GroupDropAction> drop;
    private readonly Action<NotebookTabLabel, NotebookTabLabel, GroupDropAction, int> preview;
    private GroupDropAction action;
    private readonly Timer timer = new Timer { Interval = 16 };
    private readonly Stopwatch hover = new Stopwatch();
    private NotebookTabLabel source, target;
    private GroupDragGhost ghost;
    private Point grab, pointer;
    private Rectangle clickArea;
    private int opacity;
    internal bool AllowAnimation = true;
    internal bool SuppressClick { get; private set; }
    internal bool Dragging { get { return source != null && SuppressClick; } }

    internal GroupDrag(GroupHitTest hitTest, Action<string, string, GroupDropAction> drop,
        Action<NotebookTabLabel, NotebookTabLabel, GroupDropAction, int> preview)
    {
        this.hitTest = hitTest;
        this.drop = drop;
        this.preview = preview;
        timer.Tick += delegate { Advance(); };
    }
    internal void Attach(NotebookTabLabel label)
    {
        label.AccessibleDescription += " Drag to the gap between notebooks to move the group. Hold over the middle of another group until its frame is solid to combine.";
        label.MouseDown += delegate(object sender, MouseEventArgs e) {
            if (e.Button != MouseButtons.Left) return;
            Cancel();
            SuppressClick = false;
            source = label;
            grab = label.PointToScreen(e.Location);
            Size drag = SystemInformation.DragSize;
            clickArea = new Rectangle(grab.X - drag.Width / 2, grab.Y - drag.Height / 2, drag.Width, drag.Height);
            label.Capture = true;
        };
        label.MouseMove += delegate(object sender, MouseEventArgs e) {
            if (source == label) Track(label.PointToScreen(e.Location));
        };
        label.MouseUp += delegate(object sender, MouseEventArgs e) {
            if (source != label || e.Button != MouseButtons.Left) return;
            Track(label.PointToScreen(e.Location));
            string key = target != null && target.DropReady ? target.GroupKey : null;
            string from = label.GroupKey;
            var chosen = action;
            Cancel();
            if (key != null) drop(key, from, chosen);
        };
        label.MouseCaptureChanged += delegate { if (source == label && !label.Capture) Cancel(); };
        label.VisibleChanged += delegate { if (!label.Visible) Forget(label); };
        label.Disposed += delegate { Forget(label); };
    }
    private void Forget(NotebookTabLabel label)
    {
        if (source == label) Cancel();
        else if (target == label) ClearTarget();
    }
    private void Track(Point screen)
    {
        if (!SuppressClick)
        {
            if (clickArea.Contains(screen)) return;
            SuppressClick = true;
            source.Cursor = Cursors.SizeAll;
            ghost = new GroupDragGhost(source, grab);
            timer.Start();
        }
        pointer = screen;
        ghost.MoveTo(pointer);
        Advance();
    }
    private void Advance()
    {
        // Mouse capture supplies movement even outside the strip. While stationary, the
        // timer advances the same target without consulting a second cursor coordinate.
        if (!Dragging) return;
        GroupDropAction nextAction;
        var next = hitTest(pointer, source, out nextAction);
        if (next != target || nextAction != action)
        {
            ClearTarget();
            target = next;
            action = nextAction;
            hover.Restart();
        }
        if (target != null)
        {
            bool combine = action == GroupDropAction.Combine;
            double t = Math.Min(1.0, hover.Elapsed.TotalMilliseconds / (combine ? HoldMilliseconds : GapMilliseconds));
            target.DropReady = !combine || t >= 1.0;
            // A gap accepts the drop on its first frame. Only combining requires a dwell.
            int strength = AllowAnimation ? 8 + (int)(247 * t * t * (3 - 2 * t)) : target.DropReady ? 255 : 72;
            if (strength != opacity)
            {
                opacity = strength;
                preview(target, source, action, opacity);
            }
        }
    }
    private void ClearTarget()
    {
        var previous = target;
        target = null;
        opacity = 0;
        if (previous != null)
        {
            previous.DropReady = false;
            preview(previous, null, action, 0);
        }
    }
    private void Cancel()
    {
        timer.Stop();
        ClearTarget();
        var previous = source;
        source = null;
        if (ghost != null) { ghost.Dispose(); ghost = null; }
        if (previous != null && !previous.IsDisposed)
        {
            previous.Cursor = null;
            previous.Capture = false;
        }
    }
    public void Dispose() { Cancel(); timer.Dispose(); }
}
