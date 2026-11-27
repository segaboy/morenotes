using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

// Capture stays on the source caption so crossing native child-window boundaries
// never turns the release into a tab click or changes the OneNote page.
internal sealed class GroupDrag : IDisposable
{
    internal const int HoldMilliseconds = 500;
    private readonly Func<Point, NotebookTabLabel> hitTest;
    private readonly Action<string, string> combine;
    private readonly Timer timer = new Timer { Interval = 50 };
    private readonly Stopwatch hover = new Stopwatch();
    private NotebookTabLabel source, target;
    private Rectangle clickArea;
    internal bool SuppressClick { get; private set; }

    internal GroupDrag(Func<Point, NotebookTabLabel> hitTest, Action<string, string> combine)
    {
        this.hitTest = hitTest;
        this.combine = combine;
        timer.Tick += delegate { Track(Cursor.Position); };
    }
    internal void Attach(NotebookTabLabel label)
    {
        label.AccessibleDescription += " Drag this label onto another notebook group and hold until its label is outlined to combine.";
        label.MouseDown += delegate(object sender, MouseEventArgs e) {
            if (e.Button != MouseButtons.Left) return;
            Cancel();
            SuppressClick = false;
            if (label.InListButton(e.Location)) return;
            source = label;
            var p = label.PointToScreen(e.Location);
            Size drag = SystemInformation.DragSize;
            clickArea = new Rectangle(p.X - drag.Width / 2, p.Y - drag.Height / 2, drag.Width, drag.Height);
            label.Capture = true;
        };
        label.MouseMove += delegate(object sender, MouseEventArgs e) {
            if (source == label) Track(label.PointToScreen(e.Location));
        };
        label.MouseUp += delegate(object sender, MouseEventArgs e) {
            if (source != label || e.Button != MouseButtons.Left) return;
            Track(label.PointToScreen(e.Location));
            string key = target != null && target.DropReady ? target.GroupKey : null;
            string from = source.GroupKey;
            Cancel();
            if (key != null) combine(key, from);
        };
        label.MouseCaptureChanged += delegate { if (source == label && !label.Capture) Cancel(); };
    }
    private void Track(Point screen)
    {
        if (source == null || (!SuppressClick && clickArea.Contains(screen))) return;
        SuppressClick = true;
        timer.Start();
        var next = hitTest(screen);
        if (next == source) next = null;
        if (next != target)
        {
            ClearTarget();
            target = next;
            hover.Restart();
        }
        if (target != null && !target.DropReady && hover.ElapsedMilliseconds >= HoldMilliseconds)
        {
            target.DropReady = true;
            target.Invalidate();
        }
        source.Cursor = target != null && target.DropReady ? Cursors.Hand : Cursors.SizeAll;
    }
    private void ClearTarget()
    {
        if (target != null && !target.IsDisposed)
        {
            target.DropReady = false;
            target.Invalidate();
        }
        target = null;
    }
    private void Cancel()
    {
        timer.Stop();
        ClearTarget();
        var previous = source;
        source = null;
        if (previous != null && !previous.IsDisposed)
        {
            previous.Cursor = Cursors.Hand;
            previous.Capture = false;
        }
    }
    public void Dispose() { Cancel(); timer.Dispose(); }
}
