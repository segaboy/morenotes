using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

// Capture stays on the source caption so crossing native child-window boundaries
// never turns the release into a tab click or changes the OneNote page.
internal sealed class GroupDrag : IDisposable
{
    internal const int HoldMilliseconds = 500;
    private const int InitialOpacity = 72;
    private readonly Func<Point, NotebookTabLabel> hitTest;
    private readonly Action<string, string> combine;
    private readonly Action<NotebookTabLabel, NotebookTabLabel, int> preview;
    private readonly Timer timer = new Timer { Interval = 32 };
    private readonly Stopwatch hover = new Stopwatch();
    private NotebookTabLabel source, target;
    private Rectangle clickArea;
    private int opacity;
    internal bool AllowAnimation = true;
    internal bool SuppressClick { get; private set; }

    internal GroupDrag(Func<Point, NotebookTabLabel> hitTest, Action<string, string> combine,
        Action<NotebookTabLabel, NotebookTabLabel, int> preview)
    {
        this.hitTest = hitTest;
        this.combine = combine;
        this.preview = preview;
        timer.Tick += delegate { Track(Cursor.Position); };
    }
    internal void Attach(NotebookTabLabel label)
    {
        label.AccessibleDescription += " Drag this label onto another notebook group. When its frame reaches full strength, release to combine the groups.";
        label.MouseDown += delegate(object sender, MouseEventArgs e) {
            if (e.Button != MouseButtons.Left) return;
            Cancel();
            SuppressClick = false;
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
            string from = label.GroupKey;
            Cancel();
            if (key != null) combine(key, from);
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
        if (target != null)
        {
            int elapsed = (int)Math.Min(HoldMilliseconds, hover.ElapsedMilliseconds);
            target.DropReady = elapsed == HoldMilliseconds;
            int strength = AllowAnimation ? InitialOpacity + (255 - InitialOpacity) * elapsed / HoldMilliseconds :
                target.DropReady ? 255 : InitialOpacity;
            if (strength != opacity)
            {
                opacity = strength;
                preview(target, source, opacity);
            }
        }
        source.Cursor = target != null && target.DropReady ? Cursors.Hand : Cursors.SizeAll;
    }
    private void ClearTarget()
    {
        var previous = target;
        target = null;
        opacity = 0;
        if (previous != null)
        {
            previous.DropReady = false;
            preview(previous, null, 0);
        }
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
