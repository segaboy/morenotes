using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Controls.Primitives;

// OneNote lays outlines out independently. Select across the original text blocks without
// reflowing their positions, table cells, formatted runs or embedded pictures into an editor.
internal sealed class FloatieSelection : FrameworkElement
{
    private readonly ScrollViewer viewport;
    private readonly Grid paper = new Grid { Background = Brushes.Transparent };
    private TextBlock[] blocks;
    private int[] starts;
    private int anchor, end;
    private Image selectedImage;
    private readonly MenuItem copyImage;

    internal FloatieSelection(ScrollViewer viewport, FrameworkElement body)
    {
        this.viewport = viewport;
        IsHitTestVisible = false;
        paper.Children.Add(this);
        ResetBody(body);
        viewport.Content = paper;
        viewport.CommandBindings.Add(new CommandBinding(ApplicationCommands.Copy,
            delegate { Copy(); }, (sender, e) => e.CanExecute = anchor != end || selectedImage != null));
        viewport.CommandBindings.Add(new CommandBinding(ApplicationCommands.SelectAll,
            delegate { SetRange(0, starts[blocks.Length]); }, (sender, e) => e.CanExecute = blocks.Length > 0));
        var menu = new ContextMenu();
        menu.Items.Add(new MenuItem { Header = "_Copy", Command = ApplicationCommands.Copy, CommandTarget = viewport });
        copyImage = new MenuItem { Header = "Copy _image" };
        Image contextImage = null;
        copyImage.Click += delegate { CopyPicture(contextImage); };
        menu.Items.Add(copyImage);
        menu.Items.Add(new MenuItem { Header = "Select _all", Command = ApplicationCommands.SelectAll, CommandTarget = viewport });
        viewport.ContextMenu = menu;
        Action<Image> showImageCommand = image => {
            contextImage = image;
            copyImage.Visibility = contextImage == null ? Visibility.Collapsed : Visibility.Visible;
        };
        viewport.ContextMenuOpening += (sender, e) => showImageCommand(selectedImage);
        paper.PreviewMouseRightButtonUp += (sender, e) => {
            var point = e.GetPosition(viewport);
            showImageCommand(Ancestor<Image>(e.OriginalSource));
            menu.PlacementTarget = viewport;
            menu.Placement = PlacementMode.RelativePoint;
            menu.PlacementRectangle = new Rect(point, new Size());
            menu.IsOpen = true;
            e.Handled = true;
        };
        paper.PreviewMouseLeftButtonDown += BeginSelection;
        paper.MouseMove += ExtendSelection;
        paper.PreviewMouseLeftButtonUp += (sender, e) => {
            if (!paper.IsMouseCaptured) return;
            paper.ReleaseMouseCapture();
            e.Handled = true;
        };
        viewport.PreviewKeyDown += (sender, e) => {
            if (Keyboard.Modifiers != ModifierKeys.Shift || (e.Key != Key.Left && e.Key != Key.Right)) return;
            int direction = e.Key == Key.Left ? -1 : 1;
            int i = BlockAt(end);
            if (i < 0) return;
            var next = At(i, end).GetNextInsertionPosition(direction < 0 ? LogicalDirection.Backward : LogicalDirection.Forward);
            int offset = next != null ? Offset(i, next) : direction < 0 && i > 0 ? starts[i] - 1 :
                direction > 0 && i + 1 < blocks.Length ? starts[i + 1] : end;
            SetRange(anchor, offset);
            e.Handled = true;
        };
    }

    private void ResetBody(FrameworkElement body)
    {
        if (paper.Children.Count == 2) paper.Children.RemoveAt(0);
        paper.Children.Insert(0, body);
        anchor = end = 0;
        selectedImage = null;
        blocks = TextBlocks(body).ToArray();
        starts = new int[blocks.Length + 1];
        for (int i = 0; i < blocks.Length; i++)
        {
            blocks[i].Cursor = Cursors.IBeam;
            starts[i + 1] = starts[i] + blocks[i].ContentStart.GetOffsetToPosition(blocks[i].ContentEnd) + 1;
        }
        InvalidateVisual();
    }

    private static IEnumerable<TextBlock> TextBlocks(DependencyObject element)
    {
        var text = element as TextBlock;
        if (text != null) { yield return text; yield break; }
        foreach (var child in LogicalTreeHelper.GetChildren(element).OfType<DependencyObject>())
            foreach (var block in TextBlocks(child)) yield return block;
    }

    private static T Ancestor<T>(object source) where T : DependencyObject
    {
        var node = source as DependencyObject;
        while (node != null && !(node is T))
            node = node is Visual ? VisualTreeHelper.GetParent(node) : LogicalTreeHelper.GetParent(node);
        return node as T;
    }

    private void BeginSelection(object sender, MouseButtonEventArgs e)
    {
        viewport.Focus();
        var image = Ancestor<Image>(e.OriginalSource);
        if (image != null)
        {
            SetRange(0, 0);
            selectedImage = image;
            InvalidateVisual();
            CommandManager.InvalidateRequerySuggested();
        }
        else
        {
            int i = Array.IndexOf(blocks, Ancestor<TextBlock>(e.OriginalSource));
            if (i < 0) { SetRange(0, 0); return; }
            var pos = blocks[i].GetPositionFromPoint(e.GetPosition(blocks[i]), true);
            if (pos == null) return;
            int index = Offset(i, pos);
            if (e.ClickCount >= 3) SetRange(starts[i], starts[i + 1] - 1);
            else if (e.ClickCount == 2)
            {
                TextPointer start = pos, finish = pos;
                while (WordCharacter(start, LogicalDirection.Backward)) start = start.GetNextInsertionPosition(LogicalDirection.Backward);
                while (WordCharacter(finish, LogicalDirection.Forward)) finish = finish.GetNextInsertionPosition(LogicalDirection.Forward);
                SetRange(Offset(i, start), Offset(i, finish));
            }
            else SetRange((Keyboard.Modifiers & ModifierKeys.Shift) != 0 ? anchor : index, index);
            paper.CaptureMouse();
        }
        e.Handled = true;
    }

    private static bool WordCharacter(TextPointer pos, LogicalDirection direction)
    {
        var next = pos.GetNextInsertionPosition(direction);
        if (next == null) return false;
        string text = new TextRange(pos, next).Text;
        return text.Length > 0 && !Char.IsWhiteSpace(text[0]);
    }

    private void ExtendSelection(object sender, MouseEventArgs e)
    {
        if (!paper.IsMouseCaptured) return;
        var point = e.GetPosition(viewport);
        if (point.Y < 0 || point.Y > viewport.ActualHeight)
            viewport.ScrollToVerticalOffset(viewport.VerticalOffset + (point.Y < 0 ? point.Y : point.Y - viewport.ActualHeight));
        if (point.X < 0 || point.X > viewport.ActualWidth)
            viewport.ScrollToHorizontalOffset(viewport.HorizontalOffset + (point.X < 0 ? point.X : point.X - viewport.ActualWidth));
        int closest = -1;
        double distance = Double.PositiveInfinity;
        for (int i = 0; i < blocks.Length; i++)
        {
            var block = blocks[i];
            var local = e.GetPosition(block);
            double dx = Math.Max(0, Math.Max(-local.X, local.X - block.ActualWidth));
            double dy = Math.Max(0, Math.Max(-local.Y, local.Y - block.ActualHeight));
            double squared = dx * dx + dy * dy;
            if (squared >= distance) continue;
            distance = squared;
            closest = i;
            if (squared == 0) break;
        }
        if (closest < 0) return;
        var pos = blocks[closest].GetPositionFromPoint(e.GetPosition(blocks[closest]), true);
        if (pos != null) SetRange(anchor, Offset(closest, pos));
    }

    private int Offset(int i, TextPointer pos) { return starts[i] + blocks[i].ContentStart.GetOffsetToPosition(pos); }
    private TextPointer At(int i, int offset)
    {
        return blocks[i].ContentStart.GetPositionAtOffset(Math.Max(starts[i], Math.Min(starts[i + 1] - 1, offset)) - starts[i]);
    }
    private int BlockAt(int offset)
    {
        if (blocks.Length == 0) return -1;
        int i = Array.BinarySearch(starts, offset);
        return Math.Min(blocks.Length - 1, i < 0 ? ~i - 1 : i);
    }
    private void SetRange(int from, int to)
    {
        if (anchor == from && end == to && selectedImage == null) return;
        anchor = from;
        end = to;
        selectedImage = null;
        InvalidateVisual();
        CommandManager.InvalidateRequerySuggested();
    }
    private void Copy()
    {
        if (selectedImage != null) { CopyPicture(selectedImage); return; }
        if (anchor == end) return;
        int from = Math.Min(anchor, end), to = Math.Max(anchor, end);
        var text = new StringBuilder();
        int first = BlockAt(from), last = BlockAt(to);
        for (int i = first; i <= last; i++)
        {
            if (i != first)
            {
                var before = Ancestor<Border>(blocks[i - 1]);
                var after = Ancestor<Border>(blocks[i]);
                if (before != null && after != null && before != after && before.Parent == after.Parent && Grid.GetRow(before) == Grid.GetRow(after))
                    text.Append('\t');
                else text.AppendLine();
            }
            text.Append(new TextRange(At(i, from), At(i, to)).Text);
        }
        if (text.Length == 0) return;
        var data = new DataObject();
        data.SetText(text.ToString());
        Publish(data);
    }
    private void CopyPicture(Image image)
    {
        var bitmap = image == null ? null : image.Source as BitmapSource;
        if (bitmap == null) return;
        var data = new DataObject();
        data.SetImage(bitmap);
        Publish(data);
    }
    private void Publish(DataObject data)
    {
        var copying = new DataObjectCopyingEventArgs(data, false);
        viewport.RaiseEvent(copying);
        if (copying.CommandCancelled) return;
        try { Clipboard.SetDataObject(data, true); }
        catch (ExternalException) { System.Media.SystemSounds.Beep.Play(); }
    }

    protected override void OnRender(DrawingContext g)
    {
        if (selectedImage != null)
        {
            var origin = selectedImage.TranslatePoint(new Point(), this);
            g.DrawRectangle(null, new Pen(SystemColors.HighlightBrush, 1), new Rect(origin, selectedImage.RenderSize));
            return;
        }
        if (anchor == end) return;
        int from = Math.Min(anchor, end), to = Math.Max(anchor, end);
        g.PushOpacity(.4);
        for (int i = BlockAt(from); i <= BlockAt(to); i++)
        {
            var origin = blocks[i].TranslatePoint(new Point(), this);
            var pos = At(i, from);
            var stop = At(i, to);
            while (pos.CompareTo(stop) < 0)
            {
                var next = pos.GetLineStartPosition(1);
                if (next == null || next.CompareTo(stop) > 0) next = stop;
                if (next.CompareTo(pos) <= 0) break;
                var a = pos.GetCharacterRect(LogicalDirection.Forward);
                var b = next.GetCharacterRect(LogicalDirection.Backward);
                if (!a.IsEmpty && !b.IsEmpty)
                {
                    var rect = Rect.Union(a, b);
                    rect.Offset(origin.X, origin.Y);
                    g.DrawRectangle(SystemColors.HighlightBrush, null, rect);
                }
                pos = next;
            }
        }
        g.Pop();
    }
}
