using System;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

// A single accessible button, with the source notebook in a colored cell like a bookmark row.
internal sealed class FloatieTabButton : Button
{
    internal FloatieTabButton(BookmarkNotebook notebook, TabRenderer palette)
    {
        string name = notebook == null ? "Unknown notebook" : notebook.Name;
        var cover = palette.NotebookCover(notebook == null ? System.Drawing.Color.Empty : notebook.Color,
            notebook == null ? name : notebook.GroupKey);
        var badge = palette.NotebookFill(cover);
        var badgeBrush = FloatieContent.Brush(badge);
        var normal = FloatieContent.Brush(palette.Tab);
        var hover = FloatieContent.Brush(palette.Hover);
        var ink = FloatieContent.Brush(palette.Ink);
        var borderBrush = FloatieContent.Brush(palette.HighContrast ? palette.Ink : palette.GroupButtonFill(badge));
        int radius = TabRenderer.CornerRadius(96);
        var source = new TextBlock { Text = name, Foreground = FloatieContent.Brush(palette.NotebookInk(badge)),
            Padding = new Thickness(7, 3, 7, 3), TextTrimming = TextTrimming.CharacterEllipsis,
            MaxWidth = 196, VerticalAlignment = VerticalAlignment.Center };
        var chip = new Border { Background = badgeBrush, Child = source,
            CornerRadius = new CornerRadius(radius - 1, 0, 0, radius - 1) };
        var action = new TextBlock { Text = "Open in tab", Padding = new Thickness(7, 3, 7, 3),
            VerticalAlignment = VerticalAlignment.Center, Foreground = ink };
        var segments = new Grid();
        segments.ColumnDefinitions.Add(new ColumnDefinition());
        segments.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        Grid.SetColumn(action, 1);
        segments.Children.Add(chip);
        segments.Children.Add(action);
        var frame = new Border { CornerRadius = new CornerRadius(radius), Background = normal,
            BorderBrush = borderBrush, BorderThickness = new Thickness(1), Child = segments };
        Content = frame;
        Template = new ControlTemplate(typeof(Button)) {
            VisualTree = new FrameworkElementFactory(typeof(ContentPresenter))
        };
        HorizontalAlignment = HorizontalAlignment.Right;
        Margin = new Thickness(4, 4, 4, 2);
        FontFamily = new FontFamily("Segoe UI");
        FontSize = 12;
        Cursor = Cursors.Hand;
        ToolTip = "Open " + name + " page in a new tab";
        AutomationProperties.SetName(this, "Open in tab");
        AutomationProperties.SetHelpText(this, ToolTip.ToString());

        Action refresh = delegate {
            bool hot = IsKeyboardFocused || IsMouseOver;
            frame.Background = hot ? hover : normal;
            frame.BorderBrush = hot ? ink : borderBrush;
            action.Foreground = hot && palette.HighContrast ?
                FloatieContent.Brush(System.Drawing.SystemColors.HighlightText) : ink;
            frame.BorderThickness = IsKeyboardFocused ? new Thickness(2) : new Thickness(1);
            // Keep the label and hit bounds in place when keyboard focus enters the button.
            frame.Padding = IsKeyboardFocused ? new Thickness(0) : new Thickness(1);
        };
        IsMouseDirectlyOverChanged += delegate { refresh(); };
        MouseEnter += delegate { refresh(); };
        MouseLeave += delegate { refresh(); };
        IsKeyboardFocusedChanged += delegate { refresh(); };
        refresh();
    }
}
