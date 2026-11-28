using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

internal sealed partial class PageStrip
{
    private static readonly Color[] groupColorPresets = {
        Color.Blue, Color.Teal, Color.Green, Color.Gold, Color.Orange, Color.Red, Color.Purple, Color.Gray
    };

    private void AddGroupCommands(ToolStripItemCollection items, NotebookTabLabel label)
    {
        if (label == toolsLabel || label.Pinned) items.Add(GroupColorMenu(label));
        items.Add(EffectMenu(label.GroupKey));
    }

    private ToolStripMenuItem GroupColorMenu(NotebookTabLabel label)
    {
        string key = label.GroupKey;
        Color saved = state.GroupColorFor(key, Color.Empty);
        var menu = new ToolStripMenuItem("Group color");
        menu.DropDown.Renderer = appearance;
        menu.DropDownItems.Add(new ToolStripMenuItem("Default", null, delegate { ChangeGroupColor(key, Color.Empty); }) {
            Checked = saved.IsEmpty
        });
        menu.DropDownItems.Add(new ToolStripSeparator());
        foreach (Color preset in groupColorPresets)
        {
            var choice = new ToolStripMenuItem(preset.Name, null, delegate { ChangeGroupColor(key, preset); }) {
                Checked = !saved.IsEmpty && saved.ToArgb() == preset.ToArgb()
            };
            var swatch = new Bitmap(16, 16);
            using (var graphics = Graphics.FromImage(swatch))
            using (var fill = new SolidBrush(preset))
            {
                graphics.FillRectangle(fill, 2, 2, 12, 12);
                graphics.DrawRectangle(SystemPens.WindowText, 2, 2, 11, 11);
            }
            choice.Image = swatch;
            choice.Disposed += delegate { swatch.Dispose(); };
            menu.DropDownItems.Add(choice);
        }
        menu.DropDownItems.Add(new ToolStripSeparator());
        menu.DropDownItems.Add(new ToolStripMenuItem("Custom color...", null, delegate {
            // Let the native menus finish dismissing before the color picker takes focus.
            BeginInvoke((Action)delegate {
                if (IsDisposed || !Host.Enabled || !NativeLayout.IsWindow(frame)) return;
                var initial = state.GroupColorFor(key, label.Pinned ? appearance.PinnedBand : appearance.ToolsBand);
                using (var dialog = new ColorDialog { AnyColor = true, FullOpen = true,
                    Color = initial.IsEmpty ? SystemColors.Control : initial })
                    if (dialog.ShowDialog(new OneNoteFrameOwner(frame)) == DialogResult.OK) ChangeGroupColor(key, dialog.Color);
            });
        }) { Checked = !saved.IsEmpty && !groupColorPresets.Any(c => c.ToArgb() == saved.ToArgb()) });
        return menu;
    }

    private void ChangeGroupColor(string key, Color color)
    {
        Perform(delegate { ApplyState(store.Change(s => s.SetGroupColor(key, color))); });
    }
}
