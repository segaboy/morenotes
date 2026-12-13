using System;
using System.Drawing;

internal static class NativePaperTests
{
    internal static void Run()
    {
        var green = Color.FromArgb(50, 205, 50);
        var muted = Color.FromArgb(40, 47, 48);
        var dark = Color.FromArgb(32, 31, 30);
        foreach (uint dpi in new uint[] { 96, 144, 192 })
        {
            var canvas = new Rectangle(-1100, 80, HostChrome.Px(540, dpi), HostChrome.Px(340, dpi));
            var paper = Color.FromArgb(216, 236, 207);
            foreach (bool left in new[] { false, true })
            {
                var extended = canvas;
                int hidden = HostChrome.Px(206, dpi);
                extended.Width += hidden;
                if (left) extended.X -= hidden;
                var observed = NativePaper.SampleVisible(extended, canvas, p => {
                    if (!canvas.Contains(p)) throw new InvalidOperationException("Sampled past the OneNote frame.");
                    return paper;
                }, dpi);
                if (observed.ToArgb() != paper.ToArgb())
                    throw new InvalidOperationException("Hiding the page list lost the green paper.");
            }
            foreach (var solid in new[] { green, muted, Color.White, dark })
            {
                var result = NativePaper.Sample(canvas, p => {
                    if (!canvas.Contains(p)) throw new InvalidOperationException("Paper sampled outside its canvas.");
                    return solid;
                }, dpi);
                if (result.ToArgb() != solid.ToArgb()) throw new InvalidOperationException("Uniform canvas color was lost.");
            }
            // A small patch of text near the upper left and a floating control midway down
            // the right edge leave enough of all four margins to identify the paper.
            var actual = NativePaper.Sample(canvas, p => {
                if (p.X < canvas.Left + canvas.Width / 3 && p.Y < canvas.Top + canvas.Height / 5) return Color.Black;
                if (p.X > canvas.Right - canvas.Width / 8 && Math.Abs(p.Y - (canvas.Top + canvas.Height / 2)) < 6) return Color.Empty;
                return green;
            }, dpi);
            if (actual.ToArgb() != green.ToArgb()) throw new InvalidOperationException("Minor obstructions hid the paper color.");
            if (!NativePaper.Sample(canvas, p => p.X < canvas.Left + canvas.Width / 2 ? green : Color.White, dpi).IsEmpty ||
                !NativePaper.Sample(canvas, p => p.Y < canvas.Bottom - canvas.Height / 8 ? green : Color.Empty, dpi).IsEmpty)
                throw new InvalidOperationException("A partial image or an obscured margin was treated as page paper.");
        }
        if (!NativePaper.Read(IntPtr.Zero).IsEmpty ||
            !NativePaper.Sample(new Rectangle(0, 0, 70, 60), p => green).IsEmpty)
            throw new InvalidOperationException("A missing or tiny canvas yielded a paper color.");
        Console.WriteLine("PASS native Floatie paper sampling across DPI, neutral and colored canvases, obstructions and mixed margins.");
    }
}
