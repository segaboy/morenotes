using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

internal static class MenuLogo
{
    private static readonly Bitmap artwork = Load();

    // Bounds of the notebook-and-plus emblem, up to the gap before the original lettering.
    internal static readonly Bitmap NotebookIcon = artwork.Clone(new Rectangle(0, 0, 88, 81), artwork.PixelFormat);

    private static Bitmap Load()
    {
        // Trim the transparent margins from the repository artwork and downsample once for menu use.
        using (var source = new Bitmap(typeof(MenuLogo), "moretabs-logo.png"))
        {
            var trimmed = new Rectangle(76, 145, 2001, 404);
            var bitmap = new Bitmap(400, 81, PixelFormat.Format32bppPArgb);
            using (var g = Graphics.FromImage(bitmap))
            {
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.Half;
                g.DrawImage(source, new Rectangle(0, 0, bitmap.Width, bitmap.Height), trimmed, GraphicsUnit.Pixel);
            }
            return bitmap;
        }
    }

    internal static int WidthForHeight(int height) { return (int)Math.Round(height * artwork.Width / (double)artwork.Height); }

    internal static void Draw(Graphics g, Rectangle bounds, Color background, TabRenderer palette)
    {
        if (bounds.IsEmpty) return;
        var saved = g.Save();
        try
        {
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            const int split = 92;
            int iconWidth = (int)Math.Round(bounds.Width * split / (double)artwork.Width);
            palette.Artwork.DrawIcon(g, new Rectangle(bounds.Left, bounds.Top,
                (int)Math.Round(bounds.Width * NotebookIcon.Width / (double)artwork.Width), bounds.Height));
            Color ink = palette.HighContrast ? SystemColors.WindowText : palette.Artwork.WordmarkInk(background);
            var tint = new ColorMatrix { Matrix00 = 0, Matrix11 = 0, Matrix22 = 0,
                Matrix40 = ink.R / 255f, Matrix41 = ink.G / 255f, Matrix42 = ink.B / 255f };
            using (var attributes = new ImageAttributes())
            {
                attributes.SetColorMatrix(tint);
                g.DrawImage(artwork, Rectangle.FromLTRB(bounds.Left + iconWidth, bounds.Top, bounds.Right, bounds.Bottom),
                    split, 0, artwork.Width - split, artwork.Height, GraphicsUnit.Pixel, attributes);
            }
        }
        finally { g.Restore(saved); }
    }
}
