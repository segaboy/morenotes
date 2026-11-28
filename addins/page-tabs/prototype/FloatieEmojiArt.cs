using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

// Draw the installed Windows emoji font into a transparent Windows Imaging
// Component bitmap. DirectWrite shapes joined sequences, and Direct2D's color
// font option paints their intrinsic colors. GDI TextRenderer is the fallback.
internal static class FloatieEmojiArt
{
    internal static Bitmap RenderColor(string emoji, Size size, float emSize, Color ink)
    {
        if (String.IsNullOrEmpty(emoji) || size.Width <= 0 || size.Height <= 0 || emSize <= 0) return null;
        IWicFactory wic = null;
        IWicBitmap surface = null;
        IDrawingFactory drawing = null;
        IRenderTarget target = null;
        IWriteFactory writing = null;
        ITextFormat format = null;
        ISolidBrush brush = null;
        try
        {
            wic = (IWicFactory)new WicFactory();
            var pbgra = new Guid("6fddc324-4e03-4bfe-b185-3d77768dc910");
            wic.CreateBitmap(size.Width, size.Height, ref pbgra, 2, out surface); // WICBitmapCacheOnLoad
            var drawingId = typeof(IDrawingFactory).GUID;
            D2D1CreateFactory(0, ref drawingId, IntPtr.Zero, out drawing);
            var properties = new RenderTargetProperties { Type = 1, Format = 87, AlphaMode = 1, DpiX = 96, DpiY = 96 };
            drawing.CreateWicBitmapRenderTarget(surface, ref properties, out target);
            var writingId = typeof(IWriteFactory).GUID;
            DWriteCreateFactory(0, ref writingId, out writing);
            writing.CreateTextFormat("Segoe UI Emoji", IntPtr.Zero, 400, 0, 5, emSize, "", out format);
            format.SetTextAlignment(2); // center
            format.SetParagraphAlignment(1); // center
            format.SetWordWrapping(1); // no wrap
            var color = new BrushColor { R = ink.R / 255f, G = ink.G / 255f, B = ink.B / 255f, A = 1 };
            target.CreateSolidColorBrush(ref color, IntPtr.Zero, out brush);
            var bounds = new TextBounds { Right = size.Width, Bottom = size.Height };
            target.BeginDraw();
            target.Clear(IntPtr.Zero);
            target.DrawText(emoji, emoji.Length, format, ref bounds, brush, 4, 0); // ENABLE_COLOR_FONT
            target.EndDraw(IntPtr.Zero, IntPtr.Zero);
            return CopyBitmap(surface, size);
        }
        catch (ExternalException) { return null; }
        catch (DllNotFoundException) { return null; }
        catch (EntryPointNotFoundException) { return null; }
        finally
        {
            foreach (var owned in new object[] { brush, format, writing, target, drawing, surface, wic })
                if (owned != null) Marshal.ReleaseComObject(owned);
        }
    }

    private static Bitmap CopyBitmap(IWicBitmap source, Size size)
    {
        var bitmap = new Bitmap(size.Width, size.Height, PixelFormat.Format32bppPArgb);
        try
        {
            var data = bitmap.LockBits(new Rectangle(Point.Empty, size), ImageLockMode.WriteOnly, bitmap.PixelFormat);
            try { source.CopyPixels(IntPtr.Zero, data.Stride, size.Height * data.Stride, data.Scan0); }
            finally { bitmap.UnlockBits(data); }
            return bitmap;
        }
        catch { bitmap.Dispose(); throw; }
    }

    // These partial projections retain the native vtable slots through the CLR's
    // _VtblGap convention. Only methods needed for rendering one glyph are marshaled.
    [ComImport, Guid("cacaf262-9370-4615-a13b-9f5539da4c0a")] private class WicFactory { }
    [ComImport, Guid("ec5ec8a9-c395-4314-9c77-54d7a935ff70"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IWicFactory
    {
        void _VtblGap1_14();
        void CreateBitmap(int width, int height, ref Guid format, int cacheOptions, out IWicBitmap bitmap);
    }
    [ComImport, Guid("00000121-a8f2-4877-ba0a-fd2b6645fb94"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IWicBitmap
    {
        void _VtblGap1_4();
        void CopyPixels(IntPtr box, int stride, int size, IntPtr buffer);
    }
    [ComImport, Guid("06152247-6f50-465a-9245-118bfd3b6007"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IDrawingFactory
    {
        void _VtblGap1_10();
        void CreateWicBitmapRenderTarget(IWicBitmap bitmap, ref RenderTargetProperties properties, out IRenderTarget target);
    }
    [ComImport, Guid("2cd90694-12e2-11dc-9fed-001143a055f9"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IRenderTarget
    {
        void _VtblGap1_5();
        void CreateSolidColorBrush(ref BrushColor color, IntPtr properties, out ISolidBrush brush);
        void _VtblGap2_18();
        [PreserveSig] void DrawText([MarshalAs(UnmanagedType.LPWStr)] string text, int length, ITextFormat format,
            ref TextBounds bounds, ISolidBrush brush, int options, int measuring);
        void _VtblGap3_19();
        [PreserveSig] void Clear(IntPtr color);
        [PreserveSig] void BeginDraw();
        void EndDraw(IntPtr tag1, IntPtr tag2);
    }
    [ComImport, Guid("2cd906a9-12e2-11dc-9fed-001143a055f9"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface ISolidBrush { }
    [ComImport, Guid("b859ee5a-d838-4b5b-a2e8-1adc7d93db48"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IWriteFactory
    {
        void _VtblGap1_12();
        void CreateTextFormat([MarshalAs(UnmanagedType.LPWStr)] string family, IntPtr fonts, int weight, int style,
            int stretch, float size, [MarshalAs(UnmanagedType.LPWStr)] string locale, out ITextFormat format);
    }
    [ComImport, Guid("9c906818-31d7-4fd3-a151-7c5e225db55a"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface ITextFormat
    {
        void SetTextAlignment(int alignment);
        void SetParagraphAlignment(int alignment);
        void SetWordWrapping(int wrapping);
    }
    [StructLayout(LayoutKind.Sequential)] private struct RenderTargetProperties
    {
        internal int Type, Format, AlphaMode;
        internal float DpiX, DpiY;
        internal int Usage, MinLevel;
    }
    [StructLayout(LayoutKind.Sequential)] private struct BrushColor { internal float R, G, B, A; }
    [StructLayout(LayoutKind.Sequential)] private struct TextBounds { internal float Left, Top, Right, Bottom; }
    [DllImport("d2d1.dll", PreserveSig = false)]
    private static extern void D2D1CreateFactory(int type, ref Guid iid, IntPtr options, out IDrawingFactory factory);
    [DllImport("dwrite.dll", PreserveSig = false)]
    private static extern void DWriteCreateFactory(int type, ref Guid iid, out IWriteFactory factory);
}
