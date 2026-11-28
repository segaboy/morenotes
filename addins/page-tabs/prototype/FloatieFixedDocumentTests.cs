using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Windows.Xps.Packaging;
using GdiColor = System.Drawing.Color;
using XpsPath = System.Windows.Shapes.Path;

internal static class FloatieFixedDocumentTests
{
    private static void Check(bool ok, string message) { if (!ok) throw new InvalidOperationException(message); }

    internal static void Run()
    {
        string path = Path.Combine(Path.GetTempPath(), "MoreTabs-fixed-" + Guid.NewGuid().ToString("N") + ".xps");
        try
        {
            WriteSample(path);
            bool pageRequestCompleted = false;
            using (var fixedView = FloatieFixedDocument.TryOpen(path, GdiColor.MidnightBlue, GdiColor.White))
            {
                Check(fixedView != null, "A native XPS export could not be opened.");
                var view = (DocumentViewer)fixedView.View;
                var natural = fixedView.ContentSize;
                Check(natural.Width > 140 && natural.Width < 350 && natural.Height > 75 && natural.Height < 250,
                    "The native layout kept paper margins or lost a printed page: " + natural);
                view.ApplyTemplate();
                var page = ((FixedDocumentSequence)view.Document).References[0].GetDocument(false).Pages[0].GetPageRoot(false);
                Check(page.Width == natural.Width && ((SolidColorBrush)page.Background).Color == Colors.MidnightBlue,
                    "The cropped native page did not retain the Floatie's paper.");
                CheckRendering(view, natural);
                ApplicationCommands.SelectAll.Execute(null, view);
                Check(ApplicationCommands.Copy.CanExecute(null, view), "WPF could not select native XPS text.");
                string copied = null;
                DataObjectCopyingEventHandler intercept = (s, e) => {
                    copied = e.DataObject.GetData(DataFormats.UnicodeText) as string;
                    e.CancelCommand();
                };
                DataObject.AddCopyingHandler(view, intercept);
                try { ApplicationCommands.Copy.Execute(null, view); }
                finally { DataObject.RemoveCopyingHandler(view, intercept); }
                Check(copied != null && copied.Contains("Trail plan") && copied.Contains("Scout the trail") &&
                    copied.Contains("Return route"), "Copying a multi-page native Floatie lost its selectable text.");
                // A resize can request a page just before the user closes a Floatie.
                var second = ((FixedDocumentSequence)view.Document).References[0].GetDocument(false).Pages[1];
                second.GetPageRootCompleted += (s, e) => pageRequestCompleted = e.Error == null && e.Result != null;
                second.GetPageRootAsync(true);
            }
            File.Delete(path);
            var pending = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, (Action)delegate { pending.Continue = false; });
            Dispatcher.PushFrame(pending);
            Check(pageRequestCompleted, "A pending page request needed the closed Floatie's export.");
            File.WriteAllText(path, "unavailable");
            Check(FloatieFixedDocument.TryOpen(path, GdiColor.White, GdiColor.Black) == null,
                "An invalid native export must allow the text-based fallback.");
        }
        finally { File.Delete(path); }
        Console.WriteLine("PASS native Floatie XPS layout, compact page bounds, dark paper, multi-page text selection and invalid-export fallback.");
    }

    private static IEnumerable<Visual> Visuals(Visual parent)
    {
        yield return parent;
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            foreach (var child in Visuals((Visual)VisualTreeHelper.GetChild(parent, i))) yield return child;
    }

    private static void CheckRendering(DocumentViewer view, Size natural)
    {
        // Use an invisible HWND so WPF loads and arranges the native text and
        // vectors just as it does when hosted in the Floatie.
        using (var window = new HwndSource(new HwndSourceParameters("MoreTabs fixed-page fixture") {
            WindowStyle = unchecked((int)0x80000000), PositionX = -23000, PositionY = -23000,
            Width = (int)natural.Width, Height = (int)natural.Height
        }))
        {
            window.RootVisual = view;
            view.Measure(natural);
            view.Arrange(new Rect(natural));
            view.UpdateLayout();
            var tasks = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, (Action)delegate { tasks.Continue = false; });
            Dispatcher.PushFrame(tasks);
            view.UpdateLayout();
            var scroll = (ScrollViewer)view.Template.FindName("PART_ContentHost", view);
            Check(scroll.ComputedHorizontalScrollBarVisibility != Visibility.Visible &&
                scroll.ComputedVerticalScrollBarVisibility != Visibility.Visible &&
                Math.Abs(scroll.ExtentWidth - natural.Width) < 1 && Math.Abs(scroll.ExtentHeight - natural.Height) < 1,
                "A compact native Floatie retained print-paper scroll extents.");
            var visuals = Visuals(view).ToArray();
            var title = visuals.OfType<Glyphs>().Single(g => g.UnicodeString == "Trail plan");
            var date = visuals.OfType<Glyphs>().Single(g => g.UnicodeString == "Thursday, May 23");
            var body = visuals.OfType<Glyphs>().Single(g => g.UnicodeString == "Scout the trail");
            var origin = title.TranslatePoint(new Point(title.OriginX, title.OriginY), view);
            var fromTitle = body.TranslatePoint(new Point(body.OriginX, body.OriginY), view) - origin;
            var fromHeading = date.TranslatePoint(new Point(date.OriginX, date.OriginY), view) - origin;
            Check(Math.Abs(fromTitle.X - 26) < .01 && Math.Abs(fromTitle.Y - 50) < .01 &&
                Math.Abs(fromHeading.X) < .01 && Math.Abs(fromHeading.Y - 16) < .01 &&
                title.FontRenderingEmSize == 28 && body.FontRenderingEmSize == 17 && date.FontRenderingEmSize == 11,
                "The native heading, date and indented task lost their original baselines or sizes.");
            var image = new RenderTargetBitmap((int)natural.Width, (int)natural.Height, 96, 96, PixelFormats.Pbgra32);
            image.Render(view);
            int stride = image.PixelWidth * 4;
            var bytes = new byte[image.PixelHeight * stride];
            image.CopyPixels(bytes, stride, 0);
            Check(bytes[0] == Colors.MidnightBlue.B && bytes[1] == Colors.MidnightBlue.G &&
                bytes[2] == Colors.MidnightBlue.R && bytes[3] == 255, "Print-paper white overrode the actual page background.");
            int red = 0, white = 0, blue = 0;
            for (int i = 0; i < bytes.Length; i += 4)
            {
                if (bytes[i + 2] > 140 && bytes[i + 1] < 32 && bytes[i] < 96) red++;
                if (bytes[i + 2] > 240 && bytes[i + 1] > 240 && bytes[i] > 240) white++;
                if (bytes[i] > 210 && bytes[i + 1] > 140 && bytes[i + 2] < 155) blue++;
            }
            Check(red >= 8 && white >= 20 && blue >= 20, "The painted Floatie lost the red task circles, light heading or authored blue text.");
            view.Measure(new Size(natural.Width / 2, natural.Height / 2));
            view.Arrange(new Rect(new Size(natural.Width / 2, natural.Height / 2)));
            view.UpdateLayout();
            Check(scroll.ComputedHorizontalScrollBarVisibility == Visibility.Visible && scroll.ComputedVerticalScrollBarVisibility == Visibility.Visible,
                "A smaller native viewport could not scroll across both dimensions.");
            window.RootVisual = null;
        }
    }

    internal static void WriteSample(string path)
    {
        var document = new FixedDocument();
        var font = new Uri(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Fonts), "segoeui.ttf"));
        for (int i = 0; i < 2; i++)
        {
            var page = new FixedPage { Width = 816, Height = 1056 };
            page.Children.Add(new XpsPath { Fill = Brushes.White, Data = new RectangleGeometry(new Rect(0, 0, 816, 1056)) });
            page.Children.Add(new Glyphs { OriginX = 70, OriginY = 78, FontRenderingEmSize = 28,
                FontUri = font, Fill = Brushes.Black, UnicodeString = i == 0 ? "Trail plan" : "Return route" });
            if (i == 0) page.Children.Add(new Glyphs { OriginX = 70, OriginY = 94, FontRenderingEmSize = 11,
                FontUri = font, Fill = Brushes.Gray, UnicodeString = "Thursday, May 23" });
            var indented = new Canvas { RenderTransform = new TranslateTransform(10, 24) };
            indented.Children.Add(new XpsPath { Stroke = Brushes.Red, StrokeThickness = 1,
                Data = new EllipseGeometry(new Point(73, 98), 6, 6) });
            indented.Children.Add(new Glyphs { OriginX = 86, OriginY = 104, FontRenderingEmSize = 17,
                FontUri = font, Fill = Brushes.LightSkyBlue, UnicodeString = i == 0 ? "Scout the trail" : "Check the map" });
            page.Children.Add(indented);
            document.Pages.Add(new PageContent { Child = page });
        }
        using (var package = new XpsDocument(path, FileAccess.Write))
            XpsDocument.CreateXpsDocumentWriter(package).Write(document);
    }
}
