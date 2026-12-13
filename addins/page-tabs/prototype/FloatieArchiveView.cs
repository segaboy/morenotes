using System;
using System.IO;
using System.Drawing;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.Wpf;

// Desktop OneNote supplies a self-contained, continuous HTML representation.
// The browser only displays this export. The original page is opened via the pill.
internal sealed class FloatieArchiveView : Grid, IDisposable
{
    private readonly string path = Path.Combine(Path.GetTempPath(), "MoreTabs-" + Guid.NewGuid().ToString("N") + ".mht");
    private readonly Action<string> publish;
    private readonly Action showText;
    private readonly Func<FloatieWebArchive> captureCanvas;
    private readonly Action<bool> modeChanged;
    private readonly string themeScript;
    internal readonly WebView2 Browser;
    private bool closed;

    private static readonly Lazy<string> theme = new Lazy<string>(() => {
        using (var reader = new StreamReader(typeof(FloatieArchiveView).Assembly.GetManifestResourceStream("FloatiePaper.js")))
            return reader.ReadToEnd();
    });

    internal FloatieArchiveView(Action<string> publish, Color paper, Color ink, Action showText,
        Func<FloatieWebArchive> captureCanvas = null, Action<bool> modeChanged = null)
    {
        this.publish = publish;
        this.showText = showText;
        this.captureCanvas = captureCanvas;
        this.modeChanged = modeChanged;
        themeScript = theme.Value + String.Format(CultureInfo.InvariantCulture, "('#{0:X6}','#{1:X6}','{2}')",
            paper.ToArgb() & 0xffffff, ink.ToArgb() & 0xffffff, TabRenderer.Luminance(paper) < .179 ? "dark" : "light");
        Background = FloatieContent.Brush(paper);
        Browser = new WebView2 { AllowExternalDrop = false, DefaultBackgroundColor = paper };
        Children.Add(Browser);
        Loaded += Open;
    }

    private async void Open(object sender, RoutedEventArgs args)
    {
        Loaded -= Open;
        try
        {
            if (closed) return;
            // The triangle preview used OneNote's displayed pixels when available
            // and its continuous web export otherwise. Never print the page here.
            FloatieWebArchive archive = null;
            if (captureCanvas != null)
            {
                try { archive = captureCanvas(); }
                catch (System.Runtime.InteropServices.COMException) { } // OneNote can change pages during capture.
            }
            if (closed) return;
            if (archive == null) archive = ReadExport();
            if (closed) return;
            var profile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "MoreNotes", "MoreTabs", "FloatieBrowser");
            var environment = await CoreWebView2Environment.CreateAsync(null, profile);
            if (closed) return;
            var options = environment.CreateCoreWebView2ControllerOptions();
            options.IsInPrivateModeEnabled = true;
            await Browser.EnsureCoreWebView2Async(environment, options);
            if (closed) return;
            var core = Browser.CoreWebView2;
            var uri = archive.Page.AbsoluteUri;
            var settings = core.Settings;
            settings.IsScriptEnabled = archive.IsCanvas; // Only host-generated canvas markup uses selection events.
            settings.IsWebMessageEnabled = false;
            settings.AreHostObjectsAllowed = false;
            settings.AreDevToolsEnabled = false;
            settings.IsBuiltInErrorPageEnabled = false;
            settings.AreBrowserAcceleratorKeysEnabled = false;
            core.NavigationStarting += (s, e) => { e.Cancel = e.Uri != uri; };
            core.FrameNavigationStarting += (s, e) => { e.Cancel = true; };
            core.NewWindowRequested += (s, e) => { e.Handled = true; };
            core.LaunchingExternalUriScheme += (s, e) => { e.Cancel = true; };
            core.DownloadStarting += (s, e) => { e.Cancel = true; };
            core.PermissionRequested += (s, e) => { e.State = CoreWebView2PermissionState.Deny; };
            core.AddWebResourceRequestedFilter("*", CoreWebView2WebResourceContext.All);
            core.WebResourceRequested += (s, e) => {
                FloatieWebArchive.Part part;
                if (e.Request.Method == "GET" && archive.Parts.TryGetValue(e.Request.Uri, out part))
                    e.Response = environment.CreateWebResourceResponse(new MemoryStream(part.Bytes, false), 200, "OK",
                        "Content-Type: " + part.Type + "\r\nCache-Control: no-store\r\nX-Content-Type-Options: nosniff\r\n" +
                        "Content-Security-Policy: default-src 'none'; img-src 'self'; font-src 'self'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'");
                else e.Response = environment.CreateWebResourceResponse(null, 403, "Blocked", "");
            };
            core.ContextMenuRequested += (s, e) => {
                for (int i = e.MenuItems.Count - 1; i >= 0; --i)
                {
                    string name = e.MenuItems[i].Name;
                    if (name != "copy" && name != "copyImage" && name != "selectAll") e.MenuItems.RemoveAt(i);
                }
            };
            core.NavigationCompleted += async (s, e) => {
                if (closed) return;
                if (!e.IsSuccess && e.WebErrorStatus == CoreWebView2WebErrorStatus.OperationCanceled) return;
                if (e.IsSuccess)
                {
                    try
                    {
                        string result = await core.ExecuteScriptAsync(archive.IsCanvas ? FloatieCanvas.SelectionScript :
                            FloatieOfficeFonts.Prepare(archive) + themeScript);
                        if (closed) return;
                        if (result == "true")
                        {
                            if (modeChanged != null) modeChanged(archive.IsCanvas);
                            Browser.Visibility = Visibility.Visible;
                            Browser.Focus();
                            return;
                        }
                    }
                    catch (Exception) { if (closed) return; }
                }
                if (archive.IsCanvas)
                {
                    try
                    {
                        archive = ReadExport();
                        if (closed) return;
                        uri = archive.Page.AbsoluteUri;
                        settings.IsScriptEnabled = false;
                        core.Navigate(uri);
                        return;
                    }
                    catch (Exception) { if (closed) return; }
                }
                ShowFallback();
            };
            core.ProcessFailed += (s, e) => ShowFallback();
            Browser.Visibility = Visibility.Hidden;
            core.Navigate(uri);
        }
        catch (Exception) { ShowFallback(); }
        finally { if (closed) DeleteArchive(); }
    }

    private FloatieWebArchive ReadExport()
    {
        try
        {
            publish(path);
            return closed ? null : new FloatieWebArchive(path);
        }
        finally { DeleteArchive(); }
    }

    private void ShowFallback()
    {
        Dispatcher.BeginInvoke(new Action(delegate { if (!closed) showText(); }));
    }

    private void DeleteArchive()
    {
        try { File.Delete(path); } catch (IOException) { } catch (UnauthorizedAccessException) { }
    }

    public void Dispose()
    {
        if (closed) return;
        closed = true;
        Loaded -= Open;
        try { Browser.Dispose(); } finally { DeleteArchive(); }
    }
}
