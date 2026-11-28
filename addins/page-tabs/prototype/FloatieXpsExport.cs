using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;

// OneNote requires a new pathname for Publish. WPF can load fonts and images
// lazily, so keep the private export until its viewer releases the document.
internal sealed class FloatieXpsExport : IDisposable
{
    private readonly string path;
    internal FloatieFixedDocument Page { get; private set; }

    private FloatieXpsExport()
    {
        path = Path.Combine(Path.GetTempPath(), "MoreTabs-preview-" + Guid.NewGuid().ToString("N") + ".xps");
    }

    internal static FloatieXpsExport Open(Action<string> publish, Color paper, Color ink)
    {
        if (publish == null) return null;
        var export = new FloatieXpsExport();
        try
        {
            publish(export.path);
            if (File.Exists(export.path)) export.Page = FloatieFixedDocument.TryOpen(export.path, paper, ink);
            return export.Page == null ? null : export;
        }
        catch (COMException) { return null; }
        catch (UnauthorizedAccessException) { return null; }
        catch (IOException) { return null; }
        finally { if (export.Page == null) export.Dispose(); }
    }

    public void Dispose()
    {
        try
        {
            if (Page != null) { Page.Dispose(); Page = null; }
        }
        finally
        {
            try { File.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }
}
