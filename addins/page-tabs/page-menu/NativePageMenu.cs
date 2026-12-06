using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Extensibility;
using Microsoft.Office.Core;
using One = Microsoft.Office.Interop.OneNote;

[ComVisible(true), Guid("D5F22F4C-A003-42DF-BCE8-071CD95EBE7D"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IPageMenuActions
{
    [DispId(1)] void OpenInNewTab([MarshalAs(UnmanagedType.IDispatch)] object control);
    [DispId(2)] void RibbonLoaded(IRibbonUI ribbon);
    [DispId(3)] void OpenCurrentInNewTab([MarshalAs(UnmanagedType.IDispatch)] object control);
    [DispId(4)] void PinTab([MarshalAs(UnmanagedType.IDispatch)] object control);
    [DispId(5)] void PinCurrentTab([MarshalAs(UnmanagedType.IDispatch)] object control);
    [DispId(6)] void MoreTabsRibbonLoaded(IRibbonUI ribbon);
}

[ComVisible(true), Guid(PageMenuBuild.ClassId), ProgId(PageMenuCommand.ProgId),
 ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IPageMenuActions))]
public sealed class NativePageMenu : IDTExtensibility2, IRibbonExtensibility, IPageMenuActions
{
    private EventWaitHandle ribbonLoaded;
    private static int showingNotice;
    private readonly Func<IntPtr> foregroundEditor;
    private readonly Action<string> unavailable;
    public NativePageMenu() : this(PageMenuCommand.ForegroundEditor, ShowUnavailable) { }
    internal NativePageMenu(Func<IntPtr> foregroundEditor, Action<string> unavailable)
    {
        this.foregroundEditor = foregroundEditor;
        this.unavailable = unavailable;
    }
    public static string RibbonSignal { get { return @"Local\MoreTabs.Ribbon." + PageMenuBuild.ClassId; } }
    public string GetCustomUI(string ribbonId)
    {
        return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='MoreTabsRibbonLoaded'>
  <contextMenus>
    <contextMenu idMso='ContextMenuPage'>
      <menu id='MoreTabsPageMenu' label='MoreTabs' insertBeforeMso='RenamePageOneNote'>
        <button id='MoreTabsOpenPage' label='Open in new tab' onAction='OpenInNewTab'/>
        <button id='MoreTabsPinPage' label='Pin tab' onAction='PinTab'/>
      </menu>
    </contextMenu>
    <contextMenu idMso='ContextMenuPageArea'>
      <menu id='MoreTabsPageAreaMenu' label='MoreTabs'>
        <button id='MoreTabsOpenCurrent' label='Open in new tab' onAction='OpenCurrentInNewTab'/>
        <button id='MoreTabsPinCurrent' label='Pin tab' onAction='PinCurrentTab'/>
      </menu>
    </contextMenu>
    <contextMenu idMso='ContextMenuText'>
      <menu id='MoreTabsPageTextMenu' label='MoreTabs' insertBeforeMso='Cut'>
        <button id='MoreTabsOpenPageText' label='Open in new tab' onAction='OpenCurrentInNewTab'/>
        <button id='MoreTabsPinPageText' label='Pin tab' onAction='PinCurrentTab'/>
      </menu>
    </contextMenu>
  </contextMenus>
</customUI>";
    }
    public void RibbonLoaded(IRibbonUI ribbon) { MoreTabsRibbonLoaded(ribbon); }
    public void MoreTabsRibbonLoaded(IRibbonUI ribbon)
    {
        OfficeReference.Release(ribbon);
        if (ribbonLoaded == null)
        {
            try { ribbonLoaded = new EventWaitHandle(true, EventResetMode.ManualReset, RibbonSignal); }
            catch (UnauthorizedAccessException) { } // Status reporting is optional.
        }
    }
    public void OnConnection(object application, ext_ConnectMode mode, object addIn, ref Array custom)
    {
        // Office hands the surrogate two automation proxies. The menu only posts
        // commands to MoreTabs and has no use for a long-lived OneNote reference.
        OfficeReference.Release(addIn);
        OfficeReference.Release(application);
    }
    public void OnDisconnection(ext_DisconnectMode mode, ref Array custom)
    {
        if (ribbonLoaded != null) { ribbonLoaded.Dispose(); ribbonLoaded = null; }
    }
    public void OnAddInsUpdate(ref Array custom) { }
    public void OnStartupComplete(ref Array custom) { }
    public void OnBeginShutdown(ref Array custom) { }

    public void OpenInNewTab(object control) { RequestTab(control, pageList: true, pin: false); }
    public void OpenCurrentInNewTab(object control) { RequestTab(control, pageList: false, pin: false); }
    public void PinTab(object control) { RequestTab(control, pageList: true, pin: true); }
    public void PinCurrentTab(object control) { RequestTab(control, pageList: false, pin: true); }

    private void RequestTab(object control, bool pageList, bool pin)
    {
        var editor = IntPtr.Zero;
        bool background = false, recognized = false;
        object context = null;
        try
        {
            var ribbon = control as IRibbonControl;
            if (ribbon == null) return;
            string id = ribbon.Id;
            string command = pin ? "MoreTabsPin" : "MoreTabsOpen";
            background = !pageList && id == command + "Current";
            if (!background && id != command + (pageList ? "Page" : "PageText")) return;
            recognized = true;
            context = ribbon.Context;
            var window = context as One.Window;
            if (window != null)
            {
                var handle = new IntPtr(unchecked((long)window.WindowHandle));
                if (handle != IntPtr.Zero) editor = handle;
            }
        }
        catch (COMException) { } // The native popup's owning frame also identifies the editor.
        catch (NotImplementedException) { }
        catch (InvalidCastException) { }
        finally
        {
            OfficeReference.Release(context);
            OfficeReference.Release(control);
        }
        if (!recognized) return;
        if (editor == IntPtr.Zero) editor = foregroundEditor();
        string reason = PageMenuCommand.TryRequest(editor, pageList, pin, background);
        if (reason != null) unavailable(reason);
    }

    private static void ShowUnavailable(string reason)
    {
        if (Interlocked.CompareExchange(ref showingNotice, 1, 0) == 0)
        {
            // Return to Office immediately so startup and strip attachment can continue.
            var thread = new Thread(delegate() {
                try { MessageBox.Show(reason, "MoreTabs"); }
                finally { Interlocked.Exchange(ref showingNotice, 0); }
            });
            thread.IsBackground = true;
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
        }
    }
}
