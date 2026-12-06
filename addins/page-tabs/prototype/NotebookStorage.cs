using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Microsoft.Win32;

internal static class NotebookStorage
{
    private const string History = @"Software\MoreNotes\MoreTabs\LocalNotebooks";

    internal static string[] KnownLocal(IEnumerable<string> open)
    {
        try
        {
            using (var key = Registry.CurrentUser.CreateSubKey(History))
            {
                if (key == null) return new string[0];
                foreach (string path in open.Where(p => !NotebookDiscovery.Cloud(p) && p.Length != 0))
                    if (key.GetValue(path) == null) key.SetValue(path, 1);
                return key.GetValueNames();
            }
        }
        catch (Exception ex)
        {
            if (!(ex is IOException || ex is UnauthorizedAccessException || ex is System.Security.SecurityException)) throw;
            return new string[0];
        }
    }

    internal static string RecycleBin(string path)
    {
        if (NotebookDiscovery.Cloud(path)) return "OneDrive Recycle Bin";
        if (String.IsNullOrEmpty(path) || path.StartsWith(@"\\", StringComparison.Ordinal)) return null;
        return new DriveInfo(Path.GetPathRoot(path)).DriveType == DriveType.Fixed ? "Windows Recycle Bin" : null;
    }

    internal static DateTime ValidateLocal(string path)
    {
        if (String.IsNullOrWhiteSpace(path) || !Path.IsPathRooted(path) ||
            !String.Equals(Path.GetFullPath(path), path, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("The notebook folder could not be verified.");
        var root = new DirectoryInfo(path);
        if (root.Parent == null || !NotebookDiscovery.HasContents(path) ||
            new[] { Environment.SpecialFolder.UserProfile, Environment.SpecialFolder.MyDocuments, Environment.SpecialFolder.DesktopDirectory,
                Environment.SpecialFolder.Windows, Environment.SpecialFolder.ProgramFiles, Environment.SpecialFolder.LocalApplicationData }
                .Any(f => String.Equals(path, Environment.GetFolderPath(f), StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException("Select a notebook folder that contains its own OneNote table of contents.");
        for (var p = root; p != null; p = p.Parent)
            if ((p.Attributes & FileAttributes.ReparsePoint) != 0)
                throw new InvalidOperationException("Open the notebook at its original folder to delete it.");
        return root.CreationTimeUtc;
    }

    internal static void DeleteLocal(string path, DateTime identity, bool permanent)
    {
        if (ValidateLocal(path) != identity) throw new InvalidOperationException("The notebook folder was replaced.");
        if (permanent) Directory.Delete(path, true);
        else
        {
            if (RecycleBin(path) != "Windows Recycle Bin") throw new InvalidOperationException("This drive has no supported Windows Recycle Bin.");
            var op = (IFileOperation)new FileOperation();
            IShellItem item = null;
            try
            {
                var iid = typeof(IShellItem).GUID;
                SHCreateItemFromParsingName(path, IntPtr.Zero, ref iid, out item);
                // Require recycling. Keep the Shell's warning if storage cannot recycle an item.
                op.SetOperationFlags(0x00080000 | 0x4000 | 0x0010); // FOFX_RECYCLEONDELETE, WANTNUKEWARNING, NOCONFIRMATION
                op.DeleteItem(item, IntPtr.Zero);
                op.PerformOperations();
                bool aborted;
                op.GetAnyOperationsAborted(out aborted);
                if (aborted) throw new OperationCanceledException();
                if (Directory.Exists(path)) throw new IOException("Windows could not recycle this notebook folder.");
            }
            finally
            {
                if (item != null) Marshal.FinalReleaseComObject(item);
                Marshal.FinalReleaseComObject(op);
            }
        }
    }

    [ComImport, Guid("3AD05575-8857-4850-9277-11B85BDB8E09")]
    private class FileOperation { }
    [ComImport, Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellItem { }
    [ComImport, Guid("947AAB5F-0A5C-4C13-B4D6-4BF7836FC9F8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IFileOperation
    {
        void Advise(IntPtr sink, out uint cookie);
        void Unadvise(uint cookie);
        void SetOperationFlags(uint flags);
        void SetProgressMessage([MarshalAs(UnmanagedType.LPWStr)] string text);
        void SetProgressDialog(IntPtr dialog);
        void SetProperties(IntPtr properties);
        void SetOwnerWindow(IntPtr window);
        void ApplyPropertiesToItem(IntPtr item);
        void ApplyPropertiesToItems(IntPtr items);
        void RenameItem(IntPtr item, IntPtr name, IntPtr sink);
        void RenameItems(IntPtr items, IntPtr name);
        void MoveItem(IntPtr item, IntPtr dest, IntPtr name, IntPtr sink);
        void MoveItems(IntPtr items, IntPtr dest);
        void CopyItem(IntPtr item, IntPtr dest, IntPtr name, IntPtr sink);
        void CopyItems(IntPtr items, IntPtr dest);
        void DeleteItem(IShellItem item, IntPtr sink);
        void DeleteItems(IntPtr items);
        void NewItem(IntPtr dest, uint attrs, IntPtr name, IntPtr template, IntPtr sink);
        void PerformOperations();
        void GetAnyOperationsAborted([MarshalAs(UnmanagedType.Bool)] out bool aborted);
    }
    [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    private static extern void SHCreateItemFromParsingName(string path, IntPtr context, ref Guid iid,
        out IShellItem item);
}
