using System;
using System.IO;
using System.Text.RegularExpressions;
using Microsoft.Win32;

internal static class Lifecycle
{
    // Office loads a build-addressed copy. MSI can replace its own payload while Office is open.
    private static bool IsMenuFile(string path)
    {
        return Regex.IsMatch(Path.GetFileName(path), @"^MoreTabs\.PageMenu\.[0-9a-fA-F]{32}\.dll$");
    }

    private static void PrepareMenu(string source, string destination)
    {
        if (!IsMenuFile(source) || Path.GetFileName(source) != Path.GetFileName(destination))
            throw new InvalidDataException("Unexpected page menu filename.");
        Directory.CreateDirectory(Path.GetDirectoryName(destination));
        if (File.Exists(destination))
        {
            // The CLR may already have this assembly mapped. Read sharing is sufficient.
            using (var hash = System.Security.Cryptography.SHA256.Create())
            using (var installed = File.OpenRead(source))
            using (var cached = File.OpenRead(destination))
                if (Convert.ToBase64String(hash.ComputeHash(installed)) == Convert.ToBase64String(hash.ComputeHash(cached))) return;
        }
        string temp = destination + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.Copy(source, temp);
            if (File.Exists(destination)) File.Replace(temp, destination, null);
            else File.Move(temp, destination);
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }

    private static void PruneMenus(string current, bool uninstall)
    {
        if (!IsMenuFile(current)) return;
        string root = Path.GetDirectoryName(Path.GetDirectoryName(current));
        if (!Directory.Exists(root)) return;
        foreach (string directory in Directory.GetDirectories(root))
        {
            if (!Regex.IsMatch(Path.GetFileName(directory), "^[0-9a-f]{64}$") ||
                (File.GetAttributes(directory) & FileAttributes.ReparsePoint) != 0) continue;
            foreach (string path in Directory.GetFiles(directory, "MoreTabs.PageMenu.*.dll"))
            {
                if (!IsMenuFile(path) || (!uninstall && String.Equals(path, current, StringComparison.OrdinalIgnoreCase))) continue;
                try { File.Delete(path); }
                catch (IOException) { } // An older Office session still owns it. Retry at the next setup.
                catch (UnauthorizedAccessException) { }
            }
            if (Directory.GetFileSystemEntries(directory).Length == 0) Directory.Delete(directory);
        }
        if (Directory.GetFileSystemEntries(root).Length == 0) Directory.Delete(root);
    }

    private static int Main(string[] args)
    {
        try
        {
            if (args.Length == 3 && args[0] == "prepare-menu") { PrepareMenu(args[1], args[2]); return 0; }
            if (args.Length == 2 && (args[0] == "prune-menus" || args[0] == "remove-menus"))
            { PruneMenus(args[1], args[0] == "remove-menus"); return 0; }
            if (args.Length != 1 || (args[0] != "MoreTabs" && args[0] != "MoreNotes.Tray")) return 2;
            if (args[0] == "MoreTabs")
            {
                using (var key = Registry.CurrentUser.OpenSubKey(@"Software\MoreNotes\Modules\MoreTabs"))
                {
                    string exe = key == null ? null : key.GetValue("Executable") as string;
                    if (MenuPayload.InUse(exe)) return 1;
                }
            }
            return ModuleControl.Stop(args[0]) ? 0 : 1;
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
        return 1;
    }
}

