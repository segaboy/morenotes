using System.IO;

internal static class MenuPayload
{
    // Before 0.2.12 the Office registration pointed into this MSI-owned directory.
    internal static bool InUse(string executable)
    {
        if (string.IsNullOrEmpty(executable)) return false;
        string directory = Path.GetDirectoryName(executable);
        if (!Directory.Exists(directory)) return false;
        foreach (string file in Directory.GetFiles(directory, "MoreTabs.PageMenu.*.dll"))
        {
            try { using (File.Open(file, FileMode.Open, FileAccess.Read, FileShare.None)) { } }
            catch (IOException e)
            {
                int code = e.HResult & 0xffff;
                if (code == 32 || code == 33) return true;
                throw;
            }
        }
        return false;
    }
}
