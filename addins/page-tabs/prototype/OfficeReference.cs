using System.Runtime.InteropServices;

internal static class OfficeReference
{
    // Balance one COM interface received by this process. Other owners can hold
    // the same RCW, so never drain its count with FinalReleaseComObject.
    internal static void Release(object value)
    {
        if (value != null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
    }
}
