using System;
using System.Drawing;
using System.IO;
using System.Security;
using Microsoft.Win32;

// A navigation color measured in one Office theme is only valid for that theme.
internal struct OfficeThemePreference
{
    private readonly int? officeTheme, appsUseLightTheme;

    internal OfficeThemePreference(int? officeTheme, int? appsUseLightTheme)
    {
        this.officeTheme = officeTheme;
        this.appsUseLightTheme = UsesWindowsTheme(officeTheme) ? appsUseLightTheme : null;
    }

    private static bool UsesWindowsTheme(int? theme)
    {
        switch (theme)
        {
            case 0: case 3: case 4: case 5: case 7: return false;
            default: return true;
        }
    }

    internal static OfficeThemePreference Read()
    {
        const string office = @"HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\Common";
        const string windows = @"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize";
        var theme = ReadSetting(office, "UI Theme");
        return new OfficeThemePreference(theme, UsesWindowsTheme(theme) ? ReadSetting(windows, "AppsUseLightTheme") : null);
    }

    private static int? ReadSetting(string key, string name)
    {
        try { return Registry.GetValue(key, name, null) as int?; }
        catch (SecurityException) { return null; }
        catch (UnauthorizedAccessException) { return null; }
        catch (IOException) { return null; }
    }

    internal bool SameAs(OfficeThemePreference other)
    {
        return officeTheme == other.officeTheme && appsUseLightTheme == other.appsUseLightTheme;
    }

    internal Color FallbackSurface
    {
        get
        {
            switch (officeTheme)
            {
                case 3: return Color.FromArgb(62, 62, 62); // Dark Gray
                case 4: return Color.FromArgb(26, 25, 25); // Black
                case 0: case 5: case 7: return Color.FromArgb(244, 244, 244); // White or Colorful
                default:
                    if (appsUseLightTheme == 0) return Color.FromArgb(26, 25, 25);
                    if (appsUseLightTheme == 1) return Color.FromArgb(244, 244, 244);
                    return SystemColors.Control;
            }
        }
    }
}
