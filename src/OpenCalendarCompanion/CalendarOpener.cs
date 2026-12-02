using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;

namespace OpenCalendarCompanion;

internal enum CalendarHandler { Classic, PackagedApp, DesktopApp, Unsupported }

internal static class CalendarOpener
{
    const string MailtoUserChoice = @"Software\Microsoft\Windows\Shell\Associations\UrlAssociations\mailto\UserChoice";

    internal static CalendarHandler Classify(string? progId, string? appUserModelId)
    {
        if (progId?.StartsWith("Outlook.URL.mailto.", StringComparison.OrdinalIgnoreCase) == true)
            return CalendarHandler.Classic;
        if (appUserModelId != null) return CalendarHandler.PackagedApp;
        return progId != null ? CalendarHandler.DesktopApp : CalendarHandler.Unsupported;
    }

    public static void OpenDefault(string subject, string start, string end, bool isAllDay)
    {
        using var choice = Registry.CurrentUser.OpenSubKey(MailtoUserChoice);
        var progId = choice?.GetValue("ProgId") as string;
        if (progId == null)
        {
            using var association = Registry.ClassesRoot.OpenSubKey("mailto");
            if (association != null) progId = "mailto";
        }
        using var application = progId == null ? null : Registry.ClassesRoot.OpenSubKey($@"{progId}\Application");
        var appId = application?.GetValue("AppUserModelID") as string;
        switch (Classify(progId, appId))
        {
            case CalendarHandler.Classic:
                OutlookClassic.Open(subject, start, end, isAllDay);
                break;
            case CalendarHandler.PackagedApp:
                OpenPackagedApp(appId!);
                break;
            case CalendarHandler.DesktopApp:
                Process.Start(new ProcessStartInfo(GetAssociatedExecutable()) { UseShellExecute = true });
                break;
            default:
                throw new InvalidOperationException("Windows has no default app for MAILTO links. Choose one in Windows Settings or use Outlook on the web.");
        }
    }

    public static void OpenWeb(string? webLink)
    {
        if (!Uri.TryCreate(webLink, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttps ||
            uri.Host is not ("outlook.office.com" or "outlook.office365.com" or "outlook.live.com" or "outlook.cloud.microsoft"))
            throw new InvalidOperationException("This event has no valid Outlook on the web link.");
        Process.Start(new ProcessStartInfo(uri.AbsoluteUri) { UseShellExecute = true });
    }

    static void OpenPackagedApp(string appId) =>
        Process.Start(new ProcessStartInfo($@"shell:AppsFolder\{appId}") { UseShellExecute = true });

    static string GetAssociatedExecutable()
    {
        uint length = 0;
        AssocQueryString(1, 2, "mailto", null, null, ref length);
        if (length == 0) throw new InvalidOperationException("The default MAILTO app has no launchable executable.");
        var executable = new StringBuilder((int)length);
        var result = AssocQueryString(1, 2, "mailto", null, executable, ref length);
        if (result != 0 || executable.Length == 0)
            throw new InvalidOperationException("Windows could not resolve the default MAILTO app executable.");
        return executable.ToString();
    }

    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
    static extern int AssocQueryString(int flags, int str, string assoc, string? extra, StringBuilder? output, ref uint length);
}
