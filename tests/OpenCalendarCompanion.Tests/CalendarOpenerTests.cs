using OpenCalendarCompanion;
using Xunit;

namespace OpenCalendarCompanion.Tests;

public class CalendarOpenerTests
{
    [Theory]
    [InlineData("Outlook.URL.mailto.15", null, "Classic")]
    [InlineData("Outlook.File.ics.15", null, "DesktopApp")]
    [InlineData("AppXsomething", "Microsoft.OutlookForWindows_8wekyb3d8bbwe!Microsoft.OutlookforWindows", "PackagedApp")]
    [InlineData("AppXsomething", "Other.Calendar_123!App", "PackagedApp")]
    [InlineData("OtherMail.URL.mailto", null, "DesktopApp")]
    [InlineData(null, null, "Unsupported")]
    public void DetectsWindowsCalendarHandler(string? progId, string? appId, string expected) =>
        Assert.Equal(expected, CalendarOpener.Classify(progId, appId).ToString());

    [Theory]
    [InlineData(null)]
    [InlineData("https://example.com/calendar/item/123")]
    [InlineData("http://outlook.office.com/calendar/item/123")]
    public void RejectsInvalidWebLinks(string? url) =>
        Assert.Throws<InvalidOperationException>(() => CalendarOpener.OpenWeb(url));
}
