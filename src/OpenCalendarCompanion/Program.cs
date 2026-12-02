using System.Reflection;
using System.Runtime.InteropServices;
using System.ComponentModel;
using Companion;

namespace OpenCalendarCompanion;

static class Program
{
    [STAThread]
    static void Main()
    {
        var app = new AppInfo("OpenCalendarCompanion", "Open Calendar Companion", "Open calendar",
            "https://outlook.office.com/calendar/view/day", Keys.C, Assembly.GetExecutingAssembly());
        CompanionApp.Run(app, (popup, tokens) =>
        {
            var source = new OutlookRestSource(tokens);
            popup.AppMessage = async (type, m) =>
            {
                switch (type)
                {
                    case "load":
                        var id = m.GetProperty("id").GetInt32();
                        try
                        {
                            var data = await source.GetAsync(DateTime.Parse(PopupForm.Str(m, "start")), DateTime.Parse(PopupForm.Str(m, "end")));
                            popup.Post(new { type = "data", id, data.Events, data.Categories });
                        }
                        catch (Exception ex)
                        {
                            popup.Post(new { type = "error", id, message = ex.Message });
                        }
                        break;
                    case "openEvent":
                        try
                        {
                            switch (PopupForm.Str(m, "opener"))
                            {
                                case "web": CalendarOpener.OpenWeb(PopupForm.Str(m, "webLink")); break;
                                case "default":
                                    CalendarOpener.OpenDefault(PopupForm.Str(m, "subject"), PopupForm.Str(m, "start"),
                                        PopupForm.Str(m, "end"), m.GetProperty("isAllDay").GetBoolean());
                                    break;
                                default: throw new ArgumentException("Choose a calendar app in Settings before opening an event.");
                            }
                        }
                        catch (Exception ex) when (ex is COMException or InvalidOperationException or ArgumentException or FormatException or Win32Exception)
                        {
                            MessageBox.Show(ex.Message, "Open Calendar Companion", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                        break;
                    case "newEvent":
                        try { OutlookClassic.NewEvent(); }
                        catch (Exception ex) when (ex is COMException or InvalidOperationException or Win32Exception)
                        {
                            MessageBox.Show(ex.Message, "Open Calendar Companion", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                        break;
                }
            };
        });
    }
}
