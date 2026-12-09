using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.Text.Json;
using System.Windows.Forms;

// Reads calendar items from the signed-in Outlook desktop profile's default
// calendar via late-bound COM automation, and prints them as a JSON array.
//
// Talks directly to the running Outlook.Application instance, so it only ever
// sees what the current Windows user is already signed into - no network
// call, no OAuth, no Exchange sharing-policy limits.
//
// Deliberately does not auto-launch Outlook if it isn't already running:
// CreateInstance on the ProgID would silently start it, which is slow and
// surprising on a background MCP call. Instead this warns via a tray balloon
// and aborts, so the user notices and starts Outlook themselves.

if (args.Length < 4 || args[0] != "--start" || args[2] != "--end")
{
    Console.Error.WriteLine("Usage: OutlookCalendarHelper --start <isoDate> --end <isoDate>");
    return 1;
}

if (Process.GetProcessesByName("OUTLOOK").Length == 0)
{
    ShowTrayWarning(
        "Outlook Calendar MCP",
        "Outlook desktop isn't running, so the calendar can't be read. Start Outlook and try again."
    );
    Console.Error.WriteLine("Outlook desktop is not running. Start Outlook and retry.");
    return 1;
}

try
{
    var start = DateTime.Parse(args[1], CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind);
    var end = DateTime.Parse(args[3], CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind);

    var outlookType = Type.GetTypeFromProgID("Outlook.Application")
        ?? throw new InvalidOperationException("Outlook is not installed or not registered as a COM server.");

    dynamic outlook = Activator.CreateInstance(outlookType)!;
    dynamic ns = outlook.GetNamespace("MAPI");
    const int olFolderCalendar = 9;
    dynamic calendar = ns.GetDefaultFolder(olFolderCalendar);

    dynamic items = calendar.Items;
    // Outlook's COM model requires Sort() before IncludeRecurrences is set -
    // reversing this order silently yields an empty (non-expanded) collection.
    items.Sort("[Start]");
    items.IncludeRecurrences = true;

    // Restrict() parses quoted date literals using the machine's current regional
    // (short date) format, not a fixed pattern - a hardcoded "MM/dd/yyyy" silently
    // misreads on a dd/MM locale (and vice versa), matching wildly wrong events.
    var culture = CultureInfo.CurrentCulture;
    var datePattern = culture.DateTimeFormat.ShortDatePattern + " HH:mm";
    var filterStr = $"[Start] >= '{start.ToString(datePattern, culture)}' AND [Start] <= '{end.ToString(datePattern, culture)}'";
    dynamic restricted = items.Restrict(filterStr);

    var results = new List<object>();
    foreach (dynamic item in restricted)
    {
        try
        {
            results.Add(new
            {
                id = (string)item.EntryID,
                title = (string)item.Subject,
                start = ((DateTime)item.Start).ToString("o"),
                end = ((DateTime)item.End).ToString("o"),
                allDay = (bool)item.AllDayEvent,
                location = (string?)item.Location,
                organizer = (string?)item.Organizer,
            });
        }
        catch
        {
            // Skip items that don't expose the expected properties (e.g. some non-appointment items).
        }
    }

    Console.WriteLine(JsonSerializer.Serialize(results));
    return 0;
}
catch (Exception ex)
{
    Console.Error.WriteLine(ex.Message);
    return 1;
}

/// <summary>
/// Shows an auto-dismissing balloon notification near the system tray and
/// blocks until it has had time to display. Runs on its own STA thread since
/// WinForms requires STA regardless of this console app's default apartment.
/// </summary>
static void ShowTrayWarning(string title, string message)
{
    var thread = new Thread(() =>
    {
        using var icon = new NotifyIcon
        {
            Icon = SystemIcons.Warning,
            Text = title,
            Visible = true,
        };
        icon.ShowBalloonTip(5000, title, message, ToolTipIcon.Warning);

        using var context = new ApplicationContext();
        using var closeTimer = new System.Windows.Forms.Timer { Interval = 5500 };
        closeTimer.Tick += (_, _) =>
        {
            closeTimer.Stop();
            context.ExitThread();
        };
        closeTimer.Start();
        Application.Run(context);
    });
    thread.SetApartmentState(ApartmentState.STA);
    thread.Start();
    thread.Join();
}
