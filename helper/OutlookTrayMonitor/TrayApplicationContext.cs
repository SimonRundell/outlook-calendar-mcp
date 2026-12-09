using System.Diagnostics;
using System.Drawing.Drawing2D;
using System.Text.Json;
using Microsoft.Toolkit.Uwp.Notifications;

namespace OutlookTrayMonitor;

/// <summary>
/// Hosts the tray icon for the lifetime of the app (no main window). Polls
/// whether Outlook desktop is running and warns via a toast only on the
/// running-to-not-running transition, not on every poll, to avoid spamming
/// notifications while Outlook stays closed.
/// </summary>
internal sealed class TrayApplicationContext : ApplicationContext
{
    private const int MinPollSeconds = 30;
    private const int MaxPollSeconds = 600;
    private const int DefaultPollSeconds = 60;
    private static readonly int[] IntervalPresetsSeconds = { 30, 60, 120, 300, 600 };

    private static readonly string ConfigPath = Path.Combine(AppContext.BaseDirectory, "monitor.config.json");

    private readonly NotifyIcon _trayIcon;
    private readonly System.Windows.Forms.Timer _pollTimer;
    private readonly ToolStripMenuItem _statusItem;
    private readonly ToolStripMenuItem _launchOutlookItem;
    private readonly Dictionary<int, ToolStripMenuItem> _intervalItems = new();

    // Built once and reused for the app's lifetime - regenerating an Icon from
    // a GDI bitmap handle on every poll (instead of swapping between these
    // three) would leak an unmanaged HICON per poll, since Icon.FromHandle
    // doesn't own/free the handle it wraps.
    private readonly Icon _runningIcon;
    private readonly Icon _notRunningIcon;
    private readonly Icon _uncheckedIcon;

    private bool? _lastKnownRunning;
    private int _pollSeconds;

    public TrayApplicationContext()
    {
        _runningIcon = BuildStatusIcon(Color.ForestGreen);
        _notRunningIcon = BuildStatusIcon(Color.Firebrick);
        _uncheckedIcon = BuildStatusIcon(Color.Gray);

        _pollSeconds = LoadPollSeconds();

        var menu = new ContextMenuStrip();

        _statusItem = new ToolStripMenuItem("Checking...") { Enabled = false };
        menu.Items.Add(_statusItem);
        menu.Items.Add(new ToolStripSeparator());

        _launchOutlookItem = new ToolStripMenuItem("Launch Outlook", null, (_, _) => LaunchOutlook());
        menu.Items.Add(_launchOutlookItem);
        menu.Items.Add(new ToolStripMenuItem("Check now", null, (_, _) => CheckOutlookStatus()));

        var intervalMenu = new ToolStripMenuItem("Check interval");
        foreach (var seconds in IntervalPresetsSeconds)
        {
            var label = seconds < 60 ? $"{seconds} seconds" : $"{seconds / 60} minute{(seconds / 60 == 1 ? "" : "s")}";
            var item = new ToolStripMenuItem(label, null, (_, _) => SetPollInterval(seconds));
            _intervalItems[seconds] = item;
            intervalMenu.DropDownItems.Add(item);
        }
        menu.Items.Add(intervalMenu);

        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add(new ToolStripMenuItem("Exit", null, (_, _) => ExitApp()));

        _trayIcon = new NotifyIcon
        {
            Icon = _uncheckedIcon,
            Text = "Outlook Tray Monitor - checking...",
            ContextMenuStrip = menu,
            Visible = true,
        };
        _trayIcon.DoubleClick += (_, _) => CheckOutlookStatus();

        UpdateIntervalCheckmarks();

        _pollTimer = new System.Windows.Forms.Timer { Interval = _pollSeconds * 1000 };
        _pollTimer.Tick += (_, _) => CheckOutlookStatus();
        _pollTimer.Start();

        CheckOutlookStatus();
    }

    private void CheckOutlookStatus()
    {
        var running = Process.GetProcessesByName("OUTLOOK").Length > 0;
        var checkedAt = DateTime.Now.ToString("HH:mm:ss");

        _statusItem.Text = $"Outlook: {(running ? "Running" : "Not running")} (checked {checkedAt})";
        _trayIcon.Text = Truncate($"Outlook: {(running ? "Running" : "Not running")} (checked {checkedAt})", 127);
        _trayIcon.Icon = running ? _runningIcon : _notRunningIcon;
        _launchOutlookItem.Enabled = !running;

        if (_lastKnownRunning == true && !running)
        {
            new ToastContentBuilder()
                .AddText("Outlook Tray Monitor")
                .AddText("Outlook desktop has closed. The calendar MCP tool won't be able to read your calendar until it's running again.")
                .Show();
        }

        _lastKnownRunning = running;
    }

    private static string Truncate(string s, int max) => s.Length <= max ? s : s[..max];

    private void LaunchOutlook()
    {
        try
        {
            Process.Start(new ProcessStartInfo("outlook.exe") { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Couldn't start Outlook: {ex.Message}", "Outlook Tray Monitor",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void SetPollInterval(int seconds)
    {
        _pollSeconds = Math.Clamp(seconds, MinPollSeconds, MaxPollSeconds);
        _pollTimer.Interval = _pollSeconds * 1000;
        SavePollSeconds(_pollSeconds);
        UpdateIntervalCheckmarks();
    }

    private void UpdateIntervalCheckmarks()
    {
        foreach (var (seconds, item) in _intervalItems)
            item.Checked = seconds == _pollSeconds;
    }

    private static int LoadPollSeconds()
    {
        try
        {
            var json = File.ReadAllText(ConfigPath);
            var doc = JsonSerializer.Deserialize<JsonElement>(json);
            if (doc.TryGetProperty("pollSeconds", out var prop) && prop.TryGetInt32(out var value))
                return Math.Clamp(value, MinPollSeconds, MaxPollSeconds);
        }
        catch
        {
            // Missing/invalid config on first run - fall back to the default.
        }
        return DefaultPollSeconds;
    }

    private static void SavePollSeconds(int seconds)
    {
        try
        {
            File.WriteAllText(ConfigPath, JsonSerializer.Serialize(new { pollSeconds = seconds }));
        }
        catch
        {
            // Non-fatal - the chosen interval just won't persist across restarts.
        }
    }

    private static Icon BuildStatusIcon(Color color)
    {
        using var bitmap = new Bitmap(32, 32);
        using (var g = Graphics.FromImage(bitmap))
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Color.Transparent);
            using var brush = new SolidBrush(color);
            g.FillEllipse(brush, 2, 2, 28, 28);
            using var pen = new Pen(Color.White, 2);
            g.DrawEllipse(pen, 2, 2, 28, 28);
        }

        var hIcon = bitmap.GetHicon();
        try
        {
            // Icon(Icon, Size) clones into a managed copy that owns its own handle,
            // so the original HICON can be safely destroyed right after.
            using var temp = Icon.FromHandle(hIcon);
            return new Icon(temp, temp.Size);
        }
        finally
        {
            NativeMethods.DestroyIcon(hIcon);
        }
    }

    private void ExitApp()
    {
        _pollTimer.Stop();
        _trayIcon.Visible = false;
        _trayIcon.Dispose();
        _runningIcon.Dispose();
        _notRunningIcon.Dispose();
        _uncheckedIcon.Dispose();
        Application.Exit();
    }
}

internal static class NativeMethods
{
    [System.Runtime.InteropServices.DllImport("user32.dll")]
    public static extern bool DestroyIcon(IntPtr handle);
}
