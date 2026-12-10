# outlook-calendar-mcp

A small MCP server that gives an AI assistant read-only access to a Microsoft 365 / Outlook calendar, with no Azure app registration and no IT Services admin consent required.

## How it works

It talks directly to the **Outlook desktop app you're already signed into**, via COM automation (the same mechanism VBA macros or `New-Object -ComObject Outlook.Application` use). There's no network call, no OAuth token, and no Exchange sharing policy involved — Exeter College's org policy caps the "Publish a calendar" ICS feed to free/busy-only details, but that restriction only applies to the anonymous/external publish feature, not to your own normal Outlook access.

Because Node has no native COM support, the MCP server shells out to a small compiled C# helper (`helper/`) that does the actual COM call and prints JSON. This only works:

- On Windows (the machine running the MCP server).
- With Outlook desktop installed, signed into the account whose calendar you want, and **running**. The helper deliberately does not auto-launch Outlook if it's closed — it shows a Windows toast notification warning and aborts the fetch instead, so a background MCP call never silently starts Outlook behind your back. The toast uses `Microsoft.Toolkit.Uwp.Notifications` (`ToastContentBuilder`), which needs no Start Menu shortcut or app registration for an unpackaged exe since v7.0.

## 1. Build the helper

```
cd helper
dotnet build -c Release
```

This produces `helper/bin/Release/net8.0-windows10.0.19041.0/OutlookCalendarHelper.exe`, which `src/outlookService.js` calls directly. Rebuild after any change to `helper/Program.cs`.

## 2. Install Node dependencies

```
npm install
```

## 3. Configure (optional)

`.config.json` only controls cache behaviour:

```json
{
  "cacheTtlMinutes": 5
}
```

The server fetches a wide window (default: 7 days back, 180 days forward) from Outlook once per `cacheTtlMinutes`, then filters that cached set per tool call — so a burst of calls within the TTL doesn't repeatedly launch the helper/Outlook.

## 4. Register with Claude Code

```
claude mcp add outlook-calendar -- node "D:\OneDrive - Exeter College\Development\outlook-calendar-mcp\src\index.js"
```

(Adjust the path if you're running this from a different machine, e.g. at college — you'll need to run step 1 again there too, since the compiled helper isn't committed to git.)

## Remote access for claude.ai (browser)

Everything above uses **stdio**: Claude Code/Desktop spawn `src/index.js` as a local subprocess on your machine, which can reach your signed-in Outlook directly. claude.ai in a browser runs in Anthropic's cloud and has no access to your PC at all — it can only use a remote MCP server reachable over the public internet. There's no way around this being a two-part setup: the actual calendar read still has to happen on your machine (that's the entire point of the COM approach), so this exposes your local server through a tunnel instead of changing what it does.

**Architecture:** `claude.ai → internet → Cloudflare Tunnel → http://127.0.0.1:8787 (this machine) → OutlookCalendarHelper.exe → Outlook`

### 1. Start the HTTP server

```
npm run start:http
```

This is a second, separate entry point (`src/httpServer.js`) from the stdio one — run it alongside, not instead of, your normal Claude Code/Desktop setup if you use both. On first run it generates a random auth token and writes it to `.config.json` as `authToken`, printing it once to the console. **Copy it from there** — if you lose it, delete the `authToken` line from `.config.json` and restart; a new one will be generated.

This token is the real security boundary here (not the tunnel, not the URL) — anyone with the token can read your calendar, so treat it like a password. Don't commit it (`.config.json` is already gitignored) and don't paste it anywhere outside claude.ai's own connector settings.

### 2. Start a tunnel

Install `cloudflared` once (`winget install Cloudflare.cloudflared`), then:

```
cloudflared tunnel --url http://127.0.0.1:8787
```

This prints a random `https://<three-random-words>.trycloudflare.com` URL. It's a **quick tunnel** — free, no Cloudflare account needed, but the URL changes every time you restart `cloudflared`, and Cloudflare gives no uptime guarantee for these (fine for personal use; not for anything that needs to always be reachable). If you want a stable URL that survives restarts, that needs a Cloudflare account, your own domain, and a *named* tunnel instead — a bigger, separate setup not covered here.

### 3. Add the custom connector in claude.ai

In claude.ai → Settings → Connectors → Add custom connector:
- **URL**: `https://<your-tunnel-url>.trycloudflare.com/mcp`
- **Authentication**: static header — enter `Authorization` as the header name and `Bearer <your-token>` as the value (literally the word `Bearer`, a space, then the token).

### Keeping it running

For claude.ai to reach this at all, three things have to be running on your PC at the same time: Outlook desktop, `npm run start:http`, and `cloudflared tunnel`. If you restart `cloudflared`, the URL changes and you'll need to update the connector URL in claude.ai. This is intentionally not wired into the Windows Startup folder the way the tray monitor is — exposing a calendar-reading server to the internet is not something that should silently start itself on every login without you noticing.

## Optional: tray monitor

`helper/OutlookTrayMonitor/` is a separate, persistent app (not used by the MCP server itself) that sits in the system tray and watches whether Outlook is running, since the one-shot helper above only checks at the moment of a fetch.

Build it the same way:

```
cd helper/OutlookTrayMonitor
dotnet build -c Release
```

Then run `helper/OutlookTrayMonitor/bin/Release/net8.0-windows10.0.19041.0/OutlookTrayMonitor.exe` once. On first launch it:

- Creates a Startup-folder shortcut so it relaunches automatically on every login (idempotent — checks for the shortcut before creating one).
- Shows a tray icon: grey (not yet checked), green (Outlook running), red (not running).
- Polls every 60 seconds by default; right-click → **Check interval** to change it (30s–10min), persisted to `monitor.config.json` next to the exe.
- Right-click → **Launch Outlook** to start it directly, or **Check now** to force an immediate re-check. Hovering the icon shows the last check time.
- Fires a Windows toast only on the running→not-running transition (not on every poll, to avoid spamming notifications while Outlook stays closed).

This is purely a convenience/visibility layer — the MCP server and its helper work independently of whether this is running.

## Tools exposed

- **list_events(startDate?, endDate?)** — events (recurring ones expanded) in a date range, default next 7 days.
- **search_events(query, startDate?, endDate?)** — events whose title/location match `query`, default next 90 days.

## Limitations

- Read-only. The helper only reads; it doesn't create/update/delete events.
- Only sees the default calendar of the Outlook profile's default mail store.
- Requires Outlook desktop, so it won't run on macOS/Linux or on a machine without Outlook installed.
- All `bin/`/`obj/` folders (both C# projects) are gitignored (build artifacts) — rebuild with `dotnet build -c Release` on any machine you run this on.
- The HTTP/tunnel path (for claude.ai) only works while your PC, Outlook, the HTTP server, and the tunnel are all running simultaneously — it's not an always-available cloud service.
- The quick tunnel's URL is not stable across restarts, and Cloudflare gives no uptime guarantee for it.

## Licence

Released under [Creative Commons Attribution-NonCommercial-ShareAlike 4.0](https://creativecommons.org/licenses/by-nc-sa/4.0/). Share and adapt with credit, non-commercial use only, adaptations carry the same licence.
