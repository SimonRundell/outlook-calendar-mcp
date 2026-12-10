# outlook-calendar-mcp

An MCP server that gives an AI assistant access to a Microsoft 365 / Outlook calendar (and draft-only email composition), with no Azure app registration and no IT Services admin consent required.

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

Everything in steps 1–4 above uses **stdio**: Claude Code/Desktop spawn `src/index.js` as a local subprocess on your machine, which can reach your signed-in Outlook directly. claude.ai in a browser runs in Anthropic's cloud and has no access to your PC at all — it can only use a remote MCP server reachable over the public internet. There's no way around this being a two-part setup: the actual calendar read still has to happen on your machine (that's the entire point of the COM approach), so this exposes your local server through a tunnel instead of changing what it does.

**Architecture (two interchangeable front doors, same backend):**
- `claude.ai → internet → Cloudflare quick tunnel → http://127.0.0.1:8787 (this machine) → OutlookCalendarHelper.exe → Outlook`
- `claude.ai → internet → Apache on 192.168.0.118 (cal.simonrundell.com) → http://192.168.0.14:8787 (this machine, same LAN) → OutlookCalendarHelper.exe → Outlook`

This whole chain — the Node HTTP server (`src/httpServer.js`) and the Cloudflare Tunnel in front of it — is managed automatically by the tray monitor below (`RemoteAccessManager`), not by hand in a terminal. You still need `cloudflared` installed once (`winget install Cloudflare.cloudflared`).

The auth token is generated automatically on first run and saved to `.config.json` as `authToken` — **read it from there** (the tray monitor hides its child processes' console output, so it won't print anywhere visible). This token is the real security boundary here, not the tunnel URL — anyone with it can read your calendar, so treat it like a password. Don't commit it (`.config.json` is already gitignored) and don't paste it anywhere outside claude.ai's own connector settings.

### Add the custom connector in claude.ai

In claude.ai → Settings → Plugins (shown as "Connectors" in some accounts) → Add custom connector:
- **URL**: `https://cal.simonrundell.com/mcp` (stable — see "The stable alternative" below). The Cloudflare quick tunnel URL from right-click → **Copy tunnel URL** also works and needs no Linux box, but rotates on every restart.
- **Authentication**: static header — enter `Authorization` as the header name and `Bearer <your-token>` as the value (literally the word `Bearer`, a space, then the token from `.config.json`).

### Why it auto-starts (a deliberate tradeoff)

This *does* start automatically every time you log in, alongside the Outlook monitor — a conscious choice made in favour of convenience, even though it means your calendar is reachable from the internet (behind the auth token) during every normal session, not just when you deliberately turn it on. If you'd rather it stayed off until you explicitly wanted it, right-click → **Stop remote access**; it won't come back until you click **Start remote access** again or the tray monitor restarts.

### The URL changes on every restart

Without a Cloudflare account + your own domain, this uses a free **quick tunnel**, which gets a new random `https://<three-random-words>.trycloudflare.com` address every time it (re)starts — including the automatic restart `RemoteAccessManager` does if either child process crashes. When that happens, the tray shows a fresh toast with the new URL and you'll need to update claude.ai's connector with it. A **named tunnel** (needs a Cloudflare account with a domain added to it) gives a permanent URL instead, set once and never touched again — not set up here since no domain was available when this was built, but `RemoteAccessManager.cs` would need updating to run `cloudflared tunnel run <name>` instead of `--url` if you add one later.

### The stable alternative: Apache reverse proxy on the LAN (recommended connector URL)

**`https://cal.simonrundell.com/mcp` is the primary endpoint to use in claude.ai** — it doesn't rotate like the Cloudflare quick tunnel does, so you set it once and never touch it again.

This is served by Apache on the Linux box (`192.168.0.118`, same LAN as this PC), which reverse-proxies to this PC's LAN IP (`192.168.0.14:8787`) — the Node HTTP server itself is unaware of this and doesn't need to be; it just listens on `127.0.0.1:8787` as always. The vhost (`/etc/apache2/sites-available/cal.simonrundell.com.conf`, upgraded to HTTPS by `certbot --apache` into a paired `-le-ssl.conf`, matching the pattern already used for this server's other reverse-proxied sites like `notes.simonrundell.com`):

```apache
<VirtualHost *:80>
    ServerName cal.simonrundell.com

    ProxyPreserveHost On
    ProxyPass /mcp http://192.168.0.14:8787/mcp flushpackets=on
    ProxyPassReverse /mcp http://192.168.0.14:8787/mcp
    LimitRequestBody 0
</VirtualHost>
```

`flushpackets=on` matters here specifically — without it, Apache can buffer the whole response before forwarding it, which breaks Streamable HTTP's SSE-style (`text/event-stream`) responses.

If this PC's LAN IP (`192.168.0.14`) ever changes, update the `ProxyPass`/`ProxyPassReverse` lines in both `cal.simonrundell.com.conf` and `cal.simonrundell.com-le-ssl.conf` and reload Apache (`sudo systemctl reload apache2`) — consider a DHCP reservation for this PC so that doesn't happen silently.

The tray monitor's Cloudflare tunnel management is untouched by this and still auto-starts — it's just no longer the recommended path now that a stable one exists. Both can run at once, pointed at the same local server, as a fallback.

## Tray monitor

`helper/OutlookTrayMonitor/` is a separate, persistent app (not used directly by the stdio MCP server) that sits in the system tray, watches whether Outlook is running, and manages the remote-access chain above.

Build it the same way:

```
cd helper/OutlookTrayMonitor
dotnet build -c Release
```

Then run `helper/OutlookTrayMonitor/bin/Release/net8.0-windows10.0.19041.0/OutlookTrayMonitor.exe` once. On first launch it:

- Creates a Startup-folder shortcut so it relaunches automatically on every login (idempotent — checks for the shortcut before creating one).
- Shows a tray icon: grey (not yet checked), green (Outlook running), red (not running).
- Polls Outlook every 60 seconds by default; right-click → **Check interval** to change it (30s–10min), persisted to `monitor.config.json` next to the exe.
- Right-click → **Launch Outlook** to start it directly, or **Check now** to force an immediate re-check. Hovering the icon shows the last check time.
- Fires a Windows toast only on the Outlook running→not-running transition (not on every poll, to avoid spamming notifications while Outlook stays closed).
- Automatically starts the Node HTTP server + Cloudflare Tunnel (see "Remote access" above), restarting both together after a 5-second delay if either exits unexpectedly.

The stdio MCP server (Claude Code/Desktop) works independently of whether this is running — only the claude.ai/browser path depends on it.

## Tools exposed

- **list_events(startDate?, endDate?)** — events (recurring ones expanded) in a date range, default next 7 days.
- **search_events(query, startDate?, endDate?)** — events whose title/location match `query`, default next 90 days.
- **create_event(subject, startDate, endDate?, location?, body?, allDay?)** — creates a new appointment, returns it including its `id`.
- **update_event(id, subject?, startDate?, endDate?, location?, body?)** — changes only the fields provided on an existing event (`id` comes from `list_events`/`search_events`/`create_event`).
- **delete_event(id)** — permanently deletes an event. Irreversible through this tool (Outlook's own Deleted Items may let you recover it manually).
- **compose_email_draft(to, subject, body)** — saves a draft to the Outlook Drafts folder. **This can never send an email** — there is deliberately no "send" code path reachable by any tool call, so a chat session can draft on your behalf but can never transmit anything; you review and hit Send yourself in Outlook.

## Limitations

- `compose_email_draft` is drafts-only by design, not a missing feature — see "Why email is draft-only" below.
- Only sees the default calendar of the Outlook profile's default mail store.
- Requires Outlook desktop, so it won't run on macOS/Linux or on a machine without Outlook installed.
- All `bin/`/`obj/` folders (both C# projects) are gitignored (build artifacts) — rebuild with `dotnet build -c Release` on any machine you run this on.
- The HTTP/tunnel path (for claude.ai) only works while your PC, Outlook, the HTTP server, and the tunnel (or reverse proxy) are all running simultaneously — it's not an always-available cloud service.
- The quick tunnel's URL is not stable across restarts, and Cloudflare gives no uptime guarantee for it (the Linux reverse-proxy path above doesn't have this problem).
- The write tools (create/update/delete/draft) share the same bearer token as the read tools. A leaked token now means more than someone reading your calendar — they could create/delete events or draft (never send) email as you. Treat the token accordingly.

## Why email is draft-only

There is no `send` parameter anywhere in this codebase, and `MailItem.Send()` is never called. This is deliberate, not a missing feature: an MCP tool reachable by a future chat session must not be able to transmit a real email to a real recipient without a human reviewing it first — there's no "unsend," and a general request like "give me email capability" doesn't amount to approving the content and recipient of some specific email sent later, possibly unsupervised. `compose_email_draft` always calls `MailItem.Save()`, which puts it in your Drafts folder exactly like clicking "Save" in Outlook — you still have to open it and click Send yourself.

## Licence

Released under [Creative Commons Attribution-NonCommercial-ShareAlike 4.0](https://creativecommons.org/licenses/by-nc-sa/4.0/). Share and adapt with credit, non-commercial use only, adaptations carry the same licence.
