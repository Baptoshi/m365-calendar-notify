#!/usr/bin/env python3
"""
m365-calendar-notify
====================

Fetch your Microsoft 365 (Outlook) calendar via the Microsoft Graph API and
fire native desktop notifications on GNOME and KDE for upcoming events.

Auth uses the OAuth2 *device code flow* with delegated `Calendars.Read`, so it
works from any Linux desktop without an admin granting app permissions: you log
in once in a browser, the refresh token is cached, and the daemon stays signed
in afterwards.

Notifications go through `notify-send` (libnotify), which both GNOME and KDE
implement via the freedesktop notification spec, so the same code lights up
either desktop.

Usage:
    ./calendar_notify.py --login        # authenticate once, cache the token
    ./calendar_notify.py --once         # show today's agenda now, then exit
    ./calendar_notify.py --daemon       # run forever, notify before each event

Config is read from (first wins):
    1. environment variables  CAL_CLIENT_ID / CAL_TENANT_ID / ...
    2. ~/.config/m365-calendar-notify/config.json
See config.example.json and the README for the App Registration setup.
"""

import argparse
import json
import os
import subprocess
import sys
import threading
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

try:
    import msal
    import requests
except ImportError:
    sys.exit(
        "Missing dependencies. Install them with:\n"
        "    pip install -r requirements.txt\n"
        "(or: pip install msal requests)"
    )

GRAPH = "https://graph.microsoft.com/v1.0"
SCOPES = ["Calendars.Read"]

CONFIG_DIR = Path(
    os.environ.get("XDG_CONFIG_HOME", Path.home() / ".config")
) / "m365-calendar-notify"
CONFIG_FILE = CONFIG_DIR / "config.json"
CACHE_FILE = CONFIG_DIR / "token_cache.bin"

DEFAULTS = {
    "client_id": "",
    # "organizations" = any work/school tenant. Put your tenant GUID here to
    # lock it to your org, or "common" to also allow personal accounts.
    "tenant_id": "organizations",
    "timezone": "Europe/Paris",
    "reminder_minutes": 10,       # fallback lead time when the event has none
    "poll_interval_minutes": 5,   # how often to re-fetch the calendar
    "lookahead_hours": 24,        # how far ahead to load events
    "online_only": False,         # only notify meetings that have a join link
    "app_name": "Calendrier M365",
    "icon": "x-office-calendar",  # freedesktop icon name; both desktops ship it
}


def as_bool(value):
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in ("1", "true", "yes", "on", "oui")


# --------------------------------------------------------------------------- #
# Config
# --------------------------------------------------------------------------- #
def load_config():
    cfg = dict(DEFAULTS)
    if CONFIG_FILE.exists():
        try:
            cfg.update(json.loads(CONFIG_FILE.read_text()))
        except (json.JSONDecodeError, OSError) as e:
            sys.exit(f"Could not read {CONFIG_FILE}: {e}")

    # Environment overrides (handy for systemd / CI).
    env_map = {
        "CAL_CLIENT_ID": "client_id",
        "CAL_TENANT_ID": "tenant_id",
        "CAL_TIMEZONE": "timezone",
        "CAL_REMINDER_MINUTES": "reminder_minutes",
        "CAL_POLL_INTERVAL_MINUTES": "poll_interval_minutes",
        "CAL_LOOKAHEAD_HOURS": "lookahead_hours",
        "CAL_ONLINE_ONLY": "online_only",
    }
    for env, key in env_map.items():
        if env in os.environ:
            cfg[key] = os.environ[env]

    # Coerce numeric fields.
    for key in ("reminder_minutes", "poll_interval_minutes", "lookahead_hours"):
        cfg[key] = int(cfg[key])
    cfg["online_only"] = as_bool(cfg["online_only"])

    if not cfg["client_id"]:
        sys.exit(
            "No client_id configured.\n"
            f"Set CAL_CLIENT_ID or add it to {CONFIG_FILE}\n"
            "(the Application/client ID from your Entra ID App Registration)."
        )
    return cfg


# --------------------------------------------------------------------------- #
# Auth (MSAL device code flow + persisted token cache)
# --------------------------------------------------------------------------- #
def build_app(cfg):
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    cache = msal.SerializableTokenCache()
    if CACHE_FILE.exists():
        cache.deserialize(CACHE_FILE.read_text())

    app = msal.PublicClientApplication(
        cfg["client_id"],
        authority=f"https://login.microsoftonline.com/{cfg['tenant_id']}",
        token_cache=cache,
    )
    return app, cache


def save_cache(cache):
    if cache.has_state_changed:
        CACHE_FILE.write_text(cache.serialize())
        try:
            os.chmod(CACHE_FILE, 0o600)  # token cache holds refresh tokens
        except OSError:
            pass


def get_token(cfg, interactive=False):
    """Return a valid access token, or None if login is required and we can't
    do it interactively."""
    app, cache = build_app(cfg)
    result = None

    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])

    if not result and interactive:
        flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            sys.exit(f"Failed to start device flow: {json.dumps(flow, indent=2)}")
        print("\n" + flow["message"] + "\n", flush=True)
        result = app.acquire_token_by_device_flow(flow)  # blocks until you log in

    save_cache(cache)

    if result and "access_token" in result:
        return result["access_token"]

    if result and "error" in result:
        print(
            f"Auth error: {result.get('error')}: {result.get('error_description')}",
            file=sys.stderr,
        )
    return None


# --------------------------------------------------------------------------- #
# Calendar
# --------------------------------------------------------------------------- #
def fetch_events(token, cfg):
    """Return the list of events between now and now + lookahead, expanded
    (recurring instances included) and ordered by start time."""
    now = datetime.now(timezone.utc)
    end = now + timedelta(hours=cfg["lookahead_hours"])
    headers = {
        "Authorization": f"Bearer {token}",
        "Prefer": f'outlook.timezone="{cfg["timezone"]}"',
    }
    params = {
        "startDateTime": now.isoformat(),
        "endDateTime": end.isoformat(),
        "$select": "subject,start,end,location,isAllDay,onlineMeeting,"
                   "isReminderOn,reminderMinutesBeforeStart,webLink",
        "$orderby": "start/dateTime",
        "$top": 100,
    }

    events = []
    url = f"{GRAPH}/me/calendarView"
    while url:
        r = requests.get(url, headers=headers, params=params, timeout=30)
        if r.status_code == 401:
            raise PermissionError("token expired")
        r.raise_for_status()
        data = r.json()
        events.extend(data.get("value", []))
        url = data.get("@odata.nextLink")
        params = None  # nextLink already carries the query string
    return events


def parse_graph_dt(node, tz_name):
    """Graph returns naive local datetimes plus a timeZone string. With the
    Prefer header set, that timeZone is our configured one, so we can attach the
    local offset by round-tripping through the system tz database via zoneinfo
    when available, else treat as configured tz best-effort."""
    raw = node["dateTime"]
    # Trim fractional seconds to 6 digits max for fromisoformat on 3.9.
    if "." in raw:
        head, frac = raw.split(".", 1)
        frac = "".join(c for c in frac if c.isdigit())[:6]
        raw = f"{head}.{frac}" if frac else head
    dt = datetime.fromisoformat(raw)
    try:
        from zoneinfo import ZoneInfo  # py3.9+ stdlib
        return dt.replace(tzinfo=ZoneInfo(node.get("timeZone", tz_name)))
    except Exception:
        # Fall back to system local time; good enough for reminder math.
        return dt.astimezone()


def reminder_time(event, cfg):
    start = parse_graph_dt(event["start"], cfg["timezone"])
    if event.get("isReminderOn") and event.get("reminderMinutesBeforeStart") is not None:
        lead = int(event["reminderMinutesBeforeStart"])
    else:
        lead = cfg["reminder_minutes"]
    return start - timedelta(minutes=lead), start


# --------------------------------------------------------------------------- #
# Notifications
# --------------------------------------------------------------------------- #
def open_url(url):
    """Open a URL with the desktop's default handler (browser / Teams app)."""
    for opener in ("xdg-open", "gio"):
        try:
            args = [opener, "open", url] if opener == "gio" else [opener, url]
            subprocess.Popen(args, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            return
        except FileNotFoundError:
            continue
    print(f"Open this link: {url}", flush=True)


def notify(cfg, title, body, urgency="normal", join_url=None):
    """Show a notification. If join_url is given, attach a clickable
    "Rejoindre" button that opens the meeting when clicked.

    Action handling needs `notify-send --wait`, which blocks until the
    notification is actioned or dismissed, so we run it in a daemon thread to
    keep the main loop free.
    """
    base = [
        "notify-send",
        "--app-name", cfg["app_name"],
        "--icon", cfg["icon"],
        "--urgency", urgency,
        "--expire-time", "0",  # sticky until dismissed; events matter
    ]

    if join_url:
        def run_with_action():
            cmd = base + ["--wait", "--action", "join=Rejoindre", title, body]
            try:
                proc = subprocess.run(cmd, capture_output=True, text=True)
            except FileNotFoundError:
                print(f"[{title}] {body}\n  Rejoindre: {join_url}", flush=True)
                return
            # notify-send prints the chosen action's key on stdout.
            if proc.stdout.strip() == "join":
                open_url(join_url)
        threading.Thread(target=run_with_action, daemon=True).start()
        return

    try:
        subprocess.run(base + [title, body], check=False)
    except FileNotFoundError:
        # No libnotify (or running headless) — fall back to stdout.
        print(f"[{title}] {body}", flush=True)


def event_line(event, cfg):
    _, start = reminder_time(event, cfg)
    when = "toute la journée" if event.get("isAllDay") else start.strftime("%H:%M")
    subject = event.get("subject") or "(sans titre)"
    line = f"{when}  {subject}"
    if join_url(event):
        line += "  💻"
    loc = (event.get("location") or {}).get("displayName")
    if loc:
        line += f"  · {loc}"
    return line


def join_url(event):
    om = event.get("onlineMeeting") or {}
    return om.get("joinUrl")


# --------------------------------------------------------------------------- #
# Commands
# --------------------------------------------------------------------------- #
def cmd_login(cfg):
    token = get_token(cfg, interactive=True)
    if token:
        print("Logged in. Token cached at", CACHE_FILE)
    else:
        sys.exit("Login failed.")


def cmd_once(cfg):
    token = get_token(cfg, interactive=True)
    if not token:
        sys.exit("Not authenticated. Run with --login first.")
    events = fetch_events(token, cfg)
    today = [e for e in events
             if parse_graph_dt(e["start"], cfg["timezone"]).date()
             == datetime.now().astimezone().date()]
    if cfg["online_only"]:
        today = [e for e in today if join_url(e)]
    if not today:
        msg = ("Aucune réunion en ligne aujourd'hui 🎉" if cfg["online_only"]
               else "Aucun événement aujourd'hui 🎉")
        notify(cfg, "Agenda du jour", msg)
        print(msg)
        return
    body_lines = [event_line(e, cfg) for e in today]
    notify(cfg, f"Agenda — {len(today)} événement(s)", "\n".join(body_lines))
    print("\n".join(body_lines))


def cmd_daemon(cfg):
    token = get_token(cfg, interactive=True)
    if not token:
        sys.exit("Not authenticated. Run with --login first.")

    print(
        f"Daemon started. Polling every {cfg['poll_interval_minutes']} min, "
        f"reminders default {cfg['reminder_minutes']} min before.",
        flush=True,
    )

    events = []
    notified = set()           # event-id|reminder-iso keys already fired
    last_poll = 0.0
    poll_seconds = cfg["poll_interval_minutes"] * 60

    while True:
        now = time.time()

        # Refresh the calendar on the poll cadence.
        if now - last_poll >= poll_seconds or not last_poll:
            try:
                token = get_token(cfg) or token
                events = fetch_events(token, cfg)
                last_poll = now
                # Forget reminders for events that no longer exist.
                live = {e.get("id", "") for e in events}
                notified = {k for k in notified if k.split("|", 1)[0] in live}
            except PermissionError:
                token = get_token(cfg, interactive=False)
                if not token:
                    notify(cfg, "Calendrier déconnecté",
                           "Reconnecte-toi : calendar_notify.py --login",
                           urgency="critical")
                    time.sleep(poll_seconds)
                    continue
            except requests.RequestException as e:
                print(f"Fetch error (will retry): {e}", file=sys.stderr, flush=True)

        # Check which reminders are due.
        now_dt = datetime.now(timezone.utc)
        for e in events:
            if e.get("isAllDay"):
                continue
            url = join_url(e)
            if cfg["online_only"] and not url:
                continue
            rt, start = reminder_time(e, cfg)
            key = f"{e.get('id','')}|{rt.isoformat()}"
            if key in notified:
                continue
            # Fire if we're in the window [reminder_time, start).
            if rt <= now_dt < start:
                mins = max(0, int((start - now_dt).total_seconds() // 60))
                subject = e.get("subject") or "(sans titre)"
                lead = f"dans {mins} min" if mins else "maintenant"
                body = f"{start.astimezone().strftime('%H:%M')} · {lead}"
                loc = (e.get("location") or {}).get("displayName")
                if loc:
                    body += f"\n📍 {loc}"
                notify(cfg, subject, body,
                       urgency="critical" if mins <= 2 else "normal",
                       join_url=url)
                notified.add(key)
                print(f"Notified: {subject} ({lead})"
                      f"{' [join]' if url else ''}", flush=True)

        time.sleep(30)


def main():
    p = argparse.ArgumentParser(description="M365 calendar → GNOME/KDE notifications")
    g = p.add_mutually_exclusive_group(required=True)
    g.add_argument("--login", action="store_true", help="authenticate and cache token")
    g.add_argument("--once", action="store_true", help="notify today's agenda, then exit")
    g.add_argument("--daemon", action="store_true", help="run forever, notify before events")
    p.add_argument("--online-only", action="store_true",
                   help="only notify meetings that have a join link (overrides config)")
    args = p.parse_args()

    cfg = load_config()
    if args.online_only:
        cfg["online_only"] = True
    if args.login:
        cmd_login(cfg)
    elif args.once:
        cmd_once(cfg)
    elif args.daemon:
        try:
            cmd_daemon(cfg)
        except KeyboardInterrupt:
            print("\nStopped.")


if __name__ == "__main__":
    main()
