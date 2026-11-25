"""Jarvis calendar tool: backup phone alarms for payments, in a separate "Jarvis" Google calendar.

Can only touch calendars this app created (scope calendar.app.created), so Ace's own events are out of reach.
Usage (python %USERPROFILE%\\Jarvis\\tools\\jarvis_cal.py ...):
  setup                                        one-time Google sign-in (Ace does this at the PC)
  add --title "Pay taxes" --date YYYY-MM-DD [--note "..."]   08:00 event, alarms the day before 08:00 + on the day 08:00
  remove EVENT_ID                              delete the event (when Ace says "paid")
  list                                         upcoming Jarvis events
"""
import argparse
import datetime as dt
import json
import os
import sys
from pathlib import Path

DIR = Path(os.environ.get("JARVIS_GOOGLE_DIR", Path(__file__).resolve().parents[1] / ".claude-config" / "google"))  # git-ignored, never in the vault
CLIENT, TOKEN, CAL_ID = DIR / "client_secret.json", DIR / "token.json", DIR / "calendar_id.txt"
SCOPES = ["https://www.googleapis.com/auth/calendar.app.created"]
TZ = "Europe/Tirane"


def out(**kw):
    print(json.dumps({"ok": True, **kw}, ensure_ascii=False))


def die(msg):
    print(json.dumps({"ok": False, "error": msg}, ensure_ascii=False))
    sys.exit(1)


def service():
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from googleapiclient.discovery import build
    if not TOKEN.exists() or not CAL_ID.exists():
        die("Calendar not set up yet. Ace runs: python %USERPROFILE%\\Jarvis\\tools\\jarvis_cal.py setup")
    creds = Credentials.from_authorized_user_file(str(TOKEN), SCOPES)
    if not creds.valid:
        try:
            creds.refresh(Request())
        except Exception as ex:
            die(f"Google sign-in expired or revoked ({ex}). Ace runs setup again.")
        TOKEN.write_text(creds.to_json())
    return build("calendar", "v3", credentials=creds, cache_discovery=False), CAL_ID.read_text().strip()


def cmd_setup(_):
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build
    if not CLIENT.exists():
        die(f"Put the downloaded OAuth client file at {CLIENT}")
    creds = InstalledAppFlow.from_client_secrets_file(str(CLIENT), SCOPES).run_local_server(port=0)
    TOKEN.write_text(creds.to_json())
    if not CAL_ID.exists():
        svc = build("calendar", "v3", credentials=creds, cache_discovery=False)
        cal = svc.calendars().insert(body={"summary": "Jarvis", "timeZone": TZ}).execute()
        CAL_ID.write_text(cal["id"])
    out(setup="done", calendar="Jarvis")


def cmd_add(a):
    day = dt.date.fromisoformat(a.date)
    svc, cal = service()
    start = dt.datetime.combine(day, dt.time(8, 0))
    body = {
        "summary": a.title, "description": a.note or "Added by Jarvis. Tell Jarvis \"paid\" and it removes this.",
        "start": {"dateTime": start.isoformat(), "timeZone": TZ},
        "end": {"dateTime": (start + dt.timedelta(minutes=15)).isoformat(), "timeZone": TZ},
        "reminders": {"useDefault": False, "overrides": [{"method": "popup", "minutes": 1440},
                                                         {"method": "popup", "minutes": 0}]},
    }
    ev = svc.events().insert(calendarId=cal, body=body).execute()
    out(event_id=ev["id"], date=a.date, title=a.title)


def cmd_remove(a):
    from googleapiclient.errors import HttpError
    svc, cal = service()
    try:
        svc.events().delete(calendarId=cal, eventId=a.event_id).execute()
    except HttpError as ex:
        if ex.resp.status not in (404, 410):  # already gone is fine
            die(f"Could not remove event: {ex}")
    out(removed=a.event_id)


def cmd_list(_):
    svc, cal = service()
    now = dt.datetime.now(dt.timezone.utc).isoformat()
    items = svc.events().list(calendarId=cal, timeMin=now, singleEvents=True, orderBy="startTime",
                              maxResults=50).execute().get("items", [])
    out(events=[{"id": i["id"], "title": i.get("summary"), "start": i["start"].get("dateTime")} for i in items])


def main():
    p = argparse.ArgumentParser(description="Jarvis calendar tool")
    sub = p.add_subparsers(dest="cmd", required=True)
    sub.add_parser("setup").set_defaults(fn=cmd_setup)
    s = sub.add_parser("add"); s.add_argument("--title", required=True); s.add_argument("--date", required=True)
    s.add_argument("--note"); s.set_defaults(fn=cmd_add)
    s = sub.add_parser("remove"); s.add_argument("event_id"); s.set_defaults(fn=cmd_remove)
    sub.add_parser("list").set_defaults(fn=cmd_list)
    a = p.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
