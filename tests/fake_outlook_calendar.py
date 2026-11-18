#!/usr/bin/env python3
"""Test stand-in for outlook_calendar.ps1 (set TODO_CAL_FAKE_PS to this file). Answers from canned JSON, never touches Outlook.
FAKE_CAL_STATE=not_installed|no_profile|busy makes every call answer that state. Each call is appended to FAKE_CAL_LOG."""
import datetime as dt, json, os, sys

action = os.environ.get("WTD_ACTION", "status")
log = os.environ.get("FAKE_CAL_LOG")
if log:
    with open(log, "a", encoding="utf-8") as f:
        f.write(json.dumps({"action": action, "env": {k: v for k, v in os.environ.items() if k.startswith("WTD_")}}) + "\n")
forced = os.environ.get("FAKE_CAL_STATE")
if forced:
    print(json.dumps({"state": forced}))
    sys.exit(0)

today = dt.date.today()


def _range():
    frm, to = os.environ.get("WTD_FROM") or "", os.environ.get("WTD_TO") or ""
    try:
        days = int(os.environ.get("WTD_DAYS") or 1)
    except ValueError:
        days = 1
    days = max(1, min(days, 14))
    try:
        start = dt.date.fromisoformat(frm) if frm else today
    except ValueError:
        start = today
    try:
        end = dt.date.fromisoformat(to) if to else start + dt.timedelta(days=days - 1)
    except ValueError:
        end = start + dt.timedelta(days=days - 1)
    if end < start:
        start, end = end, start
    if (end - start).days > 13:
        end = start + dt.timedelta(days=13)
    return start, end


def _iso(d, hm):
    return d.isoformat() + "T" + hm


def _in(m, start, end):
    s = dt.date.fromisoformat(m["start"][:10])
    e = dt.date.fromisoformat((m.get("end") or m["start"])[:10])
    return s <= end and e >= start


if action == "fetch" and os.environ.get("FAKE_CAL_RELATIVE"):   # meetings around "now", for the headless UI check
    now = dt.datetime.now().replace(second=0, microsecond=0)
    f = lambda m: (now + dt.timedelta(minutes=m)).isoformat(timespec="seconds")
    start, end = _range()
    items = [
        {"entry_id": "01", "subject": "Morning check-in", "start": f(-120), "end": f(-90), "busy": 2, "meeting_status": 3, "response": 3,
         "location": "Microsoft Teams Meeting", "urls": ["https://teams.microsoft.com/l/meetup-join/19%3ameeting_a%40thread.v2/0"]},
        {"entry_id": "02", "subject": "Project sync with the web team", "start": f(-10), "end": f(20), "busy": 2, "meeting_status": 3, "response": 3,
         "location": "Microsoft Teams Meeting", "organizer": "Sam Lee", "recurring": True, "urls": ["https://teams.microsoft.com/l/meetup-join/19%3ameeting_b%40thread.v2/0"]},
        {"entry_id": "03", "subject": "Vendor demo", "start": f(14), "end": f(44), "busy": 1, "meeting_status": 3, "response": 2,
         "location": "https://us02web.zoom.us/j/81234567890", "urls": ["https://us02web.zoom.us/j/81234567890?pwd=x"]},
        {"entry_id": "04", "subject": "Budget review", "start": f(150), "end": f(210), "busy": 2, "meeting_status": 1, "response": 1, "location": "Room 2"},
        {"entry_id": "05", "subject": "Planning (tomorrow)", "start": (today + dt.timedelta(days=1)).isoformat() + "T10:00:00",
         "end": (today + dt.timedelta(days=1)).isoformat() + "T11:00:00", "busy": 2, "meeting_status": 3,
         "response": 3, "urls": ["https://meet.google.com/abc-defg-hij"]},
        {"entry_id": "06", "subject": "Workshop with the web team", "start": (today + dt.timedelta(days=2)).isoformat() + "T13:00:00",
         "end": (today + dt.timedelta(days=2)).isoformat() + "T15:00:00", "busy": 2, "meeting_status": 3, "response": 3,
         "location": "Microsoft Teams Meeting", "urls": ["https://teams.microsoft.com/l/meetup-join/19%3ameeting_c%40thread.v2/0"]},
        {"entry_id": "07", "subject": "1:1 with Sam", "start": (today + dt.timedelta(days=3)).isoformat() + "T11:00:00",
         "end": (today + dt.timedelta(days=3)).isoformat() + "T11:30:00", "busy": 2, "meeting_status": 3, "response": 3,
         "urls": ["https://teams.microsoft.com/l/meetup-join/19%3ameeting_d%40thread.v2/0"]},
        {"entry_id": "08", "subject": "Friday wrap-up", "start": (today + dt.timedelta(days=4)).isoformat() + "T15:00:00",
         "end": (today + dt.timedelta(days=4)).isoformat() + "T16:00:00", "busy": 2, "meeting_status": 3, "response": 3,
         "location": "https://us02web.zoom.us/j/81234567891", "urls": ["https://us02web.zoom.us/j/81234567891?pwd=y"]},
        {"entry_id": "09", "subject": "Team offsite (all day)", "start": (today + dt.timedelta(days=5)).isoformat() + "T00:00:00",
         "end": (today + dt.timedelta(days=5)).isoformat() + "T00:00:00", "all_day": True, "busy": 2, "meeting_status": 1, "response": 1, "location": "Campus"},
    ]
    kept = [i for i in items if _in(i, start, end)]
    print(json.dumps({"state": "ok", "items": kept, "days": (end - start).days + 1, "from": start.isoformat(), "to": end.isoformat()}))
elif action == "fetch":
    start, end = _range()
    d = today.isoformat()
    items = [
        {"entry_id": "00AA11", "subject": "Team standup", "start": d + "T09:00:00", "end": d + "T11:00:00", "location": "Microsoft Teams Meeting",
         "organizer": "Sam Lee", "all_day": False, "busy": 2, "recurring": True, "meeting_status": 3, "response": 3,
         "online": [], "urls": ["https://teams.microsoft.com/l/meetup-join/19%3ameeting_abc%40thread.v2/0?context=%7b%7d"]},
        {"entry_id": "00BB22", "subject": "Budget review", "start": d + "T15:00:00", "end": d + "T16:00:00", "location": "Room 2",
         "organizer": "Pat", "all_day": False, "busy": 2, "recurring": False, "meeting_status": 3, "response": 3, "online": [], "urls": []},
        {"entry_id": "00CC33", "subject": "Canceled: Old sync", "start": d + "T12:00:00", "end": d + "T12:30:00", "busy": 2, "meeting_status": 5},
        {"entry_id": "00DD44", "subject": "Planning", "start": _iso(today + dt.timedelta(days=1), "10:00:00"),
         "end": _iso(today + dt.timedelta(days=1), "11:00:00"), "busy": 2, "meeting_status": 3, "response": 3,
         "urls": ["https://meet.google.com/abc-defg-hij"]},
        {"entry_id": "00EE55", "subject": "Workshop with the web team", "start": _iso(today + dt.timedelta(days=2), "13:00:00"),
         "end": _iso(today + dt.timedelta(days=2), "15:00:00"), "busy": 2, "meeting_status": 3, "response": 3,
         "location": "Microsoft Teams Meeting", "urls": ["https://teams.microsoft.com/l/meetup-join/19%3ameeting_c%40thread.v2/0"]},
        {"entry_id": "00FF66", "subject": "1:1 with Sam", "start": _iso(today + dt.timedelta(days=3), "11:00:00"),
         "end": _iso(today + dt.timedelta(days=3), "11:30:00"), "busy": 2, "meeting_status": 3, "response": 3,
         "urls": ["https://teams.microsoft.com/l/meetup-join/19%3ameeting_d%40thread.v2/0"]},
        {"entry_id": "00GG77", "subject": "Friday wrap-up", "start": _iso(today + dt.timedelta(days=4), "15:00:00"),
         "end": _iso(today + dt.timedelta(days=4), "16:00:00"), "busy": 2, "meeting_status": 3, "response": 3,
         "location": "https://us02web.zoom.us/j/81234567891", "urls": ["https://us02web.zoom.us/j/81234567891?pwd=y"]},
    ]
    kept = [i for i in items if _in(i, start, end)]
    print(json.dumps({"state": "ok", "scanned": len(items), "items": kept, "days": (end - start).days + 1,
                      "from": start.isoformat(), "to": end.isoformat()}))
elif action == "create":
    s = os.environ["WTD_START"]
    end = (dt.datetime.fromisoformat(s) + dt.timedelta(minutes=int(os.environ["WTD_MINUTES"]))).isoformat(timespec="seconds")
    print(json.dumps({"state": "ok", "entry_id": "0000000038A1BB1005E5101AA1BB08002B2A56C2", "start": s + ":00", "end": end}))
elif action == "delete":
    print(json.dumps({"state": "ok"}))
else:
    print(json.dumps({"state": "ready"}))
