"""Work To-Do: Outlook calendar (stdlib only).

- Reads your meetings for a date range from classic Outlook through outlook_calendar.ps1, run as a hidden PowerShell
  subprocess with a 20 second timeout, in a background thread. Results are cached in memory for 5 minutes, per range;
  nothing about your meetings is written to disk or to any log. The default range is this Monday through seven days after
  today (covers Today, Upcoming and this week's review). A specific start/end (WTD_FROM / WTD_TO) is used for other weeks.
- Join links come from the item's online-meeting fields, otherwise from Teams / Zoom / Google Meet / Webex links in the
  location or body (Outlook Safe Links are unwrapped).
- "Add to calendar" makes ONE plain appointment (no attendees, so no invitation is sent; it is saved, never sent) and the
  task remembers its EntryID. "Remove from calendar" deletes only an appointment this app created for that task.
If classic Outlook isn't installed or signed in, everything reports "unavailable" and the window hides the calendar card.
"""
import datetime as dt, hashlib, os, re, subprocess, threading, time, urllib.parse
import json
import wtd_outlook

APP_DIR = os.path.dirname(os.path.abspath(__file__))
PS_SCRIPT = os.path.join(APP_DIR, "outlook_calendar.ps1")
NO_WINDOW_FLAG = getattr(subprocess, "CREATE_NO_WINDOW", 0)
TIMEOUT = int(os.environ.get("TODO_CAL_TIMEOUT", "20"))
CACHE_SECONDS = 300
DEFAULT_CAL = {"enabled": True, "days": 1}
DAY_CHOICES = (1, 3, 5, 7)
MAX_RANGE_DAYS = 14
REMINDER_CHOICES = (-1, 0, 5, 10, 15, 30, 60)
UNAVAILABLE = ("not_windows", "not_installed", "no_profile")
TRANSIENT = ("busy", "timeout", "error")
BUSY_LABEL = {0: "free", 1: "tentative", 2: "busy", 3: "away", 4: "elsewhere"}


class CalendarError(Exception):
    pass


# ------------------------------------------------------------------ settings
def cal_settings(data):
    s = dict(DEFAULT_CAL)
    raw = ((data or {}).get("settings") or {}).get("calendar")
    if isinstance(raw, dict):
        for k in DEFAULT_CAL:
            if k in raw:
                s[k] = raw[k]
    s["enabled"] = s["enabled"] is not False
    try:
        d = int(s["days"])
    except (TypeError, ValueError):
        d = 1
    s["days"] = d if d in DAY_CHOICES else 1
    return s


def clean_settings(raw):
    """What the PUT handler keeps for settings.calendar (known keys only)."""
    if not isinstance(raw, dict):
        raise ValueError("bad calendar settings")
    return {k: v for k, v in raw.items() if k in DEFAULT_CAL}


# ------------------------------------------------------------------ PowerShell bridge
def run_ps(action, timeout=None, **env):
    """Run outlook_calendar.ps1 for one action, hidden. Never raises for Outlook problems; returns a dict with 'state'."""
    fake = os.environ.get("TODO_CAL_FAKE_PS")   # tests only: a stand-in script
    if os.name != "nt" and not fake:
        return {"state": "not_windows"}
    args = [fake] if fake else ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", PS_SCRIPT]
    e = dict(os.environ, WTD_ACTION=action, **{k: str(v) for k, v in env.items()})
    try:
        r = subprocess.run(args, capture_output=True, timeout=timeout or TIMEOUT, env=e, cwd=APP_DIR, creationflags=NO_WINDOW_FLAG)
    except subprocess.TimeoutExpired:
        return {"state": "timeout"}
    except OSError:
        return {"state": "error", "error": "couldn't start PowerShell"}
    for line in reversed((r.stdout or b"").decode("utf-8", "replace").strip().splitlines()):
        line = line.strip().lstrip("\ufeff")
        if line.startswith("{"):
            try:
                out = json.loads(line)
                return out if isinstance(out, dict) else {"state": "error", "error": "bad answer"}
            except ValueError:
                break
    return {"state": "error", "error": "Outlook didn't answer (exit %s)" % r.returncode}


# ------------------------------------------------------------------ join links
URL_RE = re.compile(r"https?://[^\s<>\"'\)\]\}]+", re.I)
JOIN_PATTERNS = (
    ("teams", re.compile(r"^https://teams\.microsoft\.com/(l/meetup-join/|meet/|l/meet/)", re.I)),
    ("teams", re.compile(r"^https://teams\.live\.com/(meet/|l/meetup-join/)", re.I)),
    ("zoom", re.compile(r"^https://([a-z0-9-]+\.)*zoom(gov)?\.(us|com)/(j|w|s|my|wc/join)/", re.I)),
    ("meet", re.compile(r"^https://meet\.google\.com/[a-z]{3,4}-[a-z]{4}-[a-z]{3,4}", re.I)),
    ("webex", re.compile(r"^https://([a-z0-9-]+\.)+webex\.com/(meet/|join/|wbxmjs/joinservice/|[a-z0-9-]+/j\.php|[a-z0-9-]+/m\.php)", re.I)),
)
PROVIDER_NAME = {"teams": "Teams", "zoom": "Zoom", "meet": "Google Meet", "webex": "Webex", "link": "Online"}


def unwrap(url):
    """Undo Outlook Safe Links wrapping and trim punctuation that came along from the text."""
    url = (url or "").strip().rstrip(".,;:!?>")
    for _ in range(2):
        p = urllib.parse.urlsplit(url)
        if p.netloc.lower().endswith("safelinks.protection.outlook.com"):
            inner = urllib.parse.parse_qs(p.query).get("url")
            if inner:
                url = inner[0].strip()
                continue
        break
    return url


def safe_url(url):
    """Only plain https links without control characters or spaces are ever opened."""
    return bool(url) and len(url) <= 2000 and url.lower().startswith("https://") and not re.search(r"[\s\x00-\x1f\x7f\"<>]", url)


def classify_url(url):
    url = unwrap(url)
    if not safe_url(url):
        return None
    for name, pat in JOIN_PATTERNS:
        if pat.search(url):
            return name
    return None


def find_join_url(online=(), texts=()):
    """(url, provider) for the first meeting link found: online-meeting fields first, then links in the location/body."""
    cands = []
    for v in online or ():
        if isinstance(v, str):
            cands.extend(URL_RE.findall(v) or [v])
    for t in texts or ():
        if isinstance(t, str):
            cands.extend(URL_RE.findall(t))
    for c in cands:
        u = unwrap(c)
        prov = classify_url(u)
        if prov:
            return u, prov
    for v in online or ():   # an https online-meeting link from Outlook we don't recognise is still a join link
        u = unwrap(v) if isinstance(v, str) else ""
        if safe_url(u):
            return u, "link"
    return "", ""


# ------------------------------------------------------------------ parsing
def _parse_dt(s):
    try:
        return dt.datetime.fromisoformat(str(s)[:19])
    except (TypeError, ValueError):
        return None


def _int(v, default=0):
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def meeting_id(*parts):
    return hashlib.sha1("\x1f".join(str(p or "") for p in parts).encode("utf-8", "replace")).hexdigest()[:20]


def parse_meetings(res):
    """Turn the script's fetch answer into the list the window shows. Canceled, free and declined items are skipped."""
    raw = res.get("items") if isinstance(res, dict) else None
    if isinstance(raw, dict):
        raw = [raw]
    out = []
    for it in raw or []:
        if not isinstance(it, dict):
            continue
        subj = re.sub(r"\s+", " ", str(it.get("subject") or "")).strip()[:300]
        if _int(it.get("meeting_status")) in (5, 7):   # olMeetingCanceled / olMeetingReceivedAndCanceled
            continue
        if re.match(r"(?i)^(canceled|cancelled)\s*:", subj):
            continue
        busy = _int(it.get("busy"), 2)
        resp = _int(it.get("response"))
        if busy == 0 or resp == 4:   # olFree / olResponseDeclined
            continue
        start, end = _parse_dt(it.get("start")), _parse_dt(it.get("end"))
        if not start:
            continue
        if not end or end < start:
            end = start
        online = it.get("online") or []
        urls = it.get("urls") or []
        online = [online] if isinstance(online, str) else online
        urls = [urls] if isinstance(urls, str) else urls
        texts = [str(it.get("location") or "")] + [u for u in urls if isinstance(u, str)] + ([it["body"]] if isinstance(it.get("body"), str) else [])
        url, prov = find_join_url(online, texts)
        out.append({
            "id": meeting_id(it.get("entry_id"), start.isoformat(), subj),
            "subject": subj or "(no title)",
            "start": start.isoformat(timespec="seconds"), "end": end.isoformat(timespec="seconds"),
            "location": re.sub(r"\s+", " ", str(it.get("location") or "")).strip()[:300],
            "organizer": str(it.get("organizer") or "").strip()[:160],
            "all_day": bool(it.get("all_day")), "busy": BUSY_LABEL.get(busy, "busy"),
            "tentative": busy == 1 or resp in (2, 5) and _int(it.get("meeting_status")) in (1, 3),
            "recurring": bool(it.get("recurring")), "join_url": url, "provider": prov,
            "provider_name": PROVIDER_NAME.get(prov, ""), "from_task": bool(it.get("wtd")),
        })
    out.sort(key=lambda m: (m["start"][:10], not m["all_day"], m["start"], m["end"], m["subject"].lower()))
    return out


# ------------------------------------------------------------------ ranges, grouping, weekly stats
def _parse_date(s):
    if isinstance(s, dt.datetime):
        return s.date()
    if isinstance(s, dt.date):
        return s
    try:
        return dt.date.fromisoformat(str(s)[:10])
    except (TypeError, ValueError):
        return None


def parse_fetch_range(days=None, start=None, end=None, today=None):
    """Inclusive (start, end) dates for a fetch. Prefer start/end; otherwise today for `days` days (1-14)."""
    today = today or dt.date.today()
    s, e = _parse_date(start), _parse_date(end)
    try:
        d = int(days)
    except (TypeError, ValueError):
        d = 1
    d = 1 if d < 1 else MAX_RANGE_DAYS if d > MAX_RANGE_DAYS else d
    if s and e:
        if e < s:
            s, e = e, s
        if (e - s).days > MAX_RANGE_DAYS - 1:
            e = s + dt.timedelta(days=MAX_RANGE_DAYS - 1)
        return s, e
    if s and not e:
        return s, s + dt.timedelta(days=d - 1)
    if e and not s:
        return e - dt.timedelta(days=d - 1), e
    return today, today + dt.timedelta(days=d - 1)


def primary_range(today=None):
    """This Monday through seven days after today: current-week review plus a rolling week ahead."""
    today = today or dt.date.today()
    monday = today - dt.timedelta(days=today.weekday())
    end = today + dt.timedelta(days=7)
    if (end - monday).days > MAX_RANGE_DAYS - 1:
        end = monday + dt.timedelta(days=MAX_RANGE_DAYS - 1)
    return monday, end


def week_bounds(offset=0, today=None):
    """Monday-Sunday inclusive for this week (offset 0), last week (-1), and so on."""
    today = today or dt.date.today()
    monday = today - dt.timedelta(days=today.weekday()) + dt.timedelta(weeks=int(offset or 0))
    return monday, monday + dt.timedelta(days=6)


def fetch_env(start, end):
    """Env vars for the script's fetch action: WTD_FROM / WTD_TO (inclusive yyyy-MM-dd) and WTD_DAYS."""
    s, e = parse_fetch_range(start=start, end=end)
    return {"WTD_FROM": s.isoformat(), "WTD_TO": e.isoformat(), "WTD_DAYS": str((e - s).days + 1)}


def meetings_between(items, start, end):
    """Meetings that overlap the inclusive start-end calendar dates."""
    s, e = _parse_date(start), _parse_date(end)
    if not s or not e:
        return []
    if e < s:
        s, e = e, s
    lo, hi = dt.datetime.combine(s, dt.time.min), dt.datetime.combine(e + dt.timedelta(days=1), dt.time.min)
    out = []
    for m in items or []:
        a, b = _parse_dt(m.get("start")), _parse_dt(m.get("end")) or _parse_dt(m.get("start"))
        if a and b and a < hi and b > lo:
            out.append(m)
    return out


def meetings_on(items, day=None):
    return meetings_between(items, day or dt.date.today(), day or dt.date.today())


def day_label(iso, today=None):
    today = today or dt.date.today()
    d = _parse_date(iso)
    if not d:
        return str(iso or "")
    diff = (d - today).days
    if diff == 0:
        return "Today"
    if diff == 1:
        return "Tomorrow"
    if diff == -1:
        return "Yesterday"
    if 0 < diff < 7:
        return d.strftime("%A, %b %d").replace(" 0", " ")
    return d.strftime("%a, %b %d").replace(" 0", " ")


def group_by_day(items, today=None):
    """[{date, label, items}] in start-date order. Items are assumed already sorted."""
    today = today or dt.date.today()
    groups, last = [], None
    for m in items or []:
        d = (m.get("start") or "")[:10]
        if not d:
            continue
        if d != last:
            groups.append({"date": d, "label": day_label(d, today), "items": []})
            last = d
        groups[-1]["items"].append(m)
    return groups


def week_stats(items, start=None, end=None):
    """Count and duration of meetings in an inclusive date range (all-day events count but add no hours)."""
    meets = meetings_between(items, start, end) if start and end else list(items or [])
    minutes = timed = all_day = 0
    for m in meets:
        if m.get("all_day"):
            all_day += 1
            continue
        a, b = _parse_dt(m.get("start")), _parse_dt(m.get("end"))
        if a and b and b > a:
            minutes += int((b - a).total_seconds() // 60)
            timed += 1
    hours = round(minutes / 60.0, 1)
    if minutes >= 60:
        label = f"{minutes // 60}h" + (f" {minutes % 60}m" if minutes % 60 else "")
    elif minutes:
        label = f"{minutes}m"
    else:
        label = "0m"
    return {"count": len(meets), "timed": timed, "all_day": all_day, "minutes": minutes, "hours": hours, "hours_label": label}


# ------------------------------------------------------------------ cache + background reader
class Calendar:
    """In-memory cache of meetings, keyed by inclusive date range. refresh() never blocks unless wait=True (tests)."""

    def __init__(self, runner=None, clock=time.time, ttl=CACHE_SECONDS):
        self.runner = runner or run_ps
        self.clock = clock
        self.ttl = ttl
        self._lock = threading.Lock()
        self._slots = {}
        self.running = False
        self.state = {"state": "never"}
        self.items = []
        self.fetched_at = 0.0
        self.days = 0
        self.day = ""
        self.range = None

    def _key(self, start, end):
        return (start.isoformat(), end.isoformat())

    def _slot(self, start, end):
        k = self._key(start, end)
        return self._slots.setdefault(k, {"state": {"state": "never"}, "items": [], "fetched_at": 0.0,
                                          "start": start, "end": end, "day": ""})

    def _slot_fresh(self, slot):
        return (slot and slot["state"].get("state") in ("ok",) + UNAVAILABLE and slot["day"] == dt.date.today().isoformat()
                and self.clock() - slot["fetched_at"] < self.ttl)

    def _covering(self, start, end, fresh_only=True):
        """Exact slot, or a cached wider range that covers it."""
        exact = self._slots.get(self._key(start, end))
        if exact and (not fresh_only or self._slot_fresh(exact)):
            return exact
        cover = None
        for slot in self._slots.values():
            if slot["start"] <= start and slot["end"] >= end and (not fresh_only or self._slot_fresh(slot)):
                if cover is None or (slot["end"] - slot["start"]) < (cover["end"] - cover["start"]):
                    cover = slot
        if cover:
            return cover
        return exact if not fresh_only else None

    def fresh(self, days=None, start=None, end=None):
        s, e = parse_fetch_range(days, start, end)
        return self._covering(s, e, fresh_only=True) is not None

    def refresh(self, settings, force=False, wait=False, start=None, end=None):
        """Start a background read if the cache for this range is stale (or force). Returns True if a read started."""
        if not settings.get("enabled"):
            return False
        s, e = parse_fetch_range(settings.get("days"), start, end)
        if not force and self.fresh(start=s, end=e):
            return False
        if not self._lock.acquire(blocking=False):
            return False
        self.running = True
        th = threading.Thread(target=self._work, args=(s, e), daemon=True)
        th.start()
        if wait:
            th.join()
        return True

    def _work(self, start, end):
        outlook = ""
        if self.runner is run_ps and not os.environ.get("TODO_CAL_FAKE_PS"):
            outlook = wtd_outlook.ensure_running()   # classic Outlook only syncs while it runs; start it (minimized) if it was closed
        started = self.clock()
        try:
            try:
                res = self.runner("fetch", **fetch_env(start, end))
            except Exception:
                res = {"state": "error", "error": "couldn't read the calendar"}
            st = str((res or {}).get("state") or "error")
            status = {"state": st, "checked": dt.datetime.now().replace(microsecond=0).isoformat(), "seconds": round(self.clock() - started, 1)}
            if res.get("error"):
                status["error"] = str(res["error"])[:200]
            if outlook:
                status["outlook"] = outlook
            slot = self._slot(start, end)
            if st == "ok":
                slot["items"] = parse_meetings(res)
                slot["day"] = dt.date.today().isoformat()
            elif st in UNAVAILABLE:
                slot["items"] = []
                slot["day"] = dt.date.today().isoformat()
            # busy / timeout / error: keep the last good list on this slot
            slot["state"] = status
            slot["fetched_at"] = self.clock()
            self.state = status
            self.items = list(slot["items"])
            self.fetched_at = slot["fetched_at"]
            self.days = (end - start).days + 1
            self.day = slot["day"]
            self.range = (start, end)
        finally:
            self.running = False
            self._lock.release()

    def snapshot(self, settings, start=None, end=None):
        s, e = parse_fetch_range(settings.get("days"), start, end)
        st = self.state.get("state", "never")
        if not settings.get("enabled"):
            st = "off"
        slot = None if st == "off" else self._covering(s, e, fresh_only=False)
        if slot and slot["state"].get("state") not in (None, "never"):
            st = "off" if st == "off" else slot["state"].get("state", st)
            items = meetings_between(slot["items"], s, e) if st != "off" else []
            status = dict(slot["state"])
        else:
            items = []
            status = dict(self.state)
        today = dt.date.today()
        todays = meetings_on(items, today)
        week = meetings_between(items, today, today + dt.timedelta(days=7))
        return {"enabled": bool(settings.get("enabled")), "days": settings.get("days", 1), "state": st,
                "available": st not in UNAVAILABLE + ("off",), "known": st != "never",
                "status": status, "items": items, "running": self.running,
                "windows": os.name == "nt", "today": today.isoformat(),
                "from": s.isoformat(), "to": e.isoformat(),
                "today_items": todays, "week_items": week,
                "groups": group_by_day(items, today), "stats": week_stats(items, s, e)}

    def get(self, settings, auto=True, start=None, end=None):
        if auto:
            self.refresh(settings, start=start, end=end)
        return self.snapshot(settings, start=start, end=end)

    def find(self, mid):
        for slot in self._slots.values():
            m = next((x for x in slot["items"] if x["id"] == mid), None)
            if m:
                return m
        return next((m for m in self.items if m["id"] == mid), None)


# ------------------------------------------------------------------ opening a join link
def teams_app_registered():
    """True when the Teams desktop app has registered the msteams: link handler (classic or new Teams)."""
    try:
        import winreg
    except ImportError:
        return False
    for root, path in ((winreg.HKEY_CURRENT_USER, r"Software\Classes\msteams"), (winreg.HKEY_CLASSES_ROOT, "msteams")):
        try:
            with winreg.OpenKey(root, path):
                return True
        except OSError:
            continue
    return False


def launch_target(url, has_teams=None):
    """What actually gets opened: Teams meeting links go straight to the Teams app when it's installed; others as https."""
    url = unwrap(url)
    if not safe_url(url):
        raise CalendarError("that meeting link can't be opened from here")
    if re.match(r"^https://teams\.microsoft\.com/l/", url, re.I):
        if has_teams if has_teams is not None else teams_app_registered():
            return "msteams:" + url[len("https://teams.microsoft.com"):]
    return url


def open_url(target, opener=None):
    if opener:
        return opener(target)
    if os.name == "nt":
        os.startfile(target)   # the normal Windows link handler (Teams app, Zoom app, or your browser)
    else:
        import webbrowser
        webbrowser.open(target)


# ------------------------------------------------------------------ task <-> calendar
def _task(data, task_id):
    t = next((x for x in data.get("tasks", []) if x.get("id") == task_id), None)
    if not t:
        raise CalendarError("that task isn't there any more")
    return t


def appointment_request(data, task_id, start, minutes, reminder):
    """Validate the dialog's fields and return the env vars for the script's create action. No attendees, ever."""
    t = _task(data, task_id)
    if not re.fullmatch(r"[0-9A-Za-z_-]{6,40}", str(task_id)):
        raise CalendarError("this task's id can't be used for the calendar")
    if isinstance(t.get("calendar"), dict) and t["calendar"].get("entry_id"):
        raise CalendarError("this task is already on your calendar. Remove it first to pick a new time.")
    start = str(start or "")
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}", start):
        raise CalendarError("pick a date and a start time")
    try:
        dt.datetime.fromisoformat(start)
    except ValueError:
        raise CalendarError("that date or time isn't valid")
    minutes = _int(minutes, -1)
    if minutes < 5 or minutes > 720:
        raise CalendarError("the length must be between 5 minutes and 12 hours")
    reminder = _int(reminder, -1)
    if reminder not in REMINDER_CHOICES:
        reminder = -1
    lines = [x.strip() for x in str(t.get("title") or "").replace("\r", "").split("\n")]
    subject = (lines[0] if lines else "")[:250] or "Task"
    proj = next((p.get("name") for p in data.get("projects", []) if p.get("id") == t.get("project_id")), "")
    body = "\n".join(x for x in lines[1:] if x)[:1500]
    body = (body + "\n\n" if body else "") + "Added from Work To-Do" + (" (" + proj + ")" if proj else "") + ". Only you have this on your calendar."
    return {"WTD_TASKID": task_id, "WTD_START": start, "WTD_MINUTES": minutes, "WTD_REMINDER": reminder,
            "WTD_SUBJECT": subject, "WTD_BODY": body}


def create_appointment(env, runner=None):
    """Run the script's create action for a validated request. Returns the calendar record to keep on the task."""
    res = (runner or run_ps)("create", **env)
    if res.get("state") != "ok" or not re.fullmatch(r"[0-9A-Fa-f]{20,1024}", str(res.get("entry_id") or "")):
        st = res.get("state")
        if st in UNAVAILABLE:
            raise CalendarError("classic Outlook isn't set up on this PC, so tasks can't go on the calendar")
        if st in ("busy", "timeout"):
            raise CalendarError("Outlook is busy or didn't answer. If it's showing a prompt, answer it, then try again")
        raise CalendarError("Outlook couldn't add it (" + str(res.get("error") or st or "error")[:120] + ")")
    return {"entry_id": res["entry_id"], "start": str(res.get("start") or env["WTD_START"])[:19], "end": str(res.get("end") or "")[:19],
            "minutes": env["WTD_MINUTES"], "reminder": env["WTD_REMINDER"], "added": dt.datetime.now().replace(microsecond=0).isoformat()}


def add_to_calendar(data, task_id, start, minutes, reminder=-1, runner=None):
    """Validate, create the appointment and store it on the task (in data; the caller saves). Returns the calendar record."""
    rec = create_appointment(appointment_request(data, task_id, start, minutes, reminder), runner)
    _task(data, task_id)["calendar"] = rec
    return rec


def delete_appointment(data, task_id, runner=None):
    """Ask the script to delete the appointment this app made for the task. Returns 'deleted', 'gone' or 'unlinked'.
    The script itself refuses anything that isn't an appointment this app created for this task."""
    t = _task(data, task_id)
    c = t.get("calendar") if isinstance(t.get("calendar"), dict) else {}
    if not c.get("entry_id"):
        raise CalendarError("this task isn't on your calendar")
    res = (runner or run_ps)("delete", WTD_ENTRYID=c["entry_id"], WTD_TASKID=task_id)
    st = res.get("state")
    if st == "ok":
        return "deleted"
    if st == "gone":
        return "gone"
    if st == "not_ours":
        return "unlinked"   # not an appointment this app made for this task: leave it alone, just forget the link
    if st in ("busy", "timeout"):
        raise CalendarError("Outlook is busy or didn't answer. Try again in a moment")
    raise CalendarError("Outlook couldn't remove it (" + str(res.get("error") or st or "error")[:120] + ")")


def remove_from_calendar(data, task_id, runner=None):
    """delete_appointment(), then forget the link on the task (in data; the caller saves)."""
    out = delete_appointment(data, task_id, runner)
    _task(data, task_id).pop("calendar", None)
    return out


def meeting_task_title(m, kind):
    when = ""
    s = _parse_dt(m.get("start"))
    if s and not m.get("all_day"):
        when = " (" + s.strftime("%I:%M %p").lstrip("0") + ")"
    prefix = "Prep for" if kind == "prep" else "Follow up on"
    return prefix + ": " + (m.get("subject") or "meeting") + when
