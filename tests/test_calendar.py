"""Outlook calendar tests (fake PowerShell provider with canned JSON; nothing here talks to Outlook or the network).
Run from the repo root:  python -m unittest discover -s tests -v"""
import datetime as dt, importlib.machinery, importlib.util, json, os, re, shutil, sys, tempfile, threading, unittest, urllib.request

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HERE = os.path.dirname(os.path.abspath(__file__))
FAKE = os.path.join(HERE, "fake_outlook_calendar.py")
sys.path.insert(0, ROOT)
import todo_calendar as C

TODAY = dt.date.today().isoformat()


def item(**kw):
    base = {"entry_id": "00FF", "subject": "Sync", "start": TODAY + "T10:00:00", "end": TODAY + "T10:30:00", "location": "",
            "organizer": "", "all_day": False, "busy": 2, "recurring": False, "meeting_status": 3, "response": 3, "online": [], "urls": []}
    base.update(kw)
    return base


class Recorder:
    def __init__(self, answers):
        self.answers, self.calls = answers, []

    def __call__(self, action, **env):
        self.calls.append((action, env))
        a = self.answers.get(action, {"state": "error"})
        return a(env) if callable(a) else dict(a)


class Clock:
    def __init__(self):
        self.t = 1000.0

    def __call__(self):
        return self.t


# ------------------------------------------------------------------ parsing + join links
class JoinLinks(unittest.TestCase):
    def test_teams_from_body_link(self):
        u, p = C.find_join_url([], ["Join the meeting now <https://teams.microsoft.com/l/meetup-join/19%3ameeting_x%40thread.v2/0?context=%7b%22Tid%22%7d>"])
        self.assertEqual(p, "teams")
        self.assertTrue(u.startswith("https://teams.microsoft.com/l/meetup-join/19%3ameeting_x"))
        self.assertFalse(u.endswith(">"))

    def test_teams_short_link(self):
        self.assertEqual(C.find_join_url([], ["Meeting ID https://teams.microsoft.com/meet/2345678?p=abc"])[1], "teams")

    def test_zoom(self):
        u, p = C.find_join_url([], ["Join Zoom Meeting https://us02web.zoom.us/j/81234567890?pwd=abc123."])
        self.assertEqual((u, p), ("https://us02web.zoom.us/j/81234567890?pwd=abc123", "zoom"))

    def test_meet(self):
        u, p = C.find_join_url([], ["meet.google.com link: https://meet.google.com/abc-defg-hij"])
        self.assertEqual((u, p), ("https://meet.google.com/abc-defg-hij", "meet"))

    def test_webex(self):
        self.assertEqual(C.find_join_url([], ["https://acme.webex.com/meet/jdoe"])[1], "webex")
        self.assertEqual(C.find_join_url([], ["https://acme.webex.com/acme/j.php?MTID=m123"])[1], "webex")

    def test_safelinks_unwrapped(self):
        wrapped = "https://nam02.safelinks.protection.outlook.com/?url=https%3A%2F%2Fus06web.zoom.us%2Fj%2F123456789%3Fpwd%3Dx&data=05%7C01"
        self.assertEqual(C.find_join_url([], [wrapped]), ("https://us06web.zoom.us/j/123456789?pwd=x", "zoom"))

    def test_online_field_wins_and_unknown_https_online_link_is_kept(self):
        self.assertEqual(C.find_join_url(["https://teams.microsoft.com/l/meetup-join/abc"], ["https://zoom.us/j/1"])[1], "teams")
        self.assertEqual(C.find_join_url(["https://video.example.org/room/42"], []), ("https://video.example.org/room/42", "link"))

    def test_no_link_and_unsafe_links(self):
        self.assertEqual(C.find_join_url([], ["Room 4, bring slides", "http://zoom.us/j/1"]), ("", ""))
        self.assertEqual(C.find_join_url(["javascript:alert(1)"], []), ("", ""))
        self.assertFalse(C.safe_url("https://zoom.us/j/1\" onclick=x"))

    def test_lookalike_hosts_are_not_join_links(self):
        self.assertIsNone(C.classify_url("https://teams.microsoft.com.evil.example/l/meetup-join/x"))
        self.assertIsNone(C.classify_url("https://evil.example/zoom.us/j/1"))


class Parsing(unittest.TestCase):
    def test_parse_fields_and_skips(self):
        res = {"state": "ok", "items": [
            item(subject="Standup", start=TODAY + "T09:00:00", end=TODAY + "T11:00:00", recurring=True, organizer="Sam",
                 urls=["https://teams.microsoft.com/l/meetup-join/abc"], location="Microsoft Teams Meeting"),
            item(subject="Lunch", busy=0),                                     # free: skipped
            item(subject="Declined thing", response=4),                        # declined: skipped
            item(subject="Gone", meeting_status=5),                            # canceled: skipped
            item(subject="Canceled: old", meeting_status=1),                   # canceled by subject: skipped
            item(subject="Holiday", all_day=True, start=TODAY + "T00:00:00", end=TODAY + "T00:00:00"),
            item(subject="Review", start=TODAY + "T15:00:00", end=TODAY + "T16:00:00", location="Room 2", busy=1),
        ]}
        out = C.parse_meetings(res)
        self.assertEqual([m["subject"] for m in out], ["Holiday", "Standup", "Review"])   # all-day first, then by start
        st = out[1]
        self.assertEqual((st["start"], st["end"], st["provider"], st["provider_name"]), (TODAY + "T09:00:00", TODAY + "T11:00:00", "teams", "Teams"))
        self.assertTrue(st["recurring"])
        self.assertEqual(st["organizer"], "Sam")
        self.assertNotIn("entry_id", st)   # the window never gets EntryIDs
        self.assertTrue(out[0]["all_day"])
        self.assertEqual((out[2]["location"], out[2]["busy"], out[2]["tentative"], out[2]["join_url"]), ("Room 2", "tentative", True, ""))
        self.assertEqual(len({m["id"] for m in out}), 3)

    def test_single_item_dict_and_junk(self):
        self.assertEqual(len(C.parse_meetings({"items": item()})), 1)
        self.assertEqual(C.parse_meetings({"items": [None, "x", item(start="not a date")]}), [])
        self.assertEqual(C.parse_meetings({}), [])

    def test_settings(self):
        self.assertEqual(C.cal_settings({}), {"enabled": True, "days": 1})
        self.assertEqual(C.cal_settings({"settings": {"calendar": {"enabled": False, "days": 5}}}), {"enabled": False, "days": 5})
        self.assertEqual(C.cal_settings({"settings": {"calendar": {"days": 99}}})["days"], 1)
        self.assertEqual(C.clean_settings({"enabled": True, "days": 3, "evil": 1}), {"enabled": True, "days": 3})


# ------------------------------------------------------------------ cache + availability
class Cache(unittest.TestCase):
    def setUp(self):
        self.clock = Clock()
        self.r = Recorder({"fetch": {"state": "ok", "items": [item(subject="A")]}})
        self.cal = C.Calendar(runner=self.r, clock=self.clock)
        self.cfg = {"enabled": True, "days": 1}

    def test_cached_for_five_minutes(self):
        self.assertTrue(self.cal.refresh(self.cfg, wait=True))
        self.assertFalse(self.cal.refresh(self.cfg, wait=True))
        self.clock.t += 299
        self.cal.get(self.cfg)
        self.assertEqual(len(self.r.calls), 1)
        self.clock.t += 2
        self.assertTrue(self.cal.refresh(self.cfg, wait=True))
        self.assertEqual(len(self.r.calls), 2)
        self.assertEqual(self.r.calls[0][0], "fetch")
        self.assertEqual(self.r.calls[0][1]["WTD_DAYS"], "1")
        self.assertEqual(self.r.calls[0][1]["WTD_FROM"], TODAY)
        self.assertEqual(self.r.calls[0][1]["WTD_TO"], TODAY)

    def test_force_and_days_change_refetch(self):
        self.cal.refresh(self.cfg, wait=True)
        self.assertTrue(self.cal.refresh(self.cfg, force=True, wait=True))
        self.assertTrue(self.cal.refresh({"enabled": True, "days": 3}, wait=True))
        self.assertEqual(self.r.calls[-1][0], "fetch")
        self.assertEqual(self.r.calls[-1][1]["WTD_DAYS"], "3")
        self.assertEqual(self.r.calls[-1][1]["WTD_FROM"], TODAY)
        self.assertEqual(self.r.calls[-1][1]["WTD_TO"], (dt.date.today() + dt.timedelta(days=2)).isoformat())

    def test_busy_keeps_last_list(self):
        self.cal.refresh(self.cfg, wait=True)
        self.r.answers["fetch"] = {"state": "timeout"}
        self.cal.refresh(self.cfg, force=True, wait=True)
        snap = self.cal.snapshot(self.cfg)
        self.assertEqual((snap["state"], snap["available"], [m["subject"] for m in snap["items"]]), ("timeout", True, ["A"]))

    def test_unavailable_hides(self):
        for st in ("not_installed", "no_profile", "not_windows"):
            cal = C.Calendar(runner=Recorder({"fetch": {"state": st}}), clock=self.clock)
            cal.refresh(self.cfg, wait=True)
            snap = cal.snapshot(self.cfg)
            self.assertEqual((snap["available"], snap["known"], snap["items"]), (False, True, []), st)

    def test_off_does_nothing(self):
        off = {"enabled": False, "days": 1}
        self.assertFalse(self.cal.refresh(off, wait=True))
        self.assertEqual(self.r.calls, [])
        self.assertEqual(self.cal.snapshot(off)["state"], "off")
        self.assertFalse(self.cal.snapshot(off)["available"])

    def test_refresh_does_not_block(self):
        gate = threading.Event()

        def slow(action, **env):
            gate.wait(5)
            return {"state": "ok", "items": []}
        cal = C.Calendar(runner=slow, clock=self.clock)
        self.assertTrue(cal.refresh(self.cfg))          # returns at once
        self.assertTrue(cal.snapshot(self.cfg)["running"])
        self.assertFalse(cal.refresh(self.cfg, force=True))   # one read at a time
        gate.set()
        for _ in range(100):
            if not cal.running:
                break
            threading.Event().wait(0.02)
        self.assertEqual(cal.snapshot(self.cfg)["state"], "ok")

    def test_runner_crash_is_soft(self):
        def boom(action, **env):
            raise RuntimeError("x")
        cal = C.Calendar(runner=boom, clock=self.clock)
        cal.refresh(self.cfg, wait=True)
        self.assertEqual(cal.snapshot(self.cfg)["state"], "error")

    def test_run_ps_not_windows_without_fake(self):
        old = os.environ.pop("TODO_CAL_FAKE_PS", None)
        try:
            if os.name != "nt":
                self.assertEqual(C.run_ps("fetch"), {"state": "not_windows"})
        finally:
            if old:
                os.environ["TODO_CAL_FAKE_PS"] = old


# ------------------------------------------------------------------ task -> calendar
def sample_data():
    return {"projects": [{"id": "p1", "name": "Work"}], "notes": [],
            "tasks": [{"id": "a" * 32, "project_id": "p1", "title": "Write the report\nInclude Q3 numbers", "priority": "normal", "due": TODAY,
                       "due_time": "", "done": False, "created": TODAY + "T08:00:00", "completed": ""}]}


class Appointments(unittest.TestCase):
    def test_create_saves_with_no_recipients(self):
        r = Recorder({"create": {"state": "ok", "entry_id": "00" * 30, "start": TODAY + "T14:00:00", "end": TODAY + "T14:30:00"}})
        d = sample_data()
        rec = C.add_to_calendar(d, "a" * 32, TODAY + "T14:00", 30, 15, runner=r)
        self.assertEqual(len(r.calls), 1)
        action, env = r.calls[0]
        self.assertEqual(action, "create")
        self.assertEqual(set(env), {"WTD_TASKID", "WTD_START", "WTD_MINUTES", "WTD_REMINDER", "WTD_SUBJECT", "WTD_BODY"})   # nothing about attendees
        self.assertEqual((env["WTD_SUBJECT"], env["WTD_MINUTES"], env["WTD_REMINDER"]), ("Write the report", 30, 15))
        self.assertIn("Include Q3 numbers", env["WTD_BODY"])
        self.assertFalse([k for k in env if re.search(r"(?i)recip|attend|_TO$|_CC$|BCC", k)])
        self.assertNotIn("@", json.dumps(env))
        self.assertEqual(d["tasks"][0]["calendar"]["entry_id"], "00" * 30)
        self.assertEqual(rec["end"], TODAY + "T14:30:00")

    def test_validation(self):
        d = sample_data()
        r = Recorder({})
        for args in ((TODAY, 30, 0), (TODAY + "T25:00", 30, 0), (TODAY + "T10:00", 2, 0), (TODAY + "T10:00", 9999, 0)):
            with self.assertRaises(C.CalendarError):
                C.add_to_calendar(d, "a" * 32, *args, runner=r)
        with self.assertRaises(C.CalendarError):
            C.add_to_calendar(d, "nope", TODAY + "T10:00", 30, runner=r)
        self.assertEqual(r.calls, [])   # Outlook is never called for a bad request
        self.assertEqual(C.appointment_request(d, "a" * 32, TODAY + "T10:00", 30, 7)["WTD_REMINDER"], -1)   # odd reminder -> none

    def test_already_on_calendar(self):
        d = sample_data()
        d["tasks"][0]["calendar"] = {"entry_id": "00" * 30}
        with self.assertRaises(C.CalendarError):
            C.add_to_calendar(d, "a" * 32, TODAY + "T10:00", 30, runner=Recorder({}))

    def test_outlook_failure_stores_nothing(self):
        d = sample_data()
        for st in ("busy", "not_installed", "error"):
            with self.assertRaises(C.CalendarError):
                C.add_to_calendar(d, "a" * 32, TODAY + "T10:00", 30, runner=Recorder({"create": {"state": st}}))
        self.assertNotIn("calendar", d["tasks"][0])

    def test_remove(self):
        for st, want in (("ok", "deleted"), ("gone", "gone"), ("not_ours", "unlinked")):
            d = sample_data()
            d["tasks"][0]["calendar"] = {"entry_id": "AB" * 20}
            r = Recorder({"delete": {"state": st}})
            self.assertEqual(C.remove_from_calendar(d, "a" * 32, runner=r), want)
            self.assertEqual(r.calls, [("delete", {"WTD_ENTRYID": "AB" * 20, "WTD_TASKID": "a" * 32})])
            self.assertNotIn("calendar", d["tasks"][0])
        d = sample_data()
        d["tasks"][0]["calendar"] = {"entry_id": "AB" * 20}
        with self.assertRaises(C.CalendarError):
            C.remove_from_calendar(d, "a" * 32, runner=Recorder({"delete": {"state": "busy"}}))
        self.assertIn("calendar", d["tasks"][0])   # kept so you can try again

    def test_script_only_saves_never_sends(self):
        ps = open(os.path.join(ROOT, "outlook_calendar.ps1"), encoding="utf-8").read()
        code = "\n".join(l.split("#")[0] for l in ps.splitlines())   # ignore comments
        self.assertNotRegex(code, r"(?i)\.Send\s*\(")
        self.assertNotRegex(code, r"(?i)Recipients\.Add|\.RequiredAttendees|\.OptionalAttendees|\.Resources\s*=|\.Respond\s*\(|ForwardAsVcal")
        self.assertRegex(code, r"CreateItem\(1\)")
        self.assertRegex(code, r"\$ap\.MeetingStatus = 0")
        self.assertRegex(code, r"\$ap\.Save\(\)")
        self.assertEqual(len(re.findall(r"\.Delete\(\)", code)), 1)   # only in the delete action, after Find-Mine
        self.assertIn("Recipients.Count -ne 0", code)
        self.assertFalse(re.search(r"[^\x00-\x7f]", ps), "PowerShell 5.1 needs ASCII")

    def test_launch_target(self):
        t = "https://teams.microsoft.com/l/meetup-join/19%3ameeting_x/0?context=%7b%7d"
        self.assertEqual(C.launch_target(t, has_teams=True), "msteams:/l/meetup-join/19%3ameeting_x/0?context=%7b%7d")
        self.assertEqual(C.launch_target(t, has_teams=False), t)
        self.assertEqual(C.launch_target("https://zoom.us/j/1", has_teams=True), "https://zoom.us/j/1")
        with self.assertRaises(C.CalendarError):
            C.launch_target("file:///C:/Windows/System32/calc.exe")
        opened = []
        C.open_url("https://zoom.us/j/1", opener=opened.append)
        self.assertEqual(opened, ["https://zoom.us/j/1"])


# ------------------------------------------------------------------ the app (todo.pyw) with the fake provider
def load_app(tmp):
    os.environ.update(TODO_DATA=os.path.join(tmp, "todo-data.json"), WORKTODO_DATA_DIR=tmp, TODO_NO_WINDOW="1",
                      TODO_CAL_FAKE_PS=FAKE, FAKE_CAL_LOG=os.path.join(tmp, "calls.jsonl"), TODO_EMAIL_CACHE=os.path.join(tmp, "email-cache.json"))
    os.environ.pop("FAKE_CAL_STATE", None)
    name = "todo_app_%d" % id(tmp)
    loader = importlib.machinery.SourceFileLoader(name, os.path.join(ROOT, "todo.pyw"))
    spec = importlib.util.spec_from_loader(name, loader)
    mod = importlib.util.module_from_spec(spec)
    loader.exec_module(mod)
    return mod


class App(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.app = load_app(self.tmp)
        self.app.save_data(sample_data())

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)
        os.environ.pop("FAKE_CAL_STATE", None)

    def calls(self):
        try:
            return [json.loads(l) for l in open(os.path.join(self.tmp, "calls.jsonl"), encoding="utf-8")]
        except OSError:
            return []

    def test_state_through_fake_powershell(self):
        s, e = C.primary_range()
        self.app._cal.refresh(self.app._cal_cfg(), start=s, end=e, wait=True)
        st = self.app.calendar_state()
        self.assertTrue(st["available"])
        self.assertEqual([m["subject"] for m in st["today_items"]], ["Team standup", "Budget review"])   # canceled one skipped
        self.assertEqual(st["today_items"][0]["provider"], "teams")
        env0 = self.calls()[0]["env"]
        self.assertEqual(env0["WTD_FROM"], s.isoformat())
        self.assertEqual(env0["WTD_TO"], e.isoformat())
        # no meeting subjects on disk
        for f in os.listdir(self.tmp):
            if f.endswith(".json"):
                self.assertNotIn("standup", open(os.path.join(self.tmp, f), encoding="utf-8").read().lower(), f)

    def test_unavailable_outlook(self):
        os.environ["FAKE_CAL_STATE"] = "not_installed"
        self.app._cal.refresh(self.app._cal_cfg(), wait=True)
        st = self.app.calendar_state()
        self.assertEqual((st["available"], st["items"]), (False, []))
        with self.assertRaises(self.app.todo_calendar.CalendarError):
            self.app.calendar_add({"task_id": "a" * 32, "start": TODAY + "T10:00", "minutes": 30, "reminder": 15, "confirm": True})
        self.assertNotIn("calendar", self.app.load_data()["tasks"][0])

    def test_add_as_task(self):
        s, e = C.primary_range()
        self.app._cal.refresh(self.app._cal_cfg(), start=s, end=e, wait=True)
        m = self.app.calendar_state()["today_items"][1]
        title = self.app.todo_calendar.meeting_task_title(m, "prep")
        self.assertEqual(title, "Prep for: Budget review (3:00 PM)")
        out = self.app.calendar_task({"meeting_id": m["id"], "action": {"type": "add_task", "title": title, "project_id": "p1",
                                                                          "priority": "normal", "due": TODAY, "due_time": "14:45"}})
        t = next(x for x in self.app.load_data()["tasks"] if x["id"] == out["task_id"])
        self.assertEqual((t["title"], t["due"], t["due_time"], t["source"], t["meeting"]["subject"]), (title, TODAY, "14:45", "calendar", "Budget review"))
        with self.assertRaises(self.app.todo_calendar.CalendarError):
            self.app.calendar_task({"action": {"type": "mark_done", "task_id": "a" * 32}})

    def test_add_and_remove_appointment(self):
        with self.assertRaises(self.app.todo_calendar.CalendarError):   # the confirm step is required
            self.app.calendar_add({"task_id": "a" * 32, "start": TODAY + "T10:00", "minutes": 30})
        out = self.app.calendar_add({"task_id": "a" * 32, "start": TODAY + "T10:00", "minutes": 30, "reminder": 15, "confirm": True})
        c = self.app.load_data()["tasks"][0]["calendar"]
        self.assertEqual((c["start"], c["end"], c["minutes"]), (TODAY + "T10:00:00", TODAY + "T10:30:00", 30))
        self.assertEqual(out["data"]["tasks"][0]["calendar"]["entry_id"], c["entry_id"])
        creates = [x for x in self.calls() if x["action"] == "create"]
        self.assertEqual(len(creates), 1)
        self.assertFalse([k for k in creates[0]["env"] if re.search(r"(?i)recip|attend|_TO$|_CC$", k)])
        out = self.app.calendar_remove({"task_id": "a" * 32, "confirm": True})
        self.assertEqual(out["result"], "deleted")
        self.assertNotIn("calendar", self.app.load_data()["tasks"][0])
        dels = [x for x in self.calls() if x["action"] == "delete"]
        self.assertEqual((dels[0]["env"]["WTD_ENTRYID"], dels[0]["env"]["WTD_TASKID"]), (c["entry_id"], "a" * 32))

    def test_settings_are_cleaned(self):
        s = self.app.clean_settings({"calendar": {"enabled": False, "days": 3, "x": 1}})
        self.assertEqual(s["calendar"], {"enabled": False, "days": 3})


class Http(unittest.TestCase):
    """Starts the real server on a spare port (no window) and talks to it like the window does."""

    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp()
        import socket
        s = socket.socket(); s.bind(("127.0.0.1", 0)); port = s.getsockname()[1]; s.close()
        os.environ["TODO_PORT"] = str(port)
        cls.app = load_app(cls.tmp)
        d = sample_data(); d["settings"] = {"profile": {"setup_done": True}}
        cls.app.save_data(d)
        cls.srv = cls.app.ThreadingHTTPServer(("127.0.0.1", port), cls.app.Handler)
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()
        cls.base = "http://127.0.0.1:%d" % port

    @classmethod
    def tearDownClass(cls):
        cls.srv.shutdown()
        os.environ.pop("TODO_PORT", None)
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def req(self, path, body=None, headers=None):
        h = {"Host": self.base[7:]}
        if body is not None:
            h.update({"X-WorkTodo": "1", "Content-Type": "application/json"})
        h.update(headers or {})
        r = urllib.request.Request(self.base + path, data=None if body is None else json.dumps(body).encode(), headers=h, method="POST" if body is not None else "GET")
        try:
            with urllib.request.urlopen(r, timeout=10) as resp:
                return resp.status, json.loads(resp.read() or b"{}")
        except urllib.error.HTTPError as e:
            return e.code, json.loads(e.read() or b"{}")

    def test_get_returns_at_once_then_fills(self):
        code, st = self.req("/api/calendar")
        self.assertEqual(code, 200)
        for _ in range(100):
            if st.get("known") and not st.get("running"):
                break
            threading.Event().wait(0.05)
            code, st = self.req("/api/calendar")
        self.assertTrue(st["available"])
        self.assertGreaterEqual(len(st["items"]), 2)
        self.assertEqual([m["subject"] for m in st["today_items"]], ["Team standup", "Budget review"])
        self.assertIn("from", st)
        self.assertIn("stats", st)

    def test_post_needs_header_and_html_has_card(self):
        r = urllib.request.Request(self.base + "/api/calendar/refresh", data=b"{}", headers={"Host": self.base[7:]}, method="POST")
        with self.assertRaises(urllib.error.HTTPError) as cm:
            urllib.request.urlopen(r, timeout=5)
        self.assertEqual(cm.exception.code, 403)
        with urllib.request.urlopen(urllib.request.Request(self.base + "/", headers={"Host": self.base[7:]}), timeout=5) as resp:
            html = resp.read().decode()
        self.assertIn("Today's meetings", html)
        self.assertIn('id="sCalSec"', html)
        self.assertIn("v8.2.1", html)

    def test_join_unknown_meeting(self):
        code, j = self.req("/api/calendar/join", {"id": "nope"})
        self.assertEqual(code, 400)
        self.assertIn("join link", j["error"])


# ------------------------------------------------------------------ ranges, grouping, weekly stats
class Ranges(unittest.TestCase):
    def test_parse_fetch_range(self):
        t = dt.date(2026, 11, 18)  # Wednesday
        self.assertEqual(C.parse_fetch_range(1, today=t), (t, t))
        self.assertEqual(C.parse_fetch_range(7, today=t), (t, t + dt.timedelta(days=6)))
        self.assertEqual(C.parse_fetch_range(start="2026-11-16", end="2026-11-22"), (dt.date(2026, 11, 16), dt.date(2026, 11, 22)))
        self.assertEqual(C.parse_fetch_range(start="2026-11-22", end="2026-11-16")[0], dt.date(2026, 11, 16))  # swapped
        s, e = C.parse_fetch_range(start="2026-11-01", end="2026-11-30")
        self.assertEqual((e - s).days, 13)  # capped at 14 inclusive
        self.assertEqual(C.parse_fetch_range(99, today=t)[1], t + dt.timedelta(days=13))
        self.assertEqual(C.fetch_env(t, t + dt.timedelta(days=6)),
                         {"WTD_FROM": "2026-11-18", "WTD_TO": "2026-11-24", "WTD_DAYS": "7"})

    def test_primary_and_week_bounds(self):
        wed = dt.date(2026, 11, 18)
        mon, end = C.primary_range(wed)
        self.assertEqual(mon, dt.date(2026, 11, 16))  # Monday
        self.assertEqual(end, dt.date(2026, 11, 25))  # today + 7
        self.assertEqual(C.week_bounds(0, wed), (dt.date(2026, 11, 16), dt.date(2026, 11, 22)))
        self.assertEqual(C.week_bounds(-1, wed), (dt.date(2026, 11, 9), dt.date(2026, 11, 15)))


class Grouping(unittest.TestCase):
    def test_parse_meetings_multi_day_sort(self):
        tm = (dt.date.today() + dt.timedelta(days=1)).isoformat()
        tw = (dt.date.today() + dt.timedelta(days=2)).isoformat()
        res = {"state": "ok", "items": [
            item(subject="Later standup", start=tw + "T09:00:00", end=tw + "T09:30:00"),
            item(subject="Today review", start=TODAY + "T15:00:00", end=TODAY + "T16:00:00"),
            item(subject="Tomorrow plan", start=tm + "T10:00:00", end=tm + "T11:00:00",
                 urls=["https://meet.google.com/abc-defg-hij"]),
            item(subject="Holiday", all_day=True, start=TODAY + "T00:00:00", end=TODAY + "T00:00:00"),
        ]}
        out = C.parse_meetings(res)
        self.assertEqual([m["subject"] for m in out], ["Holiday", "Today review", "Tomorrow plan", "Later standup"])
        self.assertEqual(out[2]["provider"], "meet")

    def test_group_by_day(self):
        tm = (dt.date.today() + dt.timedelta(days=1)).isoformat()
        items = C.parse_meetings({"items": [
            item(subject="A", start=TODAY + "T09:00:00", end=TODAY + "T10:00:00"),
            item(subject="B", start=TODAY + "T15:00:00", end=TODAY + "T16:00:00"),
            item(subject="C", start=tm + "T10:00:00", end=tm + "T11:00:00"),
        ]})
        g = C.group_by_day(items)
        self.assertEqual([x["date"] for x in g], [TODAY, tm])
        self.assertEqual(g[0]["label"], "Today")
        self.assertEqual(g[1]["label"], "Tomorrow")
        self.assertEqual([m["subject"] for m in g[0]["items"]], ["A", "B"])
        self.assertEqual([m["subject"] for m in g[1]["items"]], ["C"])

    def test_meetings_on_and_between(self):
        tm = dt.date.today() + dt.timedelta(days=1)
        items = C.parse_meetings({"items": [
            item(subject="Today", start=TODAY + "T09:00:00", end=TODAY + "T11:00:00"),
            item(subject="Tomorrow", start=tm.isoformat() + "T10:00:00", end=tm.isoformat() + "T11:00:00"),
        ]})
        self.assertEqual([m["subject"] for m in C.meetings_on(items)], ["Today"])
        week = C.meetings_between(items, dt.date.today(), tm)
        self.assertEqual([m["subject"] for m in week], ["Today", "Tomorrow"])
        self.assertEqual(C.meetings_between(items, tm, tm)[0]["subject"], "Tomorrow")


class WeeklyStats(unittest.TestCase):
    def test_hours_count_and_all_day(self):
        tm = (dt.date.today() + dt.timedelta(days=1)).isoformat()
        items = C.parse_meetings({"items": [
            item(subject="Standup", start=TODAY + "T09:00:00", end=TODAY + "T11:00:00"),          # 120 min
            item(subject="Review", start=TODAY + "T15:00:00", end=TODAY + "T16:00:00"),          # 60 min
            item(subject="Plan", start=tm + "T10:00:00", end=tm + "T10:30:00"),                  # 30 min
            item(subject="Offsite", all_day=True, start=tm + "T00:00:00", end=tm + "T00:00:00"), # 0 min
        ]})
        st = C.week_stats(items, dt.date.today(), dt.date.today() + dt.timedelta(days=7))
        self.assertEqual(st["count"], 4)
        self.assertEqual(st["timed"], 3)
        self.assertEqual(st["all_day"], 1)
        self.assertEqual(st["minutes"], 210)
        self.assertEqual(st["hours"], 3.5)
        self.assertEqual(st["hours_label"], "3h 30m")
        today_only = C.week_stats(items, dt.date.today(), dt.date.today())
        self.assertEqual((today_only["count"], today_only["minutes"]), (2, 180))


class CachePerRange(unittest.TestCase):
    def setUp(self):
        self.clock = Clock()
        def answer(env):
            day = env.get("WTD_FROM") or TODAY
            return {"state": "ok", "items": [item(subject="On " + day, start=day + "T10:00:00", end=day + "T11:00:00")]}
        self.r = Recorder({"fetch": answer})
        self.cal = C.Calendar(runner=self.r, clock=self.clock)
        self.cfg = {"enabled": True, "days": 1}

    def test_ranges_are_cached_separately(self):
        self.assertTrue(self.cal.refresh(self.cfg, wait=True))  # today only
        week_end = dt.date.today() + dt.timedelta(days=6)
        self.assertTrue(self.cal.refresh(self.cfg, start=dt.date.today(), end=week_end, wait=True))
        self.assertEqual(len(self.r.calls), 2)
        self.assertFalse(self.cal.refresh(self.cfg, wait=True))  # today still fresh
        self.assertFalse(self.cal.refresh(self.cfg, start=dt.date.today(), end=week_end, wait=True))
        self.assertEqual(len(self.r.calls), 2)
        today_snap = self.cal.snapshot(self.cfg)
        self.assertEqual([m["subject"] for m in today_snap["items"]], ["On " + TODAY])
        week_snap = self.cal.snapshot(self.cfg, start=dt.date.today(), end=week_end)
        self.assertEqual(week_snap["from"], TODAY)
        self.assertEqual(week_snap["to"], week_end.isoformat())
        self.assertEqual(week_snap["items"][0]["subject"], "On " + TODAY)

    def test_wider_fresh_range_covers_a_subset(self):
        week_end = dt.date.today() + dt.timedelta(days=6)
        self.assertTrue(self.cal.refresh(self.cfg, start=dt.date.today(), end=week_end, wait=True))
        self.assertEqual(len(self.r.calls), 1)
        self.assertTrue(self.cal.fresh(start=dt.date.today(), end=dt.date.today()))
        self.assertFalse(self.cal.refresh(self.cfg, wait=True))  # today is covered
        self.assertEqual(len(self.r.calls), 1)
        snap = self.cal.snapshot(self.cfg)  # days=1 -> today only, filtered from the week cache
        self.assertEqual(snap["from"], TODAY)
        self.assertEqual(snap["to"], TODAY)

    def test_stale_range_refetches_only_that_range(self):
        week_end = dt.date.today() + dt.timedelta(days=6)
        self.cal.refresh(self.cfg, wait=True)
        self.cal.refresh(self.cfg, start=dt.date.today(), end=week_end, wait=True)
        self.clock.t += 301
        self.assertTrue(self.cal.refresh(self.cfg, wait=True))
        self.assertEqual(len(self.r.calls), 3)
        self.assertEqual(self.r.calls[-1][1]["WTD_TO"], TODAY)


class ReviewMeetings(unittest.TestCase):
    def test_app_review_includes_meeting_stats(self):
        tmp = tempfile.mkdtemp()
        try:
            app = load_app(tmp)
            d = sample_data()
            d["tasks"][0]["done"] = True
            d["tasks"][0]["completed"] = TODAY + "T12:00:00"
            d["tasks"].append({"id": "b" * 32, "project_id": "p1", "title": "Still open", "priority": "normal",
                               "due": (dt.date.today() - dt.timedelta(days=1)).isoformat(), "due_time": "", "done": False,
                               "created": TODAY + "T08:00:00", "completed": ""})
            d["focus_log"] = [{"start": TODAY + "T09:00:00", "minutes": 45, "project_id": "p1", "task_id": "a" * 32}]
            app.save_data(d)
            mon, sun = C.week_bounds(0)
            app._cal.refresh(app._cal_cfg(), start=mon, end=sun, wait=True)
            meets = app.calendar_state(mon.isoformat(), sun.isoformat())["items"]
            ctx = app.review_context(app.load_data(), mon.isoformat(), sun.isoformat(), meetings=meets)
            self.assertGreaterEqual(ctx["meeting_count"], 2)
            self.assertGreaterEqual(ctx["meeting_minutes"], 180)  # 09-11 + 15-16 today
            self.assertIn("focus_total", ctx)
            self.assertEqual(ctx["focus_total"], 45)
            rec = app.local_review(ctx)
            blob = " ".join([rec["headline"]] + rec["wins"] + rec["slipped"] + rec["next"])
            self.assertRegex(blob, r"(?i)meeting")
            self.assertTrue(any("h" in w or "m" in w for w in rec["wins"]))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)



if __name__ == "__main__":
    unittest.main()
