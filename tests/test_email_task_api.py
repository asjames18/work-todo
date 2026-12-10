"""8.2.2 tests: Open email on tasks, POST /api/tasks, and the stale-bytecode fix. No real Outlook, no network, no PowerShell.
Run from the repo root:  python -m unittest discover -s tests -v"""
import datetime as dt, json, os, py_compile, re, shutil, socket, subprocess, sys, tempfile, threading, time, unittest, urllib.error, urllib.request, zipfile
from unittest import mock

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)
sys.path.insert(0, HERE)
import test_calendar as T
import wtd_update

TODAY = dt.date.today().isoformat()
ENTRY = "00AB" * 12
STORE = "11CD" * 12


def cache_item(**kw):
    it = {"id": "0a1b2c3d4e5f6071", "entry_id": ENTRY, "store_id": STORE, "subject": "Budget review follow-up", "sender": "Dana Lee",
          "sender_email": "dana@example.org", "received": TODAY + "T09:15:00", "preview": "Please send the numbers", "why": "to_me"}
    it.update(kw)
    return it


class AppCase(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.app = T.load_app(self.tmp)
        self.app.save_data(T.sample_data())

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def put_cache(self, *items):
        self.app.todo_email.save_cache({"items": list(items), "status": {"state": "ok"}, "me": {}})


# ------------------------------------------------------------------ Open email
class OpenEmail(AppCase):
    def add_from_email(self, it):
        self.put_cache(it)
        act = {"type": "add_task", "title": "Send the numbers to Dana", "project_id": "p1", "priority": "high", "due": TODAY, "due_time": ""}
        out = self.app.email_add({"email_id": it["id"], "action": act})
        return next(t for t in self.app.load_data()["tasks"] if t["id"] == out["task_id"])

    def test_task_from_email_stores_the_outlook_ids_and_fallbacks(self):
        t = self.add_from_email(cache_item())
        self.assertEqual(t["source"], "email")
        self.assertEqual(t["email_ref"], {"entry_id": ENTRY, "store_id": STORE, "subject": "Budget review follow-up", "sender": "Dana Lee",
                                          "sender_email": "dana@example.org", "received": TODAY + "T09:15:00"})

    def test_pasted_email_without_outlook_id_has_no_ref(self):
        t = self.add_from_email(cache_item(entry_id="", store_id=""))
        self.assertNotIn("email_ref", t)

    def test_open_runs_the_open_action_with_ids_and_search_fallback(self):
        t = self.add_from_email(cache_item())
        with mock.patch.object(self.app.todo_email, "run_outlook", return_value={"state": "ok", "via": "id"}) as run:
            self.assertEqual(self.app.email_open_task(t["id"]), {"ok": True, "via": "id"})
        run.assert_called_once_with("open", WTD_ENTRYID=ENTRY, WTD_STOREID=STORE, WTD_SUBJECT="Budget review follow-up",
                                    WTD_RECEIVED=TODAY + "T09:15:00", WTD_SENDER="Dana Lee")

    def test_old_task_uses_the_cached_inbox_and_remembers_the_link(self):
        d = self.app.load_data()
        d["tasks"][0].update(source="email", email_id=cache_item()["id"])
        self.app.save_data(d)
        self.put_cache(cache_item())
        with mock.patch.object(self.app.todo_email, "run_outlook", return_value={"state": "ok", "via": "id"}):
            self.app.email_open_task("a" * 32)
        self.assertEqual(self.app.load_data()["tasks"][0]["email_ref"]["entry_id"], ENTRY)

    def test_old_task_with_nothing_to_go_on_says_so_and_opens_nothing(self):
        d = self.app.load_data()
        d["tasks"][0].update(source="email", email_id="9f9f9f9f9f9f9f9f")
        self.app.save_data(d)
        self.put_cache()
        with mock.patch.object(self.app.todo_email, "run_outlook", side_effect=AssertionError("must not run")):
            with self.assertRaises(self.app.todo_email.EmailError) as cm:
                self.app.email_open_task("a" * 32)
        self.assertIn("no saved link", str(cm.exception))
        with self.assertRaises(self.app.todo_email.EmailError):
            self.app.email_open_task("missing")

    def test_not_found_and_failure_messages(self):
        t = self.add_from_email(cache_item())
        for state, text in (("not_found", "couldn't find that email"), ("timeout", "couldn't open it (timeout)")):
            with mock.patch.object(self.app.todo_email, "run_outlook", return_value={"state": state}):
                with self.assertRaises(self.app.todo_email.EmailError) as cm:
                    self.app.email_open_task(t["id"])
            self.assertIn(text, str(cm.exception))

    def test_email_view_open_also_passes_the_store(self):
        self.put_cache(cache_item())
        with mock.patch.object(self.app.todo_email, "run_outlook", return_value={"state": "ok"}) as run:
            self.app.email_open(cache_item()["id"])
        self.assertEqual(run.call_args.kwargs["WTD_STOREID"], STORE)

    def test_script_open_is_display_only(self):
        ps = open(os.path.join(ROOT, "outlook_mail.ps1"), encoding="utf-8").read()
        code = ps[ps.index("$action -eq 'open'"):ps.index("$action -eq 'msg'")]
        code = "\n".join(l for l in code.splitlines() if not l.strip().startswith("#"))
        for bad in (r"\.Send\s*\(", r"\.Delete\s*\(", r"\.Move\s*\(", r"\.Save\s*\(", r"\.Copy\s*\(", r"\.UnRead\s*=", r"\.FlagStatus\s*=", r"\.Reply", r"\.Forward", r"\.Close\s*\("):
            self.assertNotRegex(code, bad)
        self.assertIn("$m.Display()", code)
        self.assertIn("GetItemFromID($id, $sid)", code)
        self.assertIn("not_found", code)
        self.assertNotRegex(ps, r"[^\x00-\x7f]")

    def test_fetch_records_the_store_id(self):
        res = {"state": "ok", "me": {"name": "Sam Lee", "smtp": ["sam@example.org"]}, "store_id": STORE, "scanned": 1, "days": 7,
               "items": [{"entry_id": ENTRY, "subject": "Hello", "sender": "Dana", "sender_email": "dana@example.org", "received": TODAY + "T08:00:00",
                          "to": "sam@example.org", "cc": "", "importance": 1, "unread": True, "recips": [{"t": 1, "n": "Sam", "a": "sam@example.org"}], "body": "Hi"}]}
        c = self.app.todo_email.fetch_inbox({"days": 7, "max": 20, "keep_classic": False}, runner=lambda *a, **k: res)
        self.assertEqual(c["items"][0]["store_id"], STORE)
        self.assertEqual(c["items"][0]["entry_id"], ENTRY)


# ------------------------------------------------------------------ POST /api/tasks
class CreateTask(AppCase):
    def test_minimal(self):
        t, dup = self.app.api_create_task({"title": "  Call the vendor  "})
        self.assertFalse(dup)
        self.assertEqual((t["title"], t["priority"], t["due"], t["due_time"], t["done"], t["source"]), ("Call the vendor", "normal", "", "", False, "api"))
        self.assertEqual(t["project_id"], "p1")   # the only project
        self.assertEqual(self.app.load_data()["tasks"][-1]["id"], t["id"])

    def test_all_fields_notes_and_project_by_name(self):
        d = self.app.load_data(); d["projects"] += [{"id": "p2", "name": "Meetings", "color": "#fff"}]; self.app.save_data(d)
        t, _ = self.app.api_create_task({"title": "Send budget", "notes": "From the 3 PM sync\r\nAsk Dana", "due": TODAY, "due_time": "09:30",
                                         "priority": "urgent", "project": "meetings", "source": "Live Transcriber!", "external_id": "m1#2"})
        self.assertEqual((t["title"], t["project_id"], t["priority"], t["due"], t["due_time"], t["source"], t["external_id"]),
                         ("Send budget\nFrom the 3 PM sync\nAsk Dana", "p2", "urgent", TODAY, "09:30", "live transcriber", "m1#2"))

    def test_default_project_prefers_inbox_and_one_is_created_when_none(self):
        d = self.app.load_data(); d["projects"].append({"id": "p3", "name": "Inbox", "color": "#fff"}); self.app.save_data(d)
        self.assertEqual(self.app.api_create_task({"title": "x"})[0]["project_id"], "p3")
        d = self.app.load_data(); d["projects"] = []; self.app.save_data(d)
        t, _ = self.app.api_create_task({"title": "y"})
        self.assertEqual([p["name"] for p in self.app.load_data()["projects"]], ["Inbox"])
        self.assertEqual(self.app.load_data()["projects"][0]["id"], t["project_id"])

    def test_validation(self):
        for body, text in (({}, "title"), ({"title": "  "}, "title"), ({"title": "a", "due": "tomorrow"}, "due"), ({"title": "a", "due": TODAY, "due_time": "25:00"}, "due_time"),
                           ({"title": "a", "project_id": "nope"}, "project_id")):
            with self.assertRaises(ValueError) as cm:
                self.app.api_create_task(body)
            self.assertIn(text, str(cm.exception))
        before = len(self.app.load_data()["tasks"])
        self.assertEqual(len(self.app.load_data()["tasks"]), before)
        t, _ = self.app.api_create_task({"title": "a", "priority": "bogus", "due_time": "10:00"})
        self.assertEqual((t["priority"], t["due_time"]), ("normal", ""))   # a time without a date is dropped

    def test_external_id_makes_retries_safe(self):
        a, d1 = self.app.api_create_task({"title": "one", "source": "lt", "external_id": "k"})
        b, d2 = self.app.api_create_task({"title": "one again", "source": "lt", "external_id": "k"})
        c, d3 = self.app.api_create_task({"title": "other source", "source": "zz", "external_id": "k"})
        self.assertEqual((d1, d2, d3, a["id"] == b["id"], a["id"] == c["id"]), (False, True, False, True, False))
        self.assertEqual(len([t for t in self.app.load_data()["tasks"] if t.get("external_id") == "k"]), 2)


class Http(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp()
        s = socket.socket(); s.bind(("127.0.0.1", 0)); port = s.getsockname()[1]; s.close()
        os.environ["TODO_PORT"] = str(port)
        cls.app = T.load_app(cls.tmp)
        cls.app.save_data(T.sample_data())
        cls.srv = cls.app.ThreadingHTTPServer(("127.0.0.1", port), cls.app.Handler)
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()
        cls.base = "http://127.0.0.1:%d" % port

    @classmethod
    def tearDownClass(cls):
        cls.srv.shutdown()
        os.environ.pop("TODO_PORT", None)
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def post(self, body, headers=None, path="/api/tasks"):
        h = {"Host": self.base[7:], "X-WorkTodo": "1", "Content-Type": "application/json"}
        h.update(headers or {})
        h = {k: v for k, v in h.items() if v is not None}
        r = urllib.request.Request(self.base + path, data=json.dumps(body).encode(), headers=h, method="POST")
        try:
            with urllib.request.urlopen(r, timeout=10) as resp:
                return resp.status, json.loads(resp.read() or b"{}")
        except urllib.error.HTTPError as e:
            return e.code, json.loads(e.read() or b"{}")

    def test_contract(self):
        code, j = self.post({"title": "From another app", "notes": "details", "due": TODAY, "priority": "high", "source": "live-transcriber", "external_id": "x1"})
        self.assertEqual(code, 201)
        self.assertEqual((j["duplicate"], j["task"]["title"], j["task"]["source"], j["task"]["priority"]), (False, "From another app\ndetails", "live-transcriber", "high"))
        self.assertTrue(any(t["id"] == j["task"]["id"] for t in self.app.load_data()["tasks"]))
        code2, j2 = self.post({"title": "From another app", "source": "live-transcriber", "external_id": "x1"})
        self.assertEqual((code2, j2["duplicate"], j2["task"]["id"]), (200, True, j["task"]["id"]))

    def test_header_and_host_are_required(self):
        n = len(self.app.load_data()["tasks"])
        self.assertEqual(self.post({"title": "no header"}, {"X-WorkTodo": None})[0], 403)
        self.assertEqual(self.post({"title": "wrong header"}, {"X-WorkTodo": "0"})[0], 403)
        self.assertEqual(self.post({"title": "bad host"}, {"Host": "evil.example:80"})[0], 403)
        self.assertEqual(len(self.app.load_data()["tasks"]), n)

    def test_bad_input_is_400_with_a_message(self):
        code, j = self.post({"notes": "no title"})
        self.assertEqual(code, 400)
        self.assertIn("title", j["error"])

    def test_html_has_the_open_email_button_and_shortcut(self):
        with urllib.request.urlopen(urllib.request.Request(self.base + "/", headers={"Host": self.base[7:]}), timeout=5) as resp:
            html = resp.read().decode()
        self.assertIn("v8.2.2", html)
        for needle in ("Open email", "openTaskEmail", "open-task", "Open the email this task came from"):
            self.assertIn(needle, html)

    def test_server_binds_loopback_only(self):
        src = open(os.path.join(ROOT, "todo.pyw"), encoding="utf-8").read()
        self.assertIn('ThreadingHTTPServer(("127.0.0.1", PORT)', src)


# ------------------------------------------------------------------ stale bytecode (8.2.1 kept running 8.1.0)
class StaleBytecode(unittest.TestCase):
    def build(self, out):
        r = subprocess.run([sys.executable, os.path.join(ROOT, "packaging", "build_dist.py"), ROOT, out], capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        ver = re.search(r'^VERSION = "([^"]+)"', open(os.path.join(ROOT, "wtd_paths.py")).read(), re.M).group(1)
        return os.path.join(out, "WorkToDo-Setup-%s.zip" % ver), ver

    def test_zip_keeps_real_file_dates_not_one_fixed_date(self):
        out = tempfile.mkdtemp()
        try:
            z, ver = self.build(out)
            with zipfile.ZipFile(z) as zf:
                dates = {i.filename: i.date_time for i in zf.infolist()}
                names = list(dates)
            self.assertIn("WorkToDo-Setup-%s/app/wtd_paths.py" % ver, names)
            self.assertNotIn((2026, 11, 13, 12, 0, 0), set(dates.values()))
            real = os.path.getmtime(os.path.join(ROOT, "wtd_paths.py"))
            got = dt.datetime(*dates["WorkToDo-Setup-%s/app/wtd_paths.py" % ver]).timestamp()
            self.assertLessEqual(abs(got - real), 3)
            self.assertTrue(re.fullmatch(r"[0-9a-f]{64}  \S+\n", open(z + ".sha256").read()))
        finally:
            shutil.rmtree(out, ignore_errors=True)

    def test_a_same_size_edit_with_a_new_date_is_not_served_from_the_old_pyc(self):
        """The real failure: same size, different content. With a fixed zip date Python reused the old .pyc; with real dates it recompiles."""
        d = tempfile.mkdtemp()
        try:
            src = os.path.join(d, "ver_mod.py")
            open(src, "w").write('VERSION = "8.1.0"\n')
            os.utime(src, (1763035200, 1763035200))
            py_compile.compile(src, doraise=True)
            open(src, "w").write('VERSION = "8.2.1"\n')   # same length
            os.utime(src, (1763035200, 1763035200))        # pinned date: stale cache wins
            out = subprocess.run([sys.executable, "-c", "import ver_mod;print(ver_mod.VERSION)"], cwd=d, capture_output=True, text=True).stdout.strip()
            self.assertEqual(out, "8.1.0")
            os.utime(src, None)                            # real date: recompiled
            out = subprocess.run([sys.executable, "-c", "import ver_mod;print(ver_mod.VERSION)"], cwd=d, capture_output=True, text=True).stdout.strip()
            self.assertEqual(out, "8.2.1")
        finally:
            shutil.rmtree(d, ignore_errors=True)

    def test_purge_pycache_removes_every_cache_folder_and_keeps_code_and_data(self):
        d = tempfile.mkdtemp()
        try:
            for sub in ("__pycache__", os.path.join("sub", "__pycache__")):
                os.makedirs(os.path.join(d, sub)); open(os.path.join(d, sub, "x.cpython-313.pyc"), "wb").write(b"x")
            open(os.path.join(d, "a.py"), "w").write("1"); open(os.path.join(d, "sub", "b.py"), "w").write("2")
            self.assertEqual(wtd_update.purge_pycache(d), 2)
            self.assertEqual(sorted(os.listdir(d)), ["a.py", "sub"])
            self.assertEqual(os.listdir(os.path.join(d, "sub")), ["b.py"])
        finally:
            shutil.rmtree(d, ignore_errors=True)

    def test_apply_update_clears_the_cache_and_installer_does_too(self):
        src = open(os.path.join(ROOT, "wtd_update.py"), encoding="utf-8").read()
        self.assertIn("purge_pycache(app_dir, log)", src)
        ps = open(os.path.join(ROOT, "packaging", "installer", "Install-WorkToDo.ps1"), encoding="utf-8").read()
        before_copy = ps.split("Copy-Item -Path (Join-Path $Src")[0]
        self.assertIn('-Filter "__pycache__"', before_copy)
        self.assertIn("Remove-Item -Recurse -Force", before_copy)
        self.assertNotRegex(ps, r"[^\x00-\x7f]")

    def test_reminder_status_reports_the_running_version(self):
        src = open(os.path.join(ROOT, "reminder.pyw"), encoding="utf-8").read()
        self.assertIn('getattr(sys.modules.get("wtd_paths"), "VERSION", "")', src)
        import wtd_paths
        self.assertEqual(wtd_paths.VERSION, "8.2.2")


if __name__ == "__main__":
    unittest.main()
