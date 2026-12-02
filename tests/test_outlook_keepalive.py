"""Keep-classic-Outlook-running tests (no real Outlook, no PowerShell, no processes started)."""
import os, sys, unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import wtd_outlook as O
import todo_email as E
import todo_calendar as C


class Ensure(unittest.TestCase):
    def setUp(self):
        O.set_enabled(True)

    def test_off_switch(self):
        O.set_enabled(False)
        with mock.patch.object(O, "is_running", side_effect=AssertionError("must not look")):
            self.assertEqual(O.ensure_running(), "off")

    def test_already_running_is_left_alone(self):
        with mock.patch.object(O.os, "name", "nt"), mock.patch.object(O, "is_running", return_value=True), \
             mock.patch.object(O.subprocess, "Popen", side_effect=AssertionError("must not launch")):
            self.assertEqual(O.ensure_running(), "running")

    def test_not_installed_or_no_profile(self):
        with mock.patch.object(O.os, "name", "nt"), mock.patch.object(O, "is_running", return_value=False), \
             mock.patch.object(O, "find_exe", return_value=""):
            self.assertEqual(O.ensure_running(), "unavailable")
        with mock.patch.object(O.os, "name", "nt"), mock.patch.object(O, "is_running", return_value=False), \
             mock.patch.object(O, "find_exe", return_value="C:\\o\\OUTLOOK.EXE"), mock.patch.object(O, "has_profile", return_value=False):
            self.assertEqual(O.ensure_running(), "unavailable")

    def test_starts_minimized_when_closed(self):
        state = {"n": 0}

        def running():
            state["n"] += 1
            return state["n"] > 2   # not running at first, then appears
        launched = []
        with mock.patch.object(O.os, "name", "nt"), mock.patch.object(O, "is_running", side_effect=running), \
             mock.patch.object(O, "find_exe", return_value="C:\\o\\OUTLOOK.EXE"), mock.patch.object(O, "has_profile", return_value=True), \
             mock.patch.object(O.subprocess, "STARTUPINFO", create=True, side_effect=lambda: mock.MagicMock()), \
             mock.patch.object(O.subprocess, "STARTF_USESHOWWINDOW", 1, create=True), \
             mock.patch.object(O.subprocess, "Popen", side_effect=lambda *a, **k: launched.append((a, k))), \
             mock.patch.object(O.time, "sleep"):
            self.assertEqual(O.ensure_running(wait=10, grace=0), "started")
        self.assertEqual(len(launched), 1)
        self.assertEqual(launched[0][1]["startupinfo"].wShowWindow, 7)   # minimized, no focus steal


class Wiring(unittest.TestCase):
    def test_custom_runner_never_starts_outlook(self):
        with mock.patch.object(E.wtd_outlook, "ensure_running", side_effect=AssertionError("no")):
            c = E.fetch_inbox(dict(E.DEFAULT_EMAIL), runner=lambda a, **k: {"state": "ok", "items": [], "me": {}})
        self.assertEqual(c["status"]["state"], "ok")

    def test_email_default_runner_ensures_outlook(self):
        with mock.patch.object(E.wtd_outlook, "ensure_running", return_value="started") as ens, \
             mock.patch.object(E, "run_outlook", return_value={"state": "ok", "items": [], "me": {}}):
            os.environ.pop("TODO_EMAIL_FAKE_PS", None)
            c = E.fetch_inbox(dict(E.DEFAULT_EMAIL))
        ens.assert_called_once()
        self.assertEqual(c["status"]["outlook"], "started")

    def test_keep_classic_setting_defaults_on_and_can_be_off(self):
        self.assertTrue(E.email_settings({})["keep_classic"])
        self.assertFalse(E.email_settings({"settings": {"email": {"keep_classic": False}}})["keep_classic"])

    def test_calendar_default_runner_ensures_outlook(self):
        os.environ.pop("TODO_CAL_FAKE_PS", None)
        with mock.patch.object(C.wtd_outlook, "ensure_running", return_value="started") as ens, \
             mock.patch.object(C, "run_ps", return_value={"state": "ok", "items": []}):
            cal = C.Calendar()   # picks up the patched default runner
            self.assertTrue(cal.refresh({"enabled": True, "days": 1}, force=True, wait=True))
        ens.assert_called_once()
        self.assertEqual(cal.state["outlook"], "started")

    def test_calendar_custom_runner_never_starts_outlook(self):
        with mock.patch.object(C.wtd_outlook, "ensure_running", side_effect=AssertionError("no")):
            cal = C.Calendar(runner=lambda a, **k: {"state": "ok", "items": []})
            cal.refresh({"enabled": True, "days": 1}, force=True, wait=True)


if __name__ == "__main__":
    unittest.main()
