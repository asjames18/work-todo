"""Headless UI check: runs the real app server with the fake calendar provider and loads the window in headless Chrome.
Usage: python tests/ui_headless_check.py [out.png]   (needs a headless Chrome: WTD_CHROME=<path> or chrome-headless-shell / chromium / google-chrome on PATH)"""
import datetime as dt, json, os, re, shutil, socket, subprocess, sys, tempfile, threading, time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import test_calendar as T


def main():
    out_png = sys.argv[1] if len(sys.argv) > 1 else os.path.join(tempfile.gettempdir(), "wtd-calendar.png")
    tmp = tempfile.mkdtemp()
    s = socket.socket(); s.bind(("127.0.0.1", 0)); port = s.getsockname()[1]; s.close()
    os.environ["TODO_PORT"] = str(port)
    app = T.load_app(tmp)
    os.environ["FAKE_CAL_RELATIVE"] = "1"
    d = T.sample_data()
    today = dt.date.today().isoformat()
    d["tasks"][0]["calendar"] = {"entry_id": "AB" * 20, "start": today + "T16:00:00", "end": today + "T16:30:00", "minutes": 30}
    d["settings"] = {"profile": {"setup_done": True, "name": "Sam"}, "onboarding": {"dismissed": True, "tour_seen": True},
                     "email": {"auto": False}, "calendar": {"enabled": True, "days": 3}}
    app.save_data(d)
    srv = app.ThreadingHTTPServer(("127.0.0.1", port), app.Handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    app._cal.refresh(app._cal_cfg(), wait=True)   # warm the cache so the first paint has meetings
    chrome = os.environ.get("WTD_CHROME") or shutil.which("chrome-headless-shell") or shutil.which("chromium") or shutil.which("google-chrome") or shutil.which("chrome")
    url = f"http://127.0.0.1:{port}/#" + os.environ.get("WTD_VIEW", "dash")
    common = [chrome] + ([] if "headless-shell" in chrome else ["--headless=new"]) + ["--no-sandbox", "--disable-gpu", "--hide-scrollbars", "--window-size=1300,1050",
              "--virtual-time-budget=6000", f"--user-data-dir={os.path.join(tmp, 'chrome')}"]
    dom = subprocess.run(common + ["--enable-logging=stderr", "--v=0", "--dump-dom", url], capture_output=True, text=True, timeout=90)
    subprocess.run(common + [f"--screenshot={out_png}", url], capture_output=True, timeout=90)
    srv.shutdown()
    html = dom.stdout
    errs = [l for l in dom.stderr.splitlines() if re.search(r"Uncaught|SyntaxError|TypeError|ReferenceError", l)]
    res = {"calCard": 'id="calCard"' in html, "meeting_rows": html.count('class="dcal'), "join_buttons": html.count("<span>Join</span>"),
           "now_badge": ">Now<" in html, "in_min_badge": bool(re.search(r">in \d+ min<", html)), "past_dimmed": 'class="dcal past' in html,
           "js_errors": errs[:5], "screenshot": out_png}
    print(json.dumps(res, indent=1))
    shutil.rmtree(tmp, ignore_errors=True)
    ok = res["calCard"] and res["meeting_rows"] >= 4 and res["join_buttons"] >= 2 and res["now_badge"] and not errs
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
