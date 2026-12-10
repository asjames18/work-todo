"""Headless UI check: runs the real app server with the fake calendar provider and screenshots each view via Chrome CDP.
Usage: python tests/ui_headless_check.py [outdir]
Writes wtd-82-dash.png, wtd-82-today.png, wtd-82-upcoming.png and wtd-82-review.png."""
import base64, datetime as dt, json, os, shutil, socket, struct, subprocess, sys, tempfile, threading, time, urllib.parse, urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import test_calendar as T


def sample():
    d = T.sample_data()
    today = dt.date.today().isoformat()
    yest = (dt.date.today() - dt.timedelta(days=1)).isoformat()
    mon = (dt.date.today() - dt.timedelta(days=dt.date.today().weekday())).isoformat()
    tm = (dt.date.today() + dt.timedelta(days=1)).isoformat()
    d2 = (dt.date.today() + dt.timedelta(days=2)).isoformat()
    later = (dt.date.today() + dt.timedelta(days=10)).isoformat()
    d["tasks"] = [
        {"id": "a" * 32, "project_id": "p1", "title": "Write the report\nInclude Q3 numbers", "priority": "high", "due": today,
         "due_time": "16:00", "done": False, "created": today + "T08:00:00", "completed": "",
         "calendar": {"entry_id": "AB" * 20, "start": today + "T16:00:00", "end": today + "T16:30:00", "minutes": 30}},
        {"id": "b" * 32, "project_id": "p1", "title": "Call the vendor about the invoice", "priority": "urgent", "due": yest,
         "due_time": "15:00", "done": False, "created": yest + "T08:00:00", "completed": "", "source": "email", "email_id": "0a1b2c3d4e5f6071",
         "email_ref": {"entry_id": "00AB" * 12, "subject": "Invoice question", "sender": "Dana Lee", "received": yest + "T09:00:00"}},
        {"id": "c" * 32, "project_id": "p1", "title": "Prep slides for the workshop", "priority": "normal", "due": tm,
         "due_time": "09:30", "done": False, "created": today + "T08:00:00", "completed": ""},
        {"id": "d" * 32, "project_id": "p1", "title": "Send the follow-up notes", "priority": "normal", "due": d2,
         "due_time": "", "done": False, "created": today + "T08:00:00", "completed": ""},
        {"id": "e" * 32, "project_id": "p1", "title": "Plan next month's goals", "priority": "normal", "due": later,
         "due_time": "", "done": False, "created": today + "T08:00:00", "completed": ""},
        {"id": "f" * 32, "project_id": "p1", "title": "File last week's expenses", "priority": "normal", "due": mon,
         "due_time": "", "done": True, "created": mon + "T08:00:00", "completed": mon + "T17:00:00"},
    ]
    d["notes"] = [{"id": "n" * 32, "title": "Talking points", "body": "Budget, timeline, owners.", "project_id": "p1",
                   "created": today + "T09:00:00", "updated": today + "T09:00:00"}]
    d["focus_log"] = [{"start": today + "T09:30:00", "minutes": 50, "project_id": "p1", "task_id": "a" * 32},
                      {"start": mon + "T10:00:00", "minutes": 25, "project_id": "p1", "task_id": "f" * 32}]
    d["settings"] = {"profile": {"setup_done": True, "name": "Sam"}, "onboarding": {"dismissed": True, "tour_seen": True},
                     "email": {"auto": False}, "calendar": {"enabled": True, "days": 1}}
    return d


def _recvn(sock, n):
    buf = b""
    while len(buf) < n:
        chunk = sock.recv(n - len(buf))
        if not chunk:
            raise ConnectionError("socket closed")
        buf += chunk
    return buf


def ws_connect(url, timeout=20):
    u = urllib.parse.urlparse(url)
    host, port = u.hostname, u.port or (443 if u.scheme == "wss" else 80)
    path = u.path + (("?" + u.query) if u.query else "")
    sock = socket.create_connection((host, port), timeout=timeout)
    key = base64.b64encode(os.urandom(16)).decode()
    sock.sendall((f"GET {path} HTTP/1.1\r\nHost: {host}:{port}\r\nUpgrade: websocket\r\nConnection: Upgrade\r\n"
                  f"Sec-WebSocket-Key: {key}\r\nSec-WebSocket-Version: 13\r\n\r\n").encode())
    buf = b""
    while b"\r\n\r\n" not in buf:
        buf += sock.recv(4096)
    return sock


def ws_send(sock, text):
    payload = text.encode()
    mask = os.urandom(4)
    masked = bytes(b ^ mask[i % 4] for i, b in enumerate(payload))
    n = len(payload)
    if n < 126:
        hdr = bytes([0x81, 0x80 | n]) + mask
    elif n < 65536:
        hdr = bytes([0x81, 0x80 | 126]) + struct.pack("!H", n) + mask
    else:
        hdr = bytes([0x81, 0x80 | 127]) + struct.pack("!Q", n) + mask
    sock.sendall(hdr + masked)


def ws_recv(sock):
    header = _recvn(sock, 2)
    ln = header[1] & 0x7F
    if ln == 126:
        ln = struct.unpack("!H", _recvn(sock, 2))[0]
    elif ln == 127:
        ln = struct.unpack("!Q", _recvn(sock, 8))[0]
    if header[1] & 0x80:
        mask = _recvn(sock, 4)
        data = bytes(b ^ mask[i % 4] for i, b in enumerate(_recvn(sock, ln)))
    else:
        data = _recvn(sock, ln)
    return header[0] & 0x0F, data


class CDP:
    def __init__(self, url):
        self.sock = ws_connect(url)
        self.n = 0

    def call(self, method, **params):
        self.n += 1
        mid = self.n
        ws_send(self.sock, json.dumps({"id": mid, "method": method, "params": params}))
        while True:
            op, data = ws_recv(self.sock)
            if op != 1:
                continue
            msg = json.loads(data)
            if msg.get("id") == mid:
                if "error" in msg:
                    raise RuntimeError("%s: %s" % (method, msg["error"]))
                return msg.get("result") or {}

    def close(self):
        try:
            self.sock.close()
        except OSError:
            pass


def free_port():
    s = socket.socket(); s.bind(("127.0.0.1", 0)); p = s.getsockname()[1]; s.close(); return p


def start_chrome(chrome, dbg, profile, w, h):
    cmd = [chrome] + ([] if "headless-shell" in chrome else ["--headless=new"]) + [
        "--no-sandbox", "--disable-gpu", "--hide-scrollbars", f"--window-size={w},{h}",
        f"--remote-debugging-port={dbg}", "--remote-debugging-address=127.0.0.1",
        f"--user-data-dir={profile}", "about:blank"]
    proc = subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    ver = None
    for _ in range(80):
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{dbg}/json/version", timeout=1) as r:
                ver = json.loads(r.read()); break
        except Exception:
            time.sleep(0.1)
    if not ver:
        proc.kill()
        raise RuntimeError("Chrome DevTools did not start")
    return proc, ver


def capture(browser_ws, url, dest, w, h, pre_js=None, post_js=None):
    br = CDP(browser_ws)
    target = br.call("Target.createTarget", url="about:blank")
    tid = target["targetId"]
    info = br.call("Target.attachToTarget", targetId=tid, flatten=True)
    session = info["sessionId"]
    # Use flattened session: prefix via sessionId field
    def scall(method, **params):
        br.n += 1
        mid = br.n
        ws_send(br.sock, json.dumps({"id": mid, "method": method, "params": params, "sessionId": session}))
        while True:
            op, data = ws_recv(br.sock)
            if op != 1:
                continue
            msg = json.loads(data)
            if msg.get("id") == mid:
                if "error" in msg:
                    raise RuntimeError("%s: %s" % (method, msg["error"]))
                return msg.get("result") or {}
    scall("Page.enable")
    scall("Page.navigate", url=url)
    # wait for load event (and a beat for the app's first /api/data + /api/calendar paint)
    deadline = time.time() + 8
    loaded = False
    while time.time() < deadline and not loaded:
        br.n += 1
        mid = br.n
        ws_send(br.sock, json.dumps({"id": mid, "method": "Runtime.evaluate", "sessionId": session,
                                     "params": {"expression": "document.readyState", "returnByValue": True}}))
        while True:
            op, data = ws_recv(br.sock)
            if op != 1:
                continue
            msg = json.loads(data)
            if msg.get("id") == mid:
                val = ((msg.get("result") or {}).get("result") or {}).get("value")
                if val == "complete":
                    loaded = True
                break
        time.sleep(0.15)
    time.sleep(1.6)
    if pre_js:
        scall("Runtime.evaluate", expression=pre_js, returnByValue=True)
        time.sleep(1.0)
    if post_js:
        capture.extra = (scall("Runtime.evaluate", expression=post_js, returnByValue=True).get("result") or {}).get("value")
    body = scall("Runtime.evaluate", expression="document.body ? document.body.innerText : ''", returnByValue=True)
    text = ((body.get("result") or {}).get("value")) or ""
    png = scall("Page.captureScreenshot", format="png", fromSurface=True, captureBeyondViewport=False)
    open(dest, "wb").write(base64.b64decode(png["data"]))
    try:
        br.call("Target.closeTarget", targetId=tid)
    except Exception:
        pass
    br.close()
    return text


def main():
    out_dir = sys.argv[1] if len(sys.argv) > 1 else "/workspace"
    if out_dir.endswith(".png"):
        out_dir = os.path.dirname(os.path.abspath(out_dir)) or "/workspace"
    os.makedirs(out_dir, exist_ok=True)
    tmp = tempfile.mkdtemp()
    port = free_port()
    os.environ["TODO_PORT"] = str(port)
    app = T.load_app(tmp)
    os.environ["FAKE_CAL_RELATIVE"] = "1"
    app.save_data(sample())
    srv = app.ThreadingHTTPServer(("127.0.0.1", port), app.Handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    mon, _ = app.todo_calendar.week_bounds(0)
    app._cal.refresh(app._cal_cfg(), wait=True, start=mon, end=dt.date.today() + dt.timedelta(days=7))
    st = app.calendar_state()
    chrome = os.environ.get("WTD_CHROME") or shutil.which("chrome-headless-shell") or shutil.which("chromium") or shutil.which("google-chrome") or shutil.which("chrome")
    if not chrome:
        srv.shutdown(); shutil.rmtree(tmp, ignore_errors=True)
        print(json.dumps({"error": "no headless Chrome on PATH"})); sys.exit(2)
    with urllib.request.urlopen(urllib.request.Request(f"http://127.0.0.1:{port}/", headers={"Host": f"127.0.0.1:{port}"}), timeout=10) as resp:
        html = resp.read().decode()
    views = [("dash", "wtd-82-dash.png", 1300, 1200), ("today", "wtd-82-today.png", 1300, 1200),
             ("upcoming", "wtd-82-upcoming.png", 1300, 1300), ("review", "wtd-82-review.png", 1300, 1500)]
    dbg = free_port()
    proc, ver = start_chrome(chrome, dbg, os.path.join(tmp, "chrome"), 1300, 1500)
    ws = ver.get("webSocketDebuggerUrl")
    results = {"api": {"available": st.get("available"), "today": [m["subject"] for m in st.get("today_items") or []],
                       "week": [m["subject"] for m in st.get("week_items") or []], "count": len(st.get("items") or [])},
               "html": {"version": "v8.2.2" in html, "calCard": 'id="calCard"' in html, "sCalSec": 'id="sCalSec"' in html,
                        "this_week": "This week" in html, "meetings_week": "Meetings this week" in html}}
    ok = bool(st.get("available") and len(st.get("today_items") or []) >= 3 and len(st.get("week_items") or []) >= 4 and results["html"]["version"])
    try:
        for view, name, w, h in views:
            dest = os.path.join(out_dir, name)
            pre = post = None
            if view == "today":   # press O on an email task: the window must call /api/email/open-task for that task
                pre = ("window.__calls=[]; const of=window.fetch; window.fetch=(u,o)=>{if(String(u).includes('open-task'))__calls.push(String((o||{}).body)); return of(u,o);};"
                       " selTask='" + "b" * 32 + "'; render(); document.dispatchEvent(new KeyboardEvent('keydown',{key:'o',bubbles:true}));")
                post = "JSON.stringify(window.__calls)"
            text = capture(ws, f"http://127.0.0.1:{port}/#{view}", dest, w, h, pre, post)
            size = os.path.getsize(dest) if os.path.isfile(dest) else 0
            rec = {"screenshot": dest, "bytes": size, "text_hits": {}}
            needles = {"dash": ["Today's meetings", "This week", "Join", "Open email"], "today": ["Today", "Join", "Add as task", "Open email"],
                       "upcoming": ["Upcoming", "Join"], "review": ["Weekly review", "Meetings this week", "Done this week"]}[view]
            rec["text_hits"] = {n: n in text for n in needles}
            if view == "today":
                rec["open_email_call"] = getattr(capture, "extra", None)
                rec["text_hits"]["toast after O"] = "classic Outlook" in text
                rec["text_hits"]["O posted the task id"] = ("b" * 32) in (rec["open_email_call"] or "")
            rec["ok"] = size > 20000 and all(rec["text_hits"].values())
            results[view] = rec
            ok = ok and rec["ok"]
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except Exception:
            proc.kill()
        srv.shutdown()
        shutil.rmtree(tmp, ignore_errors=True)
    print(json.dumps(results, indent=1))
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
