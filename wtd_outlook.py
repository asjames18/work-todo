"""Keeps classic Outlook running in the background so Work To-Do reads fresh mail and meetings.

Classic Outlook only syncs the mailbox and calendar while it is running. If it has been closed for hours, its local copy
is hours behind, and anything Work To-Do reads from it is old too. So before a read (and once after Windows starts),
this starts OUTLOOK.EXE minimized when it isn't running, and gives it a short moment to catch up.
It only ever launches the Outlook program. It never sends, deletes or changes mail. Turn it off with
settings.email.keep_classic = false. Never raises; returns a short status string."""
import os, subprocess, time

NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
START_WAIT = 40       # seconds to wait for OUTLOOK.EXE to appear
SYNC_GRACE = 20       # seconds to let a freshly started Outlook pull new mail before we read it
PROFILE_KEY = r"Software\Microsoft\Office\16.0\Outlook\Profiles"


_enabled = [True]


def set_enabled(on):
    """The app passes settings.email.keep_classic here, so one switch covers mail and calendar reads."""
    _enabled[0] = bool(on)


def find_exe():
    for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")):
        if not base:
            continue
        for sub in (r"Microsoft Office\Root\Office16", r"Microsoft Office\Office16"):
            p = os.path.join(base, sub, "OUTLOOK.EXE")
            if os.path.isfile(p):
                return p
    return ""


def has_profile():
    if os.name != "nt":
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, PROFILE_KEY) as k:
            return winreg.QueryInfoKey(k)[0] > 0
    except OSError:
        return False


def is_running():
    if os.name != "nt":
        return False
    try:
        r = subprocess.run(["tasklist", "/FI", "IMAGENAME eq OUTLOOK.EXE", "/FO", "CSV", "/NH"], capture_output=True, timeout=15,
                           creationflags=NO_WINDOW)
        return b"OUTLOOK.EXE" in (r.stdout or b"").upper()
    except (OSError, subprocess.SubprocessError):
        return True   # can't tell: don't start a second copy


def ensure_running(wait=START_WAIT, grace=SYNC_GRACE, enabled=None):
    """'off' | 'unavailable' | 'running' | 'started' | 'failed'. 'started' means we launched it just now."""
    if enabled is None:
        enabled = _enabled[0]
    if not enabled:
        return "off"
    if os.name != "nt":
        return "unavailable"
    if is_running():
        return "running"
    exe = find_exe()
    if not exe or not has_profile():
        return "unavailable"
    try:
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = 7   # SW_SHOWMINNOACTIVE: minimized, doesn't steal focus
        subprocess.Popen([exe], startupinfo=si, close_fds=True, cwd=os.path.dirname(exe))
    except OSError:
        return "failed"
    end = time.time() + wait
    while time.time() < end:
        time.sleep(2)
        if is_running():
            time.sleep(max(0, grace))
            return "started"
    return "failed"
