"""Access to the signed-in browser profile (paths and browser from config).

Attach over CDP when a live Chrome already owns the profile, else launch the profile headless. Reads only
DevToolsActivePort and SingletonLock from the profile directory; never reads, prints or stores cookies or
storage. `launch_headed` (for `owa-mail login` only) opens the profile in a visible window."""
import contextlib
import fcntl
import http.client
import os
import re
import socket
import sys
import time
from pathlib import Path

from . import config

CHROME_EXE_NAMES = ('chrome', 'chromium', 'chromium-browser', 'chrome-headless-shell')
# The same flags for login and for headless runs, so cookies are encrypted the same way (not with the OS keychain).
BOT_ARGS = ['--password-store=basic', '--use-mock-keychain', '--headless=new', '--no-first-run',
            '--no-default-browser-check', '--disable-sync', '--disable-blink-features=AutomationControlled',
            '--window-size=1280,720', '--no-sandbox', '--disable-dev-shm-usage']
_UA_PLATFORM = 'Macintosh; Intel Mac OS X 10_15_7' if sys.platform == 'darwin' else 'X11; Linux x86_64'
USER_AGENT = (f'Mozilla/5.0 ({_UA_PLATFORM}) AppleWebKit/537.36 (KHTML, like Gecko) '
              'Chrome/{ver} Safari/537.36')
# Server-side redirects of the main frame to these are aborted, never followed.
_FORBIDDEN_REDIRECT = re.compile(r'log_?-?out|sign_?-?out', re.I)
_PROFILE_IN_USE = re.compile(r'ProcessSingleton|already in use|profile appears to be in use', re.I)
WAIT_S = 180            # how long to wait for the run lock, and then for the profile
POLL_S = 5
LOCK_POLL_S = 1
PROBE_TIMEOUT_S = 2


class ProfileBusy(Exception):
    """Another Chrome has the profile open (exit 2)."""


def _has_proc():
    return os.path.isdir('/proc/self')


def lock_owner_pid(profile=None):
    """pid of the live Chrome on this host that the profile's SingletonLock points to, else None. Without /proc
    (macOS) the owner cannot be checked, so this returns None and callers probe the DevTools port instead."""
    try:
        target = os.readlink(Path(profile or config.profile()) / 'SingletonLock')
    except OSError:
        return None
    host, _, pid_text = target.rpartition('-')
    if host != socket.gethostname() or not pid_text.isdigit() or not _has_proc():
        return None
    try:
        exe = os.readlink(f'/proc/{pid_text}/exe')
    except OSError:
        return None
    if os.path.basename(exe.removesuffix(' (deleted)')) not in CHROME_EXE_NAMES:
        return None
    return int(pid_text)


def devtools_port(profile=None):
    first = (Path(profile or config.profile()) / 'DevToolsActivePort').read_text().splitlines()[0].strip()
    if not first.isdigit():
        raise RuntimeError('DevToolsActivePort has no port')
    return int(first)


@contextlib.contextmanager
def _run_lock():
    """Exclusive flock on the run lock, so two processes never decide-and-launch at once."""
    lock_path = config.lock_path()
    lock_path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    with open(lock_path, 'a') as lock:      # closing it releases the flock
        deadline = time.monotonic() + WAIT_S
        while True:
            try:
                fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
                break
            except BlockingIOError:
                if time.monotonic() >= deadline:
                    raise RuntimeError(f'another process held {lock_path} for {WAIT_S} s') from None
                time.sleep(LOCK_POLL_S)
        yield


def _answering_port():
    """The profile's DevTools port if it answers on 127.0.0.1, else None (file missing, half-written, stale)."""
    try:
        port = devtools_port()
        conn = http.client.HTTPConnection('127.0.0.1', port, timeout=PROBE_TIMEOUT_S)
        try:
            conn.request('GET', '/json/version')
            return port if conn.getresponse().status == 200 else None
        finally:
            conn.close()
    except Exception:
        return None


def _launch(pw, headless):
    """launch_persistent_context on the configured profile: the configured browser, else Playwright's Chromium."""
    exe = config.chrome()
    where = {'executable_path': exe} if exe else {'channel': 'chromium'}
    ver = _chrome_version(exe or pw.chromium.executable_path)
    args = list(BOT_ARGS) if headless else [a for a in BOT_ARGS if a != '--headless=new']
    profile = config.profile()
    profile.mkdir(mode=0o700, parents=True, exist_ok=True)
    return pw.chromium.launch_persistent_context(
        user_data_dir=str(profile), headless=headless, ignore_default_args=['--enable-automation'], args=args,
        user_agent=USER_AGENT.format(ver=ver), viewport={'width': 1280, 'height': 720}, **where)


def _obtain_context(pw):
    """(context, launched): attach to the live owner or launch the profile, retrying while it is busy."""
    deadline = time.monotonic() + WAIT_S
    while True:
        owner = lock_owner_pid()
        # With /proc, a launch cannot win against a live owner, so an owner without a usable port means wait.
        # Without /proc (macOS) the owner is unknown: attach if the port answers, else try to launch.
        port = _answering_port() if owner is not None or not _has_proc() else None
        if port is not None:
            try:
                browser = pw.chromium.connect_over_cdp(f'http://127.0.0.1:{port}')
            except Exception:
                pass
            else:
                return (browser.contexts[0] if browser.contexts else browser.new_context()), False
        if owner is None:
            try:
                return _launch(pw, headless=True), True
            except Exception as exc:
                if not _PROFILE_IN_USE.search(str(exc)):
                    raise
        if time.monotonic() >= deadline:
            who = f'owner pid {owner}' if owner is not None else 'owner pid unknown'
            raise RuntimeError(f'browser profile stayed busy for {WAIT_S} s ({who})')
        time.sleep(POLL_S)


def is_outlook(page):
    with contextlib.suppress(Exception):
        return page.url.split('/')[2] == config.outlook_host()
    return False


@contextlib.contextmanager
def headed_context():
    """`owa-mail login` only: the profile in a visible window. Refuses (ProfileBusy) if a Chrome already has it
    open; never attaches to someone else's browser. Closes the window when done."""
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        ctx = None
        try:
            with _run_lock():
                if lock_owner_pid() is not None or (not _has_proc() and _answering_port() is not None):
                    raise ProfileBusy('a Chrome already has the profile open; close it, then run login again')
                try:
                    ctx = _launch(pw, headless=False)
                except Exception as exc:
                    if _PROFILE_IN_USE.search(str(exc)):
                        raise ProfileBusy('a Chrome already has the profile open; close it, then run login '
                                          'again') from None
                    raise
            yield ctx
        finally:
            if ctx is not None:
                with contextlib.suppress(Exception):
                    ctx.close()


@contextlib.contextmanager
def outlook_context():
    """Yields the profile's browser context. Closes it only if this process launched it; an attached
    browser and its tabs belong to someone else and are never closed here."""
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        ctx = None
        launched = False
        try:
            with _run_lock():
                ctx, launched = _obtain_context(pw)
            yield ctx
        finally:
            if launched and ctx is not None:
                ctx.close()


def blocks_signout(page):
    """Abort any main-frame navigation of this page to a sign-out URL."""
    def handler(route, request):
        if (request.is_navigation_request() and request.frame == page.main_frame
                and _FORBIDDEN_REDIRECT.search(request.url)):
            route.abort()
        else:
            route.continue_()
    page.route('**/*', handler)


def _chrome_version(exe):
    """'130.0.0.0'-style major version of the browser for a normal UA string."""
    import subprocess
    try:
        out = subprocess.run([exe, '--version'], capture_output=True, text=True, timeout=10).stdout
        m = re.search(r'(\d+)\.\d+\.\d+\.\d+', out)
        if m:
            return f'{m.group(1)}.0.0.0'
    except Exception:
        pass
    return '130.0.0.0'
