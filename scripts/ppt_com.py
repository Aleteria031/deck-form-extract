"""PowerPoint automation shared by deck_check.py and deck_parts.py. Windows with PowerPoint and pywin32 only.

Work runs in a child process with a time limit, because a dialog in PowerPoint blocks automation.
Only copies are opened, and only presentations opened here are closed. PowerPoint itself is quit
only when it was not running before and nothing else is open.
"""
import contextlib
import pathlib
import subprocess
import sys

LIMIT = 110
GROUP = 6


def available():
    if sys.platform != "win32":
        return "PowerPoint checks run on Windows only"
    try:
        import win32com.client  # noqa: F401
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CLSID"))
    except ImportError:
        return "pywin32 is missing: python -m pip install -r requirements-powerpoint.txt"
    except OSError:
        return "Microsoft PowerPoint is not installed"
    return None


@contextlib.contextmanager
def powerpoint():
    """Yield open(path, read_only, window)."""
    import win32com.client
    app = win32com.client.DispatchEx("PowerPoint.Application")
    was_idle = app.Presentations.Count == 0 and not app.Visible
    opened = []

    def open_(path, read_only=True, window=False):
        p = app.Presentations.Open(str(pathlib.Path(path).resolve()), read_only, False, window)
        opened.append(p)
        return p

    try:
        yield open_
    finally:
        for p in reversed(opened):
            with contextlib.suppress(Exception):  # already closed by the check
                p.Saved = True
                p.Close()
        if was_idle and app.Presentations.Count == 0:
            app.Quit()


def leaves(shape):
    return [y for x in shape.GroupItems for y in leaves(x)] if shape.Type == GROUP else [shape]


def child(script, *args):
    """Run a script's hidden child mode with the time limit and return its exit code."""
    reason = available()
    if reason:
        print("error:", reason, file=sys.stderr)
        return 2
    try:
        return subprocess.run([sys.executable, "-X", "utf8", str(script), "--child", *map(str, args)], timeout=LIMIT).returncode
    except subprocess.TimeoutExpired:
        print(f"error: no answer from PowerPoint in {LIMIT} seconds. Look for an open dialog, close it and run again", file=sys.stderr)
        return 2
