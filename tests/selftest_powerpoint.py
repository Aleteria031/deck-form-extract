"""Self-test for the checks that drive PowerPoint. Windows with PowerPoint, Excel and pywin32 only.

Close dialogs in PowerPoint first. The paste check replaces the clipboard.
"""
import pathlib
import subprocess
import sys
import tempfile

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")
ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path[:0] = [str(ROOT/"scripts")]

from pptx import Presentation  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402

import ppt_com  # noqa: E402

RESULTS = []


def ok(name, code, *args):
    r = subprocess.run([sys.executable, "-X", "utf8", *map(str, args)], capture_output=True, text=True, encoding="utf-8")
    RESULTS.append(r.returncode == code)
    print(name.ljust(60), "PASS" if RESULTS[-1] else f"FAIL exit {r.returncode}\n{r.stdout}{r.stderr}", flush=True)


def main():
    if reason := ppt_com.available():
        print("error:", reason)
        return 2
    parts, check = ROOT/"scripts"/"deck_parts.py", ROOT/"scripts"/"deck_check.py"
    with tempfile.TemporaryDirectory() as td:
        tmp = pathlib.Path(td)
        lib, target, tight = tmp/"library.pptx", tmp/"target.pptx", tmp/"tight.pptx"
        ok("Build the example library", 0, parts, "build", ROOT/"examples"/"parts"/"sample_parts.py", lib)
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(target)
        prs = Presentation(lib)
        g = next(s for s in prs.slides[5].shapes if s.name.startswith("Compare"))
        box = next(o for o in g.shapes if o.has_text_frame and "Paper" in o.text_frame.text)
        for p in box.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(60)
        prs.save(tight)
        before = {f: f.read_bytes() for f in (lib, target)}
        ok("Edit, save and reopen", 0, check, "reopen", lib)
        ok("Every part pastes with its size and text fit", 0, parts, "paste", lib, target)
        ok("Text that no longer fits is caught", 1, parts, "paste", tight, target)
        ok("Charts and totals follow the data sheet", 0, parts, "chart", lib)
        broken = tmp/"broken.pptx"
        broken.write_bytes(lib.read_bytes()[:2000])
        ok("A damaged file is an error", 2, check, "reopen", broken)
        RESULTS.append(all(f.read_bytes() == b for f, b in before.items()))
        print("Input files are unchanged".ljust(60), "PASS" if RESULTS[-1] else "FAIL")
    print(f"SELFTEST cases={len(RESULTS)} failed={RESULTS.count(False)}")
    return 0 if all(RESULTS) else 1


if __name__ == "__main__":
    sys.exit(main())
