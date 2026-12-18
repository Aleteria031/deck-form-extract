"""Run one synthetic control and three independent, single-edit regressions.

Usage: python make_synthetic.py OUTPUT_DIR [--engine PATH_TO_DECK_FORM_EXTRACT_PY]
Requires the faithful commands, python-pptx, PyMuPDF, NumPy and LibreOffice.
Use a fresh directory. No existing presentation or reference PDF is needed.
"""
import argparse
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from uuid import uuid4
from zipfile import ZipFile

import fitz
import numpy as np
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Pt

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")

HERE = Path(__file__).resolve().parent
AXES = "score,aspect,shape,type"
BOXES = {
    "blue": (130, 160, 310, 250),
    "orange": (250, 195, 405, 285),
    "circle": (460, 160, 520, 220),
    "frame": (90, 340, 620, 410),
    "line": (100, 440, 600, 455),
}


def require(ok, message):
    if not ok:
        raise ValueError(message)


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read(path):
    return json.loads(path.read_text(encoding="utf-8"))


def write(path, value):
    with path.open("x", encoding="utf-8", newline="\n") as out:
        json.dump(value, out, indent=2, allow_nan=False)
        out.write("\n")


def build(path, offset):
    prs = Presentation()
    prs.core_properties.author = prs.core_properties.last_modified_by = ""
    prs.slide_width, prs.slide_height = Pt(720 + 2 * offset), Pt(540)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    if not offset:
        for name, color in zip(BOXES, ("1667B2", "EA8424", "168764", None, None)):
            x, y, right, bottom = map(Pt, BOXES[name])
            if name == "line":
                shape = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x, y, right, bottom)
            else:
                kind = MSO_SHAPE.OVAL if name == "circle" else MSO_SHAPE.RECTANGLE
                shape = slide.shapes.add_shape(kind, x, y, right - x, bottom - y)
            for style in shape._element.xpath("p:style"):
                shape._element.remove(style)
            if color:
                shape.fill.solid()
                shape.fill.fore_color.rgb = RGBColor.from_string(color)
                shape.line.fill.background()
            else:
                if name == "frame":
                    shape.fill.background()
                shape.line.width = Pt(1)
                shape.line.color.rgb = RGBColor.from_string("26354A")

    text = slide.shapes.add_textbox(Pt(130 + offset), Pt(70), Pt(135), Pt(35))
    run = text.text_frame.paragraphs[0].add_run()
    run.text = "Sample"
    run.font.name, run.font.size, run.font.bold = "Segoe UI Light", Pt(18), False
    run.font.color.rgb = RGBColor.from_string("222222")
    with path.open("xb") as out:
        prs.save(out)


def inspect_pdf(path):
    # Resolve by geometry, since exporters can insert background paths.
    with fitz.open(path) as doc:
        page = doc[0]
        require(len(doc) == 1 and page.get_text().split() == ["Sample"], "Unexpected text layer")
        drawings = page.get_drawings()
        ids, paths = {}, {}
        for name, box in BOXES.items():
            matches = [(i, d) for i, d in enumerate(drawings, 1)
                       if max(abs(a - b) for a, b in zip(d["rect"], box)) < 0.15]
            require(len(matches) == 1, f"Ambiguous or missing path: {name}")
            i, paths[name] = matches[0]
            ids[name] = f"V{i}"
        blue, orange, circle = (paths[k] for k in ("blue", "orange", "circle"))
        require(blue["rect"].intersects(orange["rect"]) and blue["seqno"] < orange["seqno"]
                and blue["fill"] != orange["fill"]
                and blue["fill_opacity"] == orange["fill_opacity"] == 1, "Invalid overlap")
        ops = circle["items"]
        require(any(op[0] == "c" for op in ops) and circle["fill"]
                and (circle["closePath"] or ops[0][1] == ops[-1][-1]), "Invalid circle")
        require(abs(paths["frame"]["width"] - 1) < 0.02 and paths["line"]["color"],
                "Missing stroke")
        return ids


def mutate(normal, target, case, ids):
    slide = Presentation(normal).slides[0]
    shapes = {s.shape_id: s for s in slide.shapes}
    if case == "stroke":
        frame = shapes[ids["frame"]]
        require(abs(frame.line.width.pt - 1) < 0.02, "Expected a one-point stroke")
        frame.line.width = Pt(10)
    elif case == "order":
        back, front = (shapes[ids[k]]._element for k in ("blue", "orange"))
        require(back.getnext() is front, "Expected adjacent rectangles")
        back.addprevious(front)
    elif case == "aspect":
        circle = shapes[ids["circle"]]
        width = round(circle.width * 1.15)
        circle.left = round(circle.left + (circle.width - width) / 2)
        circle.width = width
    else:
        raise ValueError("Unknown edit")

    # Keep every other package part byte-for-byte identical to the control.
    part = str(slide.part.partname).lstrip("/")
    with ZipFile(normal) as src, ZipFile(target, "x") as dst:
        for info in src.infolist():
            data = slide.part.blob if info.filename == part else src.read(info)
            dst.writestr(info, data)


def pixels(path):
    with fitz.open(path) as doc:
        pix = doc[0].get_pixmap(colorspace=fitz.csRGB, alpha=False)
        return np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    parser.add_argument("--engine", type=Path, default=HERE.parents[1] / "scripts/deck_form_extract.py")
    args = parser.parse_args()
    root = args.output.resolve()
    engine = args.engine.resolve(strict=True)
    require(root != HERE and HERE not in root.parents, "Select an output directory outside the example")
    root.mkdir(parents=True, exist_ok=True)
    require(not any((root / f).exists() for f in ("reference.pdf", "result.json", "commands.jsonl",
                "profile.json", "prepared.pptx", "reference.pptx")), "Use a fresh output directory")
    office = (shutil.which("soffice.com") or shutil.which("soffice") or
              shutil.which("C:/Program Files/LibreOffice/program/soffice.exe"))
    require(office, "LibreOffice is required for rendering. Install it and put soffice on PATH.")

    def run(command, allowed=(0,), temp=None):
        env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1", PYTHONUTF8="1")
        if temp is not None:
            env.update(TMP=str(temp), TEMP=str(temp), TMPDIR=str(temp))
        p = subprocess.run(command, cwd=root, env=env, timeout=240, capture_output=True,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        with (root / "commands.jsonl").open("a", encoding="utf-8") as log:
            log.write(json.dumps(dict(argv=list(map(str, command)), rc=p.returncode,
                                      stdout=p.stdout.decode("utf-8", "replace"),
                                      stderr=p.stderr.decode("utf-8", "replace"))) + "\n")
        require(p.returncode in allowed, f"Unexpected exit {p.returncode}. See commands.jsonl")
        return p.returncode

    build(root / "reference.pptx", 0)
    build(root / "prepared.pptx", 120)
    work = Path(tempfile.gettempdir()) / ("lo-" + uuid4().hex[:12])
    work.mkdir(mode=0o777 if os.name == "nt" else 0o700)
    try:
        run([office, "-env:UserInstallation=" + work.as_uri(), "--headless", "--norestore",
             "--convert-to", "pdf", "--outdir", str(root), "reference.pptx"], temp=work)
    finally:
        shutil.rmtree(work)
    source = inspect_pdf(root / "reference.pdf")
    profile = read(HERE / "profile.json")
    profile["faithful"].update(pdf_sha256=sha(root / "reference.pdf"),
                               source_sha256=sha(root / "prepared.pptx"))
    write(root / "profile.json", profile)

    cli = [sys.executable, "-B", "-X", "utf8", engine]
    run(cli + ["faithful-extract", "profile.json", "--manifest", "manifest.json"])
    run(cli + ["faithful-aspect", "profile.json", "--deck", "vector.pptx",
               "--manifest", "manifest.json", "--out", "normal.pptx", "--log", "fix.json"])
    normal = root / "normal.pptx"
    fix = read(root / "fix.json")
    mapped = {v["id"]: v["shape_id"] for v in fix["pages"][0]["vectors"]}
    ids = {k: mapped[v] for k, v in source.items()}
    require(fix["deck_sha256"] == sha(normal) and
            any(t["shape_id"] == ids["circle"] for t in fix["targets"]), "Missing locked circle")

    def check(case, baseline=False):
        deck = normal if baseline else root / (case + ".pptx")
        cmd = cli + ["faithful-check", "profile.json", "--deck", deck.name,
                     "--out", case, "--axes", AXES]
        rc = run(cmd if baseline else cmd + ["--baseline", "baseline"], (0, 1))
        folder = root / case
        result = read(folder / "result.json")
        require(rc == result["rc"] and result["deck_sha256"] == sha(deck)
                and not result["render"]["reused"] and result["render"]["pdf_sha256"] ==
                sha(folder / "render.pdf"), "Invalid check receipt")
        rows = {}
        for axis in AXES.split(","):
            path = folder / (axis + ".json")
            require(sha(path) == result["files"][axis]["sha256"], "Changed axis report")
            rows[axis] = read(path)["slides"][0]
        failed = {key: row["reasons"] + row.get("regressions", [])
                  for key, row in rows.items() if not row["passed"]}
        score, aspect, shape, text = (rows[k] for k in AXES.split(","))
        require(score["basis"] == "masked" and (baseline or
                result["thresholds"]["score_mode"] == "per_slide"), "Invalid score comparison")
        matches = {p["source"]: p["shape"] for p in shape["pairs"]}
        # The open line is extracted but excluded from closed-path comparisons.
        covered = all(matches.get(source[k]) == ids[k] for k in ids if k != "line")
        return dict(deck=deck.name, sha256=sha(deck), rc=rc, failed_axes=list(failed),
                    reasons=failed, score=score["score"], basis=score["basis"],
                    delta=score.get("delta"), order_rate=shape["order_rate"],
                    overlap_pairs=shape["overlap_pairs"], inversions=shape["inversions"],
                    effect_errors=shape["effect_errors"], outside=aspect["outside"],
                    text_pairs=text["matched"], covered=covered, report=case + "/result.json")

    baseline = check("baseline", True)
    require(baseline["rc"] == 0 and baseline["covered"] and baseline["overlap_pairs"] > 0
            and baseline["text_pairs"] == 1, "Invalid control")
    reference = pixels(root / "baseline/render.pdf")
    cases = {}
    for case in ("stroke", "order", "aspect", "normal"):
        require(sha(normal) == baseline["sha256"], "The control changed")
        if case != "normal":
            mutate(normal, root / (case + ".pptx"), case, ids)
        row = cases[case] = check(case)
        changed = np.any(pixels(root / case / "render.pdf") != reference, axis=2)
        row["changed_pixels"] = int(changed.sum())
        errors = row["reasons"]
        if case == "normal":
            ok = row["rc"] == 0 and not errors and row["delta"] >= 0 and not changed.any()
        else:
            ok = (row["rc"] == 1 and row["sha256"] != baseline["sha256"] and changed.any())
            if case == "stroke":
                ok = (ok and "below baseline" in errors.get("score", []) and row["delta"] < 0
                      and changed[330:420, 200:750].any())
            elif case == "order":
                ok = (ok and "order" in errors.get("shape", []) and row["order_rate"] < 1
                      and any(set(pair[2:]) == {ids["blue"], ids["orange"]}
                              for pair in row["inversions"]))
            else:
                ok = (ok and "ratio" in errors.get("aspect", []) and
                      any(p["shape"] == ids["circle"] and p["source"] == source["circle"]
                          and abs(p["relative_error"] - 0.15) < 0.001 for p in row["outside"]))
        row["as_expected"] = bool(ok and row["covered"] and row["text_pairs"] == 1)
        print(f"{case}: rc={row['rc']} failed={row['failed_axes']} expected={row['as_expected']}")

    detected = sum(cases[k]["as_expected"] for k in ("stroke", "order", "aspect"))
    passed = cases["normal"]["as_expected"] and detected == 3
    run(cli + ["faithful-report", "--result", "normal/result.json",
               "--out", "report.md", "--json", "summary.json"])
    write(root / "result.json", dict(passed=passed, detected=detected, axes=AXES, source_ids=source,
                                     shape_ids=ids, baseline=baseline, cases=cases))
    return 0 if passed else 1


if __name__ == "__main__":
    sys.exit(main())
