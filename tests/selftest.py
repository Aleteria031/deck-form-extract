#!/usr/bin/env python
"""End-to-end self-test: build the synthetic 4:3 deck, extract a 16:9 template, check it.

Each check prints one line ending in PASS or FAIL. The last line is
`SELFTEST cases=N failed=M`; the exit code is 0 only when nothing failed.
Everything runs in a temporary folder; the repository is not written to.

    python tests/selftest.py
"""
from __future__ import annotations

import json
import re
import shutil
import subprocess
import sys
import tempfile
import traceback
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
ENGINE = ROOT / "scripts" / "deck_form_extract.py"
EXAMPLES = ROOT / "examples"
sys.path.insert(0, str(EXAMPLES))
sys.path.insert(0, str(ROOT / "scripts"))

from lxml import etree  # noqa: E402
from pptx import Presentation  # noqa: E402

import make_sample_deck  # noqa: E402

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
OLD_W, NEW_W = 9144000, 12192000
DELTA, K = NEW_W - OLD_W, NEW_W / OLD_W

RESULTS: list[tuple[str, bool]] = []

# Details can quote deck text; never let the console code page crash the run.
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, bool(ok)))
    print(f"{name:<62} {'PASS' if ok else 'FAIL'}" + (f"  ({detail})" if detail and not ok else ""))


def summary() -> int:
    failed = sum(1 for _n, ok in RESULTS if not ok)
    print(f"SELFTEST cases={len(RESULTS)} failed={failed}")
    return 1 if failed else 0


def _crash(kind, value, tb):
    traceback.print_exception(kind, value, tb)
    RESULTS.append(("harness", False))
    print(f"[FAIL] harness exception {kind.__name__}: {value}")
    summary()
    sys.exit(1)


sys.excepthook = _crash


def run(*args) -> subprocess.CompletedProcess:
    return subprocess.run([sys.executable, str(ENGINE), *map(str, args)],
                          capture_output=True, text=True, encoding="utf-8", errors="replace")


def shape(tree, name):
    for el in tree:
        nv = el.find(".//" + P + "cNvPr")
        if nv is not None and nv.get("name") == name:
            xfrm = el.find(".//" + A + "xfrm")
            if xfrm is None:
                xfrm = el.find(P + "xfrm")
            off, ext = xfrm.find(A + "off"), xfrm.find(A + "ext")
            return el, int(off.get("x")), int(ext.get("cx"))
    raise KeyError(name)


def xml_parts(path: Path) -> dict[str, str]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n).decode("utf-8", "replace") for n in z.namelist()
                if n.endswith(".xml") or n.endswith(".rels")}


def make_case(tmp: Path, **overrides) -> Path:
    """Write the sample deck, hook and a profile (with overrides) into tmp."""
    tmp.mkdir(parents=True, exist_ok=True)
    make_sample_deck.build(tmp / "sample_4x3.pptx")
    shutil.copy(EXAMPLES / "sample_layouts.py", tmp)
    prof = json.loads((EXAMPLES / "sample_profile.json").read_text(encoding="utf-8"))
    prof.update(overrides)
    path = tmp / "profile.json"
    path.write_text(json.dumps(prof), encoding="utf-8")
    return path


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="deckform-"))
    try:
        return cases(tmp)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def faithful_cases(tmp: Path) -> None:
    for i, verb in enumerate(("extract", "aspect", "check", "report"), 26):
        command = "faithful-" + verb
        result = run(command, "--help")
        check(f"C{i} {command} --help", result.returncode == 0 and command in result.stdout,
              result.stderr[-300:])

    example = EXAMPLES / "faithful"
    out = tmp / "faithful"
    result = subprocess.run([sys.executable, str(example / "make_synthetic.py"), str(out)],
                            capture_output=True, text=True, encoding="utf-8", errors="replace")
    messages = (result.stderr.strip() or result.stdout.strip()).splitlines()
    detail = messages[-1] if messages else f"Example exited {result.returncode}"
    manifest = out / "manifest.json"
    check("C30 Valid faithful profile produces a vector deck and manifest",
          manifest.is_file() and (out / "vector.pptx").is_file(), detail)

    profile = json.loads((example / "profile.json").read_text(encoding="utf-8"))
    profile["faithful"]["unknown_option"] = True
    bad = tmp / "invalid.json"
    bad.write_text(json.dumps(profile), encoding="utf-8")
    rejected = run("faithful-extract", bad, "--manifest", tmp / "invalid-map.json")
    check("C31 Unknown faithful key is rejected", rejected.returncode == 2
          and "Unknown ['unknown_option']" in rejected.stderr, rejected.stderr[-300:])

    path = out / "result.json"
    data = json.loads(path.read_text(encoding="utf-8")) if path.is_file() else {}
    for i, (name, axis) in enumerate((("normal", None), ("stroke", "score"),
                                      ("order", "shape"), ("aspect", "aspect")), 32):
        row = data.get("cases", {}).get(name, {})
        failed = row.get("failed_axes", [])
        expected = axis in failed if axis else not failed
        check(f"C{i} Synthetic {name} (expected {axis or 'pass'})",
              row.get("rc") == int(axis is not None) and expected and row.get("as_expected"),
              str(row.get("reasons", detail)))
    check("C36 Example completes with no renderer side files",
          result.returncode == 0 and data.get("passed") and not list(out.rglob("dep-*.d")), detail)
    report = out / "report.md"
    check("C37 Faithful report confirms the normal control",
          report.is_file() and "Overall PASS" in report.read_text(encoding="utf-8"), detail)


def cases(tmp: Path) -> int:
    profile = make_case(tmp / "main")
    src = tmp / "main" / "sample_4x3.pptx"
    out = tmp / "main" / "out" / "sample_template.pptx"
    sample = tmp / "main" / "out" / "sample_template_sample.pptx"
    src_parts = xml_parts(src)

    res = run(profile, "--sample")
    check("C1 Engine run exits 0", res.returncode == 0, res.stdout[-300:] + res.stderr[-300:])
    check("C2 Template and sample deck are written", out.exists() and sample.exists())
    if not out.exists():
        return summary()

    prs = Presentation(str(out))
    check("C3 Slide size is 16:9 (12192000 x 6858000)",
          (prs.slide_width, prs.slide_height) == (NEW_W, 6858000))

    master_tree = prs.slide_masters[0].element.find(P + "cSld").find(P + "spTree")
    _e, x, cx = shape(master_tree, "Header Band")
    check("C4 Full-bleed band is stretched to the new width", (x, cx) == (0, NEW_W))
    _e, x, _cx = shape(master_tree, "Page Badge")
    check("C5 Right-anchored badge moves right by the width change",
          x == round(10 * 914400 - 0.65 * 914400) + DELTA)
    _e, x, _cx = shape(master_tree, "Corner Mark")
    check("C6 Left-anchored mark stays put", x == round(0.4 * 914400))

    layout = [l for l in prs.slide_masters[0].slide_layouts if l.name == "Title Only"][0]
    lt = layout.element.find(P + "cSld").find(P + "spTree")
    _e, _x, cx = shape(lt, "Title 1")
    check("C7 Layout title grows by the width change", cx == round(9.0 * 914400) + DELTA)
    _e, x, cx = shape(lt, "Background")
    check("C8 Background picture covers the new width", (x, cx) == (0, NEW_W))
    el, _x, _cx = shape(lt, "Footer Text")
    words = "".join(t.text or "" for t in el.iter(A + "t"))
    check("C9 Layout footer wording is replaced by the token", words == "Footer text", words)

    names = [l.name for l in prs.slide_masters[0].slide_layouts]
    check("C10 Custom layout from the hook is added", "Cover" in names)

    slides = list(prs.slides)
    captions = {t.text for s in slides for t in s.shapes._spTree.iter(A + "t")}
    want = {h[0] for h in json.loads(profile.read_text(encoding="utf-8"))["harvest"]}
    check("C11 Every harvested part is on the palette", want <= captions, str(want - captions))

    ovals = [e for s in slides for e in s.shapes._spTree.iter(P + "sp")
             if (g := e.find(".//" + A + "prstGeom")) is not None and g.get("prst") == "ellipse"]
    round_ok = ovals and all(
        (ext := e.find(".//" + A + "ext")).get("cx") == ext.get("cy") for e in ovals)
    check("C12 Circles stay circles (width = height)", bool(round_ok), f"{len(ovals)} ovals")

    src_tbl = etree.fromstring(src_parts["ppt/slides/slide4.xml"].encode())
    src_cols = sum(int(c.get("w")) for c in src_tbl.iter(A + "gridCol"))
    out_cols = [sum(int(c.get("w")) for c in s.shapes._spTree.iter(A + "gridCol")) for s in slides]
    out_cols = [c for c in out_cols if c]
    check("C13 Table columns widen with the page (sum of gridCol)",
          len(out_cols) == 1 and abs(out_cols[0] - src_cols * K) <= 3, f"{src_cols} -> {out_cols}")

    src_prs = Presentation(str(src))
    src_texts = {t.text for s in list(src_prs.slides)[1:] for t in s.shapes._spTree.iter(A + "t")}
    kept = {t for t in src_texts if t not in {"01", "02", "03"}} & captions
    labels = {"Label", "One-line subtitle", "One line of body text"}
    check("C14 Harvested text is replaced by generic labels",
          len(src_texts) > 5 and not kept and labels <= captions, str(kept))

    out_parts = xml_parts(out)
    for word in ("Sample Deck Co.", "Project Nimbus", "Collect field notes", "Shadowed note card"):
        assert any(word in v for v in src_parts.values()), f"positive control missing: {word}"
    left = [w for w in ("Sample Deck Co.", "Project Nimbus", "Collect field notes",
                        "Shadowed note card") if any(w in v for v in out_parts.values())]
    check("C15 No source wording in any part of the template", not left, str(left))

    bad = []
    for s in slides:
        tree = s.shapes._spTree
        for tag in ("buBlip", "blipFill", "outerShdw"):
            bad += [tag for _ in tree.iter(A + tag)]
        bad += ["pic" for _ in tree.iter(P + "pic")]
        rids = set(s.part.rels.keys())
        bad += [v for node in tree.iter() for k, v in node.attrib.items()
                if k.startswith(R) and v not in rids]
    check("C16 No pictures, picture bullets, fills, shadows or broken rIds on palette", not bad,
          str(bad[:5]))

    dup = []
    for owner in [*slides, *prs.slide_masters[0].slide_layouts]:
        ids = [nv.get("id") for nv in owner.element.iter(P + "cNvPr")]
        if len(ids) != len(set(ids)):
            dup.append(owner.name if hasattr(owner, "name") and owner.name else "slide")
    check("C17 Shape ids are unique on every slide and layout", not dup, str(dup))

    office = [n for n, v in out_parts.items() if "4F81BD" in v]
    assert any("4F81BD" in v for v in src_parts.values()), "positive control missing: 4F81BD"
    check("C18 Office default colour 4F81BD is remapped everywhere", not office, str(office))

    import deck_form_extract as engine
    check("C19 Document properties are reset (template and sample)",
          engine.docprops_residue(out) == [] and engine.docprops_residue(sample) == [])
    check("C20 Source document properties were present (positive control)",
          engine.docprops_residue(src) != [])

    res = run(profile, "--selftest")
    check("C21 Engine --selftest passes on the template", res.returncode == 0, res.stdout[-200:])
    res = run("--docprops-selftest")
    check("C22 Engine --docprops-selftest passes", res.returncode == 0, res.stdout[-200:])

    # Negative control: a banned colour that the template really contains must fail --selftest.
    banned = make_case(tmp / "banned", banned_colors=["E07A3F"])
    run(banned, "--no-stencil")
    res = run(banned, "--selftest")
    check("C23 banned_colors makes --selftest fail when the colour is present",
          res.returncode == 1 and "E07A3F" in res.stdout, res.stdout[-200:])

    custom = make_case(tmp / "labels", labels={"short": "Tag", "medium": "Subhead",
                                               "long": "Body line"})
    res = run(custom)
    words = {t.text for s in Presentation(str(tmp / "labels" / "out" / "sample_template.pptx")).slides
             for t in s.shapes._spTree.iter(A + "t")}
    check("C24 Profile labels replace the default generic labels",
          res.returncode == 0 and {"Tag", "Subhead", "Body line"} <= words
          and not words & {"Label", "One-line subtitle", "One line of body text"})

    check("C25 Source deck is left unchanged", xml_parts(src) == src_parts)
    faithful_cases(tmp)
    return summary()


if __name__ == "__main__":
    raise SystemExit(main())
