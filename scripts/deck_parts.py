"""Build and check a parts library: a deck where each slide holds one editable part to copy into other decks.

    python scripts/deck_parts.py build my_parts.py library.pptx [--style style.json] [--title "Parts library"]
    python scripts/deck_parts.py check library.pptx [--style style.json]
    python scripts/deck_parts.py paste library.pptx target.pptx      (Windows with PowerPoint)
    python scripts/deck_parts.py chart library.pptx [--slides 3,4]   (Windows with PowerPoint and Excel)

build  runs the parts file as Python code, so only use files you trust. It defines
       PARTS = [(category, name, use, function), ...]; see examples/parts/sample_parts.py
check  one named part per slide, no pictures, chart sheets match the drawn values, connected lines, layout
paste  copies every part into a temporary copy of the target and compares size and text fit (replaces the clipboard)
chart  edits the first value of each chart sheet and checks that the chart and the totals follow
Exit codes: 0 no defect, 1 defect, 2 invalid input or an execution error. Existing files are never overwritten.
"""
import argparse
import io
import os
import pathlib
import re
import runpy
import shutil
import sys
import tempfile
import time
from collections import Counter

import openpyxl
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

import deck_check
import deck_style
import parts_kit
import ppt_com

LABEL = "Label"  # name of the caption group on every slide, which is not a part
NAME = re.compile(r"[^\W\d_][^\W_]*(?: [^\W_]+)*-\d{2} \S")


# ---------- build ----------
def make(parts, style, title="Parts library"):
    if not parts:
        raise ValueError("PARTS is empty")
    prs = Presentation()
    prs.slide_width, prs.slide_height = parts_kit.WIDE
    blank = prs.slide_layouts[6]
    for layout in list(prs.slide_layouts):
        if layout.name != blank.name:
            prs.slide_layouts.remove(layout)
    parts_kit.set_theme(prs, style)
    order = list(dict.fromkeys(p[0] for p in parts))
    first, count, rows = prs.slides.add_slide(blank), Counter(), []
    for category, name, use, draw in sorted(parts, key=lambda p: order.index(p[0])):
        count[category] += 1
        full = f"{category}-{count[category]:02} {name}"
        if not NAME.match(full):
            raise ValueError(f"category must be letters, digits and single spaces, starting with a letter: {category!r}")
        slide = prs.slides.add_slide(blank)
        rows.append((category, name, len(prs.slides)))
        label = parts_kit.Part(slide, LABEL, style)
        label.text(.5, .3, 12.3, .5, full, 20, anchor="middle", bold=True, color="primary_dark")
        label.text(.5, .78, 12.3, .35, use, 13, anchor="middle", color="muted")
        draw(parts_kit.Part(slide, full, style))
    guide = parts_kit.Part(first, "Guide", style)
    guide.text(.5, .3, 12.3, .6, title, 28, anchor="middle", bold=True, color="primary_dark")
    guide.text(.5, .95, 12.3, .75, "- Click a part once to select the whole group, copy it, and paste it with \"Keep Source Formatting\"\n"
               "- Edit tables and charts in place. Font sizes do not shrink with a part", 14, gap=3)
    # shortcut: four columns of 18 entries; a larger library lists the rest by section only
    columns = [[] for _ in range(4)]
    for category in order:
        entries = [(n, i) for c, n, i in rows if c == category]
        columns[min(range(4), key=lambda k: sum(len(e)+2 for _, e in columns[k]))].append((category, entries))
    for i, column in enumerate(columns):
        y = 1.95
        for category, entries in column:
            shown = entries[:max(0, int((7.1-y-.35)/.24))]
            if not shown:
                continue
            guide.box(.5+i*3.1, y, 2.95, .32, "primary_dark", category, bold=True)
            guide.text(.55+i*3.1, y+.36, 2.85, .24*len(shown), "\n".join(f"*{n}*  {name}" for name, n in shown), 11.5)
            y += .36+.24*len(shown)+.15
    sections, at = [("Guide", 0, 1)], 1
    for category in order:
        sections.append((category, at, at+count[category]))
        at += count[category]
    parts_kit.set_sections(prs, sections)
    info = prs.core_properties
    info.title, info.author, info.last_modified_by = title, "", ""
    return prs, dict(count)


def run_build(a):
    if os.path.lexists(a.out):
        raise FileExistsError(f"already exists: {a.out}")
    parts = runpy.run_path(a.parts).get("PARTS")
    if not isinstance(parts, list):
        raise ValueError("the parts file does not define PARTS")
    prs, count = make(parts, deck_style.load(a.style), a.title)
    prs.save(a.out)
    print(f"BUILD parts={sum(count.values())} {count}")
    return 0


# ---------- check ----------
def walk(shapes):
    for s in shapes:
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from walk(s.shapes)
        else:
            yield s


def check_chart(o):
    """Compare the embedded sheet with the values stored in the chart."""
    part = o.chart.part.chart_workbook.xlsx_part
    if part is None:
        return [("chart without sheet", o.name)], 0
    book, bad, formulas = openpyxl.load_workbook(io.BytesIO(part.blob)), [], 0
    for values in o.chart._chartSpace.iter(qn("c:val")):
        sheet, area = values.find(".//"+qn("c:f")).text.replace("$", "").rsplit("!", 1)
        sheet = book[sheet.strip("'")]
        found = sheet[area]
        cells = [c for row in found for c in row] if isinstance(found, tuple) else [found]
        drawn = {int(p.get("idx")): float(p.find(qn("c:v")).text) for p in values.iter(qn("c:pt"))}
        for i, cell in enumerate(cells):
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formulas += 1
                m = re.fullmatch(r"=SUM\((\w+:\w+)\)", cell.value)
                want = sum(x.value or 0 for row in sheet[m[1]] for x in row) if m else None
                if want is None or abs(want-drawn.get(i, 1e99)) > 1e-9:
                    bad.append(("total differs from chart", f"{o.name} {cell.coordinate}"))
                    break
            elif (cell.value is None) != (i not in drawn) or cell.value is not None and abs(cell.value-drawn[i]) > 1e-9:
                bad.append(("sheet differs from chart", f"{o.name} {cell.coordinate}"))
                break
    return bad, formulas


def check(path, style):
    prs = Presentation(path)
    bad, kinds, names, slides = [], Counter(), Counter(), list(prs.slides)[1:]
    for i, s in enumerate(slides, 2):
        at = f"slide {i}"
        parts = [o for o in s.shapes if o.name != LABEL]
        if len(parts) != 1:
            bad.append((at, "part count", len(parts)))
        for o in parts:
            names[o.name] += 1
            if not NAME.match(o.name):
                bad.append((at, "name format", o.name))
            if o.shape_type != MSO_SHAPE_TYPE.GROUP and not getattr(o, "has_table", False):
                bad.append((at, "not a group or table", o.name))
        found, _ = deck_check.slide_layout(s, prs.slide_width/deck_check.EMU, prs.slide_height/deck_check.EMU, style)
        bad += [(at, *x) for x in found]
        ids = {o.shape_id for o in walk(s.shapes)}
        for o in walk(s.shapes):
            if o._element.tag == qn("p:pic") or o._element.find(".//"+qn("a:blip")) is not None:
                bad.append((at, "picture", o.name))
            if o.has_text_frame and o.text_frame.text and o.text_frame.word_wrap is not True:
                bad.append((at, "word wrap off", o.name))
            if getattr(o, "has_table", False):
                kinds["tables"] += 1
            if o._element.tag == qn("p:cxnSp"):
                kinds["lines"] += 1
                for tag in ("a:stCxn", "a:endCxn"):
                    e = o._element.find(".//"+qn(tag))
                    if e is not None and int(e.get("id")) not in ids:
                        bad.append((at, "disconnected line", o.name))
            if getattr(o, "has_chart", False):
                kinds["charts"] += 1
                found, formulas = check_chart(o)
                kinds["formulas"] += formulas
                bad += [(at, *x) for x in found]
    bad += [("library", "duplicate name", k) for k, v in names.items() if v > 1]
    if not slides:
        bad.append(("library", "no parts", ""))
    return len(slides), dict(kinds), bad


def run_check(a):
    n, kinds, bad = check(a.library, deck_style.load(a.style))
    print("found:", kinds)
    return deck_check.report("PARTS", n, bad)


# ---------- PowerPoint ----------
def paste(library, target):
    bad, n = [], 0
    with ppt_com.powerpoint() as open_:
        source, deck = open_(library), open_(target)
        layout = deck.Slides(deck.Slides.Count).CustomLayout if deck.Slides.Count else deck.SlideMaster.CustomLayouts(1)
        for i in range(2, source.Slides.Count+1):
            for o in source.Slides(i).Shapes:
                if o.Name == LABEL:
                    continue
                n += 1
                slide, got = deck.Slides.AddSlide(deck.Slides.Count+1, layout), None
                for _ in range(4):  # other programs share the clipboard
                    try:
                        o.Copy()
                        got = slide.Shapes.Paste()
                        if got.Name == o.Name:
                            break
                        got.Delete()
                        got = None
                    except Exception:
                        got = None
                    time.sleep(.4)
                if got is None:
                    raise RuntimeError(f"slide {i}: paste failed 4 times, another program may be using the clipboard")
                if abs(got.Width-o.Width) > 1 or abs(got.Height-o.Height) > 1:
                    bad.append((f"slide {i}", "size changed after paste", o.Name))
                for x in ppt_com.leaves(got(1)):
                    if x.HasTextFrame and x.TextFrame.HasText:
                        t = x.TextFrame.TextRange
                        if t.BoundHeight > x.Height+3 or t.BoundWidth > x.Width+3:
                            bad.append((f"slide {i}", "text does not fit", x.Name))
    return deck_check.report("PASTE", n, bad)


def chart(library, slides):
    bad, n = [], 0
    with ppt_com.powerpoint() as open_:
        deck = open_(library, read_only=False, window=True)
        chosen = map(int, slides.split(",")) if slides else range(2, deck.Slides.Count+1)
        for i in chosen:
            for o in [y for x in deck.Slides(i).Shapes for y in ppt_com.leaves(x)]:
                if not o.HasChart:
                    continue
                n += 1
                c = o.Chart
                c.ChartData.Activate()
                time.sleep(1.5)  # writing before the sheet is ready makes PowerPoint show a dialog
                book = c.ChartData.Workbook
                sheet = book.Worksheets(1)
                value = float(sheet.Range("B2").Value)+7
                sheet.Range("B2").Value = value
                time.sleep(1)  # the chart still returns the old value right after the edit
                got, k = c.SeriesCollection(1).Values[0], c.SeriesCollection().Count
                cell, totals = sheet.Cells(2, 1+k), None
                if k > 1 and cell.HasFormula:
                    totals = cell.Value, c.SeriesCollection(k).Values[0], sum(sheet.Cells(2, j).Value or 0 for j in range(2, 1+k))
                book.Close()
                time.sleep(1.2)
                if abs(got-value) > 1e-6:
                    bad.append((f"slide {i}", "chart did not follow the sheet", o.Name))
                if totals and max(totals)-min(totals) > 1e-6:
                    bad.append((f"slide {i}", "total did not follow", o.Name))
    if not n:
        raise ValueError("no chart on the chosen slides")
    return deck_check.report("CHART", n, bad)


def in_child(mode, library, extra=""):
    for f in filter(None, (library, extra if mode == "paste" else "")):
        if not pathlib.Path(f).is_file():
            raise FileNotFoundError(f"not found: {f}")
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as td:
        copy = pathlib.Path(td)/"library.pptx"
        shutil.copyfile(library, copy)
        if mode == "paste":
            extra, target = pathlib.Path(td)/"target.pptx", extra
            shutil.copyfile(target, extra)
        return ppt_com.child(__file__, mode, copy, extra)


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    if argv[:1] == ["--child"]:
        return {"paste": paste, "chart": chart}[argv[1]](argv[2], argv[3])
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="mode", required=True)
    b = sub.add_parser("build")
    b.add_argument("parts")
    b.add_argument("out")
    b.add_argument("--style")
    b.add_argument("--title", default="Parts library")
    b.set_defaults(run=run_build)
    b = sub.add_parser("check")
    b.add_argument("library")
    b.add_argument("--style")
    b.set_defaults(run=run_check)
    b = sub.add_parser("paste")
    b.add_argument("library")
    b.add_argument("target")
    b.set_defaults(run=lambda a: in_child("paste", a.library, a.target))
    b = sub.add_parser("chart")
    b.add_argument("library")
    b.add_argument("--slides", default="", help="for example 3,4")
    b.set_defaults(run=lambda a: in_child("chart", a.library, a.slides))
    a = ap.parse_args(argv)
    return a.run(a)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    try:
        sys.exit(main())
    except Exception as e:
        print("error:", " ".join(str(e).split())[:300] or type(e).__name__, file=sys.stderr)
        sys.exit(2)
