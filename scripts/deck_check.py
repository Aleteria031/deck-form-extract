"""Independent checks for any .pptx file.

    python scripts/deck_check.py text --source source.pdf --deck out.pptx [--pages 1,3-5] [--slides 1-4] [--map tables.json] [--ignore CHARS]
    python scripts/deck_check.py layout deck.pptx [--slides 1,3] [--style style.json]
    python scripts/deck_check.py reopen deck.pptx [more.pptx]      (Windows with PowerPoint)

text    counts characters of the source PDF or PPTX that are missing in the deck
layout  finds shapes and text outside the slide, overlapping text, and straight lines crossing text
reopen  edits and saves a copy in PowerPoint, opens it again and compares it
Exit codes: 0 no defect, 1 defect, 2 invalid input or an execution error.
"""
import argparse
import json
import pathlib
import shutil
import sys
import tempfile
import unicodedata
from collections import Counter, defaultdict
from itertools import combinations

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

import deck_style
import ppt_com

EMU = 12700  # per point
TOL = 2      # overlap in points that is accepted
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"


def numbers(text):
    out = []
    for part in text.split(","):
        a, _, b = part.partition("-")
        first, last = int(a), int(b or a)
        if first < 1 or last < first:
            raise ValueError(f"invalid range: {part}")
        out += range(first, last+1)
    return list(dict.fromkeys(out))


def pick(wanted, total, what):
    if wanted and max(wanted) > total:
        raise ValueError(f"{what} {max(wanted)} does not exist, there are {total}")
    return wanted or list(range(1, total+1))


# ---------- text ----------
def clean(text):
    """Same form for both sides: compatibility characters unified, spaces and invisible marks dropped."""
    return "".join(c for c in unicodedata.normalize("NFKC", text) if not c.isspace() and unicodedata.category(c) not in ("Cf", "Cc"))


def slide_text(shapes):
    for s in shapes:
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from slide_text(s.shapes)
        elif getattr(s, "has_table", False) and s.has_table:
            yield from (c.text for row in s.table.rows for c in row.cells if not c.is_spanned)
        elif getattr(s, "has_chart", False) and s.has_chart:
            root = s.chart._chartSpace
            yield from (t.text or "" for t in root.iter(qn("a:t")))
            yield from (v.text or "" for cache in root.iter(C+"strCache") for v in cache.iter(C+"v"))
        elif s.has_text_frame:
            yield s.text_frame.text


def pdf_text(path, pages, boxes=None):
    import pymupdf
    with pymupdf.open(path) as doc:
        if not doc.is_pdf or doc.needs_pass:
            raise ValueError("not a readable PDF")
        out = []
        for n in pick(pages, len(doc), "page"):
            page = doc[n-1]
            if page.rotation:
                page.remove_rotation()
            words = page.get_text("rawdict", flags=pymupdf.TEXTFLAGS_RAWDICT & ~pymupdf.TEXT_PRESERVE_IMAGES)["blocks"]
            units = []
            for b in words:
                for line in b.get("lines", []):
                    text = ""
                    for ch in (ch for sp in line["spans"] for ch in sp["chars"]):
                        x, y = (ch["bbox"][0]+ch["bbox"][2])/2, (ch["bbox"][1]+ch["bbox"][3])/2
                        inside = boxes is None or any(q[0] <= x <= q[2] and q[1] <= y <= q[3] for q in boxes[n])
                        text += ch["c"] if inside else " "
                    units.append(text)
            out.append((f"page {n}", units))
        return out


def deck_text(path, slides, what="slide"):
    prs = Presentation(path)
    every = list(prs.slides)
    return [(f"{what} {n}", list(slide_text(every[n-1].shapes))) for n in pick(slides, len(every), what)]


def unreadable(units):
    """Characters that show as boxes: replacement marks, private use, stray control codes."""
    return Counter(f"U+{ord(c):04X}" for t in units for c in t
                   if c == "\ufffd" or unicodedata.category(c) == "Co" or unicodedata.category(c) == "Cc" and c not in "\n\r\t\v")


def compare_text(source, deck, ignore="", exact=False):
    """source and deck are [(label, [text, ...]), ...]. Pairs are compared one to one when the counts match.

    With exact, characters that are only in the deck are a defect too, for example a table placed twice.
    """
    if len(source) != len(deck):
        print(f"note: {len(source)} source pages and {len(deck)} slides, compared as one pool. Use --pages and --slides to pair them")
        source = [("all pages", [t for _, u in source for t in u])]
        deck = [("all slides", [t for _, u in deck for t in u])]
    bad, judged, skip = [], 0, set(clean(ignore))
    for (a, left), (b, right) in zip(source, deck):
        for code, n in unreadable(right).items():
            bad.append((b, "unreadable character", f"{code} x{n}"))
        want, have = (Counter(c for t in u for c in clean(t) if c not in skip) for u in (left, right))
        if not want:
            print(f"note: {a} has no readable text and was not judged")
            continue
        judged += 1
        gone = want-have
        body = "\n".join(clean(t) for t in right)
        words = [w for t in left for w in t.split() if clean(w) and clean(w) not in body]
        if gone:
            bad.append((b, "missing characters", f"{sum(gone.values())} from {a}: {''.join(sorted(gone))[:40]} | look at: {', '.join(words[:8])}"))
        elif words:
            print(f"note: {b} has all characters of {a}, but these words are split or changed: {', '.join(words[:8])}")
        extra = sum((have-want).values())
        if extra and exact:
            bad.append((b, "extra characters", f"{extra} that are not in the tables of {a}"))
        elif extra:
            print(f"note: {b} has {extra} characters that are not in {a}")
    return judged, bad


def run_text(a):
    boxes, pages, slides = None, numbers(a.pages) if a.pages else None, numbers(a.slides) if a.slides else None
    is_pdf = pathlib.Path(a.source).suffix.lower() == ".pdf"
    if a.map:
        if not is_pdf or pages or slides:
            raise ValueError("--map needs a PDF source and replaces --pages and --slides")
        boxes, where = defaultdict(list), {}
        for t in json.loads(pathlib.Path(a.map).read_text("utf-8"))["tables"]:
            boxes[t["page"]].append(t["box"])
            where[t["page"]] = t["slide"]
        if not where:
            raise ValueError("the map holds no table")
        pages, slides = list(where), list(where.values())
    source = pdf_text(a.source, pages, boxes) if is_pdf else deck_text(a.source, pages, "source slide")
    judged, bad = compare_text(source, deck_text(a.deck, slides), a.ignore, exact=bool(a.map))
    if not judged and not bad:
        raise ValueError("the source has no readable text (scanned or outlined), nothing was compared")
    return report("TEXT", judged, bad)


# ---------- layout ----------
def flat(shapes, f=lambda x, y: (x, y), k=(1, 1), rot=False):
    """(shape, left, top, right, bottom, rotated) in points on the slide, with group coordinates resolved."""
    for s in shapes:
        turn = rot or bool(getattr(s, "rotation", 0) or 0)
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            x = s._element.grpSpPr.find(qn("a:xfrm"))
            o, e, co, ce = (x.find(qn("a:"+t)) for t in ("off", "ext", "chOff", "chExt")) if x is not None else (None,)*4
            if ce is None:
                yield from flat(s.shapes, f, k, turn)
                continue
            ox, oy, cx, cy = int(o.get("x")), int(o.get("y")), int(co.get("x")), int(co.get("y"))
            kx, ky = (int(e.get(a))/(int(ce.get(a)) or 1) for a in ("cx", "cy"))

            def g(u, v, f=f, a=(ox, oy, cx, cy, kx, ky)):
                return f(a[0]+(u-a[2])*a[4], a[1]+(v-a[3])*a[5])
            yield from flat(s.shapes, g, (k[0]*kx, k[1]*ky), turn)
        elif s.left is not None:
            x, y = f(s.left, s.top)
            yield s, x/EMU, y/EMU, (x+s.width*k[0])/EMU, (y+s.height*k[1])/EMU, turn


def line_widths(p, size, style):
    """Width of each forced line, measured run by run."""
    out = [0]
    for e in p._p:
        if e.tag == qn("a:br"):
            out.append(0)
        elif e.tag in (qn("a:r"), qn("a:fld")):
            q, text = e.find(qn("a:rPr")), e.findtext(qn("a:t")) or ""
            get = (lambda key, d: int(q.get(key) or d)) if q is not None else (lambda key, d: int(d))
            bold = q is not None and q.get("b") in ("1", "true")
            out[-1] += style.width(text, get("sz", size*100)/100, bold) + len(text)*get("spc", 0)/100
    return out


def ink(s, left, top, right, bottom, style):
    """Estimated box of the visible text. None without text, False when the size is inherited."""
    if not s.has_text_frame or not any(c.isalnum() for c in s.text_frame.text):
        return None
    tf = s.text_frame
    ml, mr, mt, mb = (v/EMU for v in (tf.margin_left, tf.margin_right, tf.margin_top, tf.margin_bottom))
    room, h, w, align = right-left-ml-mr, 0, 0, None
    for p in tf.paragraphs:
        size = max((r.font.size.pt for r in p.runs if r.font.size), default=0)
        if not size:
            if p.runs:
                return False
            size = 12
        if p.text.strip():
            align = align or str(p.alignment)
        indent = int((p._p.pPr.get("marL") if p._p.pPr is not None else 0) or 0)/EMU
        n = 0
        for one in line_widths(p, size, style):
            n += 1 if tf.word_wrap is False or room <= indent else max(1, -(-(one-1)//(room-indent)))
            w = max(w, one+indent)
        sp = p.line_spacing
        h += n*(sp.pt if hasattr(sp, "pt") else size*1.2*(sp or 1))
        h += p.space_before.pt if hasattr(p.space_before, "pt") else 0
    if tf.word_wrap is not False:
        w = min(w, room)
    align, anchor = str(align), str(tf.vertical_anchor)
    x = right-mr-w if "RIGHT" in align else (left+ml+right-mr-w)/2 if "CENTER" in align else left+ml
    y = bottom-mb-h if "BOTTOM" in anchor else (top+mt+bottom-mb-h)/2 if "MIDDLE" in anchor else top+mt
    return x, y, x+w, y+h


def crosses(a, b, box):
    """True when segment a-b passes through the box (Liang-Barsky clipping)."""
    d, lo, hi = (b[0]-a[0], b[1]-a[1]), 0, 1
    for i in (0, 1):
        for sign, room in ((-1, a[i]-box[i]), (1, box[i+2]-a[i])):
            e = sign*d[i]
            if e == 0:
                if room < 0:
                    return False
            elif e < 0:
                lo = max(lo, room/e)
            else:
                hi = min(hi, room/e)
    return lo < hi


def slide_layout(slide, width, height, style):
    """Return (defects, number of texts not measured). A shape bleeding over the edge without text is a normal design."""
    bad, texts, lines, skipped = [], [], [], 0

    def label(o):
        return f"{o.name} \"{o.text_frame.text[:16]}\"".replace("\n", " ").replace("\v", " ")

    for z, (o, l, t, r, b, turn) in enumerate(flat(slide.shapes)):
        gone = r < 0 or b < 0 or l > width or t > height
        if gone:
            bad.append(("outside slide", o.name))
        if o._element.tag == qn("p:cxnSp"):
            geom = o._element.spPr.find(qn("a:prstGeom"))
            if not turn and geom is not None and geom.get("prst") in ("line", "straightConnector1"):
                x = o._element.spPr.find(qn("a:xfrm"))
                u = (r, l) if x.get("flipH") == "1" else (l, r)
                v = (b, t) if x.get("flipV") == "1" else (t, b)
                lines.append((z, o.name, (u[0], v[0]), (u[1], v[1])))
            continue
        q = ink(o, l, t, r, b, style)
        if q is False or q and turn:
            skipped += 1
        elif q:
            filled = any(o._element.spPr.find(qn(f)) is not None for f in ("a:solidFill", "a:gradFill"))
            texts.append((o, q, z if filled else -1))
            if not gone and (min(q[:2]) < -TOL or q[2] > width+TOL or q[3] > height+TOL):
                bad.append(("outside slide", o.name))
    for (a, p, _), (b, q, _) in combinations(texts, 2):
        if min(p[2], q[2])-max(p[0], q[0]) > TOL and min(p[3], q[3])-max(p[1], q[1]) > TOL*2:
            bad.append(("text overlap", f"{label(a)} / {label(b)}"))
    for z, name, a, b in lines:
        for o, q, top in texts:
            if top > z:
                continue  # the line runs behind a filled shape
            box = q[0]+TOL, q[1]+TOL*2, q[2]-TOL, q[3]-TOL*2
            if box[0] < box[2] and box[1] < box[3] and crosses(a, b, box):
                bad.append(("line crosses text", f"{name} / {label(o)}"))
    return bad, skipped


def run_layout(a):
    prs, style, bad, skipped = Presentation(a.deck), deck_style.load(a.style), [], 0
    every = list(prs.slides)
    if not every:
        raise ValueError("the deck has no slides")
    chosen = pick(numbers(a.slides) if a.slides else None, len(every), "slide")
    for n in chosen:
        found, missed = slide_layout(every[n-1], prs.slide_width/EMU, prs.slide_height/EMU, style)
        bad += [(f"slide {n}", *x) for x in found]
        skipped += missed
    if skipped:
        print(f"note: {skipped} texts were not measured (rotated, or font size inherited from the layout)")
    return report("LAYOUT", len(chosen), bad)


# ---------- reopen ----------
def reopen(copy):
    """Runs in the child process on a temporary copy."""
    copy = pathlib.Path(copy)
    saved, mark = copy.with_name("saved.pptx"), "edit check"
    with ppt_com.powerpoint() as open_:
        p = open_(copy)
        before = [s.Shapes.Count for s in p.Slides]
        spot = None
        for s in reversed(list(p.Slides)):
            for shape in s.Shapes:
                for i, x in enumerate(ppt_com.leaves(shape)):
                    if x.HasTextFrame and x.TextFrame.HasText:
                        x.TextFrame.TextRange.Text = mark
                        spot = s.SlideIndex, shape.ZOrderPosition, i
                        break
                if spot:
                    break
            if spot:
                break
        p.SaveCopyAs(str(saved))
        p.Saved = True
        p.Close()
        q = open_(saved)
        bad = []
        after = [s.Shapes.Count for s in q.Slides]
        if after != before:
            bad.append(("slides or shapes changed", f"{sum(before)} shapes on {len(before)} slides, then {sum(after)} on {len(after)}"))
        elif spot:
            shape = next(x for x in q.Slides(spot[0]).Shapes if x.ZOrderPosition == spot[1])
            if ppt_com.leaves(shape)[spot[2]].TextFrame.TextRange.Text != mark:
                bad.append(("edited text was not kept", f"slide {spot[0]}"))
        else:
            print("note: no editable text box, only opening and saving were checked")
    return bad


def run_reopen(a):
    worst = 0
    for f in a.deck:
        if not pathlib.Path(f).is_file():
            raise FileNotFoundError(f"not found: {f}")
        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as td:
            copy = pathlib.Path(td)/"copy.pptx"
            shutil.copyfile(f, copy)
            print(pathlib.Path(f).name, flush=True)
            worst = max(worst, ppt_com.child(__file__, copy))
    return worst


def report(name, checked, bad):
    for b in bad:
        print("defect:", *b)
    print(f"{name} checked={checked} defects={len(bad)}")
    return 1 if bad else 0


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    if argv[:1] == ["--child"]:
        return report("REOPEN", 1, reopen(argv[1]))
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="mode", required=True)
    t = sub.add_parser("text")
    t.add_argument("--source", required=True, help="PDF or PPTX")
    t.add_argument("--deck", required=True)
    t.add_argument("--pages")
    t.add_argument("--slides")
    t.add_argument("--map", help="JSON from pdf_tables.py --map: compare only the converted tables, in both directions")
    t.add_argument("--ignore", default="", help="characters to leave out, for example bullet marks")
    t.set_defaults(run=run_text)
    t = sub.add_parser("layout")
    t.add_argument("deck")
    t.add_argument("--slides")
    t.add_argument("--style", help="style JSON; only font_files is used")
    t.set_defaults(run=run_layout)
    t = sub.add_parser("reopen")
    t.add_argument("deck", nargs="+")
    t.set_defaults(run=run_reopen)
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
