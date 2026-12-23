"""Turn the tables found in a PDF into editable PowerPoint tables, one slide per page.

    python scripts/pdf_tables.py source.pdf --pages 1,3-5 --out tables.pptx [--map tables.json] [--style style.json]

Exit codes: 0 written, 1 no table found, 2 invalid input or an execution error.
Existing files are never overwritten. Needs PyMuPDF (AGPL-3.0 or commercial, see README).
"""
import argparse
import io
import json
import os
import sys
from bisect import bisect_left, bisect_right
from collections import Counter, defaultdict
from itertools import pairwise
from statistics import median

import numpy as np
import pymupdf as pdf
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

import deck_style

NO_STYLE_GRID = "{5940675A-B579-460E-94D1-54222C63F5DA}"  # PowerPoint "No Style, Table Grid"
W, H = 960, 540
if hasattr(pdf, "no_recommend_layout"):
    pdf.no_recommend_layout()
pdf.TOOLS.mupdf_display_errors(False)
pdf.TOOLS.mupdf_display_warnings(False)


def page_numbers(text):
    """'1,3-5' -> [1, 3, 4, 5], in the given order without repeats."""
    out = []
    for part in text.split(","):
        a, _, b = part.partition("-")
        first, last = int(a), int(b or a)
        if first < 1 or last < first:
            raise ValueError(f"invalid page range: {part}")
        out += range(first, last+1)
    return list(dict.fromkeys(out))


def outside(rect, boxes):
    """Areas of the page that are left after cutting out the ruled tables."""
    # shortcut: cuts top/bottom first, so a tall borderless table beside a ruled one can be split
    areas = [rect]
    for box in boxes:
        rest = []
        for area in areas:
            cut = area & box
            if cut.is_empty:
                rest.append(area)
                continue
            x, y, u, v = area
            a, b, c, d = cut
            parts = [(x, y, u, b), (x, d, u, v), (x, b, a, d), (c, b, u, d)]
            rest.extend(pdf.Rect(p) for p in parts if p[2] > p[0] and p[3] > p[1])
        areas = rest
    return areas


def grid(t):
    """Check that every grid position belongs to exactly one cell and find merged ranges."""
    boxes = {(r, c): b for r, row in enumerate(t.rows) for c, b in enumerate(row.cells) if b is not None}
    xs = sorted({b[0] for b in boxes.values()} | {t.bbox[2]})
    ys = sorted({b[1] for b in boxes.values()} | {t.bbox[3]})
    if len(xs) != t.col_count+1 or len(ys) != t.row_count+1:
        raise ValueError("row or column edges do not line up")
    owner, ends = {}, {}
    for (r, c), (x, y, u, v) in boxes.items():
        if (x, y) != (xs[c], ys[r]) or u not in xs or v not in ys or u <= x or v <= y:
            raise ValueError("a merged cell leaves the table grid")
        i, j = ends[r, c] = ys.index(v), xs.index(u)
        for a in range(r, i):
            for b in range(c, j):
                if (a, b) in owner:
                    raise ValueError("merged cells overlap")
                owner[a, b] = (r, c)
    bare = [(r, c) for r in range(t.row_count) for c in range(t.col_count) if (r, c) not in owner]
    for r, c in bare:  # cells without borders stay single; merging them would be a guess
        owner[r, c] = (r, c)
        boxes[r, c] = xs[c], ys[r], xs[c+1], ys[r+1]
        ends[r, c] = r+1, c+1
    return xs, ys, boxes, ends, owner, len(bare)


def edges(axis, keep):
    """Share the space of dropped empty rows or columns between their neighbours."""
    mid = [(axis[a+1] + axis[b])/2 for a, b in pairwise(keep)]
    return [axis[keep[0]], *mid, axis[keep[-1]+1]]


def split_words(line):
    """Split at spaces, and at gaps wider than usual because some PDFs store no space characters."""
    chars = [(ch["bbox"], ch["c"], sp["size"]) for sp in line["spans"] for ch in sp["chars"]]
    gaps = [b[0][0]-a[0][2] for a, b in pairwise(chars)]
    usual = median(gaps) if len(gaps) >= 4 else 0
    words, new = [], True
    for i, (b, c, size) in enumerate(chars):
        if c.isspace():
            new = True
            continue
        if new or gaps[i-1]-usual > .12*size:
            words.append([*b, c])
        else:
            w = words[-1]
            w[1], w[2], w[3], w[4] = min(w[1], b[1]), max(w[2], b[2]), max(w[3], b[3]), w[4]+c
        new = False
    return words


def cell_text(words):
    out, last = "", None
    for w in words:
        mid = (w[1]+w[3])/2
        out += ("" if last is None else "\n" if abs(mid-last) > (w[3]-w[1])/2 else " ") + w[4]
        last = mid
    return out


def read_table(t, lines, words, plain):
    """Return (x edges, y edges, cells, number of borderless cells), or None when it is not a table."""
    xs, ys, boxes, ends, owner, bare = grid(t)
    put_in = defaultdict(list)
    for w in words:
        key = bisect_right(ys, (w[1]+w[3])/2)-1, bisect_right(xs, (w[0]+w[2])/2)-1
        if key not in owner:
            continue
        if plain and any(w[0]+1 < x < w[2]-1 for x in xs[1:-1]):
            return None  # a column edge that cuts words means cards or body text
        put_in[owner[key]].append(w)
    chars, long_lines = defaultdict(list), 0
    for line in lines:
        count = 0
        for span in line["spans"]:
            for ch in span["chars"]:
                x, y, u, v = ch["bbox"]
                key = bisect_right(ys, (y+v)/2)-1, bisect_right(xs, (x+u)/2)-1
                if key in owner and not ch["c"].isspace():
                    chars[owner[key]].append((x, u, span))
                    count += 1
        long_lines += count >= 18
    data = [[cell_text(put_in[r, c]) for c in range(t.col_count)] for r in range(t.row_count)]
    rows = [i for i, row in enumerate(data) if not plain or any(row)]
    cols = [j for j, col in enumerate(zip(*data)) if not plain or any(col)]
    full = sum(sum(map(bool, data[i])) >= 2 for i in rows)
    if len(cols) < 2 or full < 2 or full*2 < len(rows):
        return None
    # shortcut: a borderless table needs 3 columns, because 2 look the same as a list of terms
    if plain and (len(cols) < 3 or sum(bool(data[i][j]) for i in rows for j in cols) < .7*len(rows)*len(cols)):
        return None
    # shortcut: multi-column body text is recognised only by its many long lines
    if plain and len(rows) >= 3 and long_lines >= 1.5*len(rows):
        return None
    cells = []
    for r, i in enumerate(rows):
        for c, j in enumerate(cols):
            if (i, j) in boxes:
                a, b = ends[i, j]
                end = bisect_left(rows, a)-1, bisect_left(cols, b)-1
                cells.append(((r, c), end, boxes[i, j], data[i][j], chars[i, j]))
    return edges(xs, cols), edges(ys, rows), cells, bare


def find(page):
    flags = pdf.TEXTFLAGS_RAWDICT & ~pdf.TEXT_PRESERVE_IMAGES
    lines = [line for b in page.get_text("rawdict", flags=flags)["blocks"] for line in b.get("lines", [])]
    words = [w for line in lines for w in split_words(line)]
    ruled = page.find_tables().tables
    n = page.number+1
    for clip in [None, *outside(page.rect, [pdf.Rect(t.bbox) for t in ruled])]:
        group = ruled if clip is None else page.find_tables(clip=clip, strategy="text", min_words_vertical=2).tables
        for t in group:
            if clip is not None and (pdf.Rect(t.bbox) & (clip+(-3, -3, 3, 3))) != pdf.Rect(t.bbox):
                continue  # PyMuPDF 2.x returns tables from outside the clip
            try:
                table = read_table(t, lines, words, clip is not None)
            except ValueError as e:
                print(f"page {n}: table skipped, {e}")
                continue
            if table:
                if table[3]:
                    print(f"page {n}: {table[3]} cells have no border and were not merged, compare with the source")
                yield table[:3]
            elif clip is None and t.row_count > 2 and t.col_count > 2:
                print(f"page {n}: a table grid has too little readable text and was skipped (scanned or outlined text?)")


def unread(box, pix):
    """True when an empty cell still shows something that was not carried over."""
    x, y, u, v = box
    m = .12*min(u-x, v-y)+1  # leave the borders out
    x, y, u, v = pdf.IRect(x+m, y+m, u-m, v-m)
    if u <= x or v <= y:
        return False
    a = np.frombuffer(pix.samples, np.uint8).reshape(pix.h, pix.stride)[:, :pix.w*3].reshape(pix.h, pix.w, 3)
    base = list(pix.color_topusage(clip=pdf.Rect(x, y, u, v))[1])
    return bool((np.abs(a[y:v, x:u].astype(int)-base).sum(-1) > 120).sum() >= 6)


def write_cell(cell, box, text, chars, pix, k, style):
    cell.margin_top = cell.margin_bottom = cell.margin_left = cell.margin_right = Pt(0)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    # shortcut: the most common rendered color is the fill, so a gradient becomes one color
    x, y, u, v = box
    color = pix.color_topusage(clip=pdf.Rect(x+1, y+1, u-1, v-1) if min(u-x, v-y) > 4 else pdf.Rect(box))[1]
    if min(color) >= 250:
        cell.fill.background()
    else:
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(*color)
    if not text:
        return

    def mode(key, default):
        counts = Counter(s[key] for _, _, s in chars)
        return counts.most_common(1)[0][0] if counts else default

    size = max(1, min(4000, mode("size", 12)*k))
    bold = sum(bool(s["flags"] & pdf.TEXT_FONT_BOLD) for _, _, s in chars)*2 > len(chars)
    rgb = RGBColor.from_string(f'{mode("color", 0):06X}')
    left = min((a for a, _, _ in chars), default=box[0]) - box[0]
    right = box[2] - max((b for _, b, _ in chars), default=box[2])
    align = PP_ALIGN.LEFT if left < right else PP_ALIGN.RIGHT
    if abs(left-right) <= max(1.5, .05*(box[2]-box[0])):
        align = PP_ALIGN.CENTER
    elif align == PP_ALIGN.LEFT:  # keep the source padding on the aligned side
        cell.margin_left = Pt(max(0, min(left, (u-x)/2))*k)
    else:
        cell.margin_right = Pt(max(0, min(right, (u-x)/2))*k)
    cell.text = text
    cell.text_frame.word_wrap = False
    for p in cell.text_frame.paragraphs:
        p.alignment = align
        p.space_before = p.space_after = Pt(0)
        for run in p.runs:
            font = run.font
            font.name, font.size, font.bold, font.color.rgb = style.fonts["latin"], Pt(size), bold, rgb
            pr = run._r.get_or_add_rPr()
            pr.append(pr.makeelement(qn("a:ea"), {"typeface": style.fonts["east_asian"]}))


def put(slide, rect, pix, xs, ys, cells, style):
    k = min(W/rect.width, H/rect.height)
    x = [Pt((W-rect.width*k)/2 + a*k) for a in xs]
    y = [Pt((H-rect.height*k)/2 + b*k) for b in ys]
    t = slide.shapes.add_table(len(y)-1, len(x)-1, x[0], y[0], x[-1]-x[0], y[-1]-y[0]).table
    t._tbl.tblPr.find(qn("a:tableStyleId")).text = NO_STYLE_GRID
    t.first_row = t.last_row = t.first_col = t.last_col = False
    t.horz_banding = t.vert_banding = False
    for col, (a, b) in zip(t.columns, pairwise(x)):
        col.width = b-a
    for row, (a, b) in zip(t.rows, pairwise(y)):
        row.height = b-a
    for start, end, box, text, chars in cells:
        cell = t.cell(*start)
        if start != end:
            cell.merge(t.cell(*end))
        write_cell(cell, box, text, chars, pix, k, style)


def convert(doc, pages, style):
    """Return the presentation and a record of where each table came from."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    record = []
    for n in pages:
        page = doc[n-1]
        if page.rotation:
            page.remove_rotation()
        tables = list(find(page))
        if not tables:
            print(f"page {n}: no table")
            continue
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        pix = page.get_pixmap(colorspace=pdf.csRGB, alpha=False)
        for xs, ys, cells in tables:
            miss = [f"row {at[0]+1} column {at[1]+1}" for at, _, box, text, _ in cells if not text and unread(box, pix)]
            if miss:
                print(f"page {n}: {len(miss)} empty cells show something that is not text: {', '.join(miss)}")
            put(slide, page.rect, pix, xs, ys, cells, style)
            record.append({"page": n, "slide": len(prs.slides), "box": [round(v, 2) for v in (xs[0], ys[0], xs[-1], ys[-1])],
                           "rows": len(ys)-1, "columns": len(xs)-1})
        print(f"page {n}: {len(tables)} tables")
    return prs, record


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("source")
    ap.add_argument("--pages", required=True, help="for example 1,3-5")
    ap.add_argument("--out", required=True)
    ap.add_argument("--map", help="write page, slide and position of each table for deck_check.py text --map")
    ap.add_argument("--style", help="style JSON; only the fonts are used")
    a = ap.parse_args(argv)
    for f in filter(None, (a.out, a.map)):
        if os.path.lexists(f):
            raise FileExistsError(f"already exists: {f}")
    pages, style = page_numbers(a.pages), deck_style.load(a.style)
    with pdf.open(a.source) as doc:
        if not doc.is_pdf or doc.needs_pass:
            raise ValueError("not a readable PDF")
        if max(pages) > len(doc):
            raise ValueError(f"page {max(pages)} does not exist, the PDF has {len(doc)}")
        prs, record = convert(doc, pages, style)
    if not record:
        return 1
    info = prs.core_properties  # python-pptx's default template carries its author's name
    info.title, info.author, info.last_modified_by = "", "", ""
    buf = io.BytesIO()
    prs.save(buf)
    with open(a.out, "xb") as f:
        f.write(buf.getbuffer())
    if a.map:
        with open(a.map, "x", encoding="utf-8") as f:
            json.dump({"tables": record}, f, indent=1)
    print(f"TABLES pages={len(pages)} slides={len(prs.slides)} tables={len(record)}")
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    try:
        sys.exit(main())
    except Exception as e:
        print("error:", " ".join(str(e).split()) or type(e).__name__, file=sys.stderr)
        sys.exit(2)
