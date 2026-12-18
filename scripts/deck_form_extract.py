#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Extract **only the design** of an existing .pptx to build a reusable template.

Discard all slides, photos, and text. Keep layout elements and reusable shapes from slide bodies.
The JSON profile holds deck-specific settings. This file defines the extraction steps.

Pipeline
----------
    1. Harvest components before deleting slides. Body shapes exist only on slides.
    2. Delete all slides and change the slide size.
    3. Reposition layout and master shapes horizontally using three anchor rules.
    4. Replace layout text with placeholder tokens.
    5. Widen background images, optionally preserving a corner region.
    6. Register the theme and replace Office default colors in all theme parts.
    7. Run an optional hook for custom layouts such as covers and section dividers.
    8. Arrange components on shape palette slides using shelf packing.
    9. Reset document properties (docProps) immediately after saving.
    10. Run six self-checks.

Usage
------
    python deck_form_extract.py <profile.json>
    python deck_form_extract.py <profile.json> --sample      # Also create a sample deck covering each layout
    python deck_form_extract.py <profile.json> --no-stencil  # Omit the palette
    python deck_form_extract.py <profile.json> --selftest    # Check the output only
    python deck_form_extract.py --docprops <a.pptx> [...]    # Reset only the properties of existing decks
    python deck_form_extract.py --docprops-selftest          # Test the reset (positive and negative controls)
"""
from __future__ import annotations

import argparse
import copy
import importlib.util
import io
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from PIL import Image
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.parts.slide import SlideLayoutPart
from pptx.util import Emu, Inches, Pt

# Printing Korean text on a Windows console using cp949 can raise UnicodeEncodeError.
# Use reconfigure because garbage collection of a new io.TextIOWrapper closes the buffer.
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
EMU_IN = 914400

STD_WIDE = (12192000, 6858000)  # Exact standard widescreen size (13 1/3 x 7.5 in)

HARVEST_TAGS = ("sp", "pic", "cxnSp", "graphicFrame", "grpSp")
SHADOW_TAGS = ("outerShdw", "innerShdw", "prstShdw")
PLACEHOLDER_FILL = "F0F0F0"

# Panels, bars, and tables can stretch horizontally without losing their shape.
# Move circles, triangles, stars, freeforms, and groups by their centers. Scaling would turn circles into ellipses.
STRETCH_GEOM = {
    "rect", "roundRect", "parallelogram", "trapezoid", "homePlate",
    "round2SameRect", "round2DiagRect", "frame", "chevron", "bracketPair",
}

# Keep symbols as is (A, AB, 01, or one Hangul syllable in \uAC00-\uD7A3 used as an ordinal).
KEEP_AS_IS = re.compile(r"^(?:[A-Z]{1,2}|[0-9]{1,2}|[\uAC00-\uD7A3])$")

# Override these defaults with `labels` in the profile. Length cutoffs are 6 and 15 characters.
DEFAULT_LABELS = {"short": "Label", "medium": "One-line subtitle",
                  "long": "One line of body text"}

CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"

# Shelf packing for palette pages (inches)
PAGE_X0, PAGE_X1 = 0.40, 12.93
PAGE_Y0, PAGE_Y1 = 1.15, 7.24
CAP_H, GAP_X, GAP_Y = 0.24, 0.45, 0.42
FULL_W = 11.0


# ─────────────────────────────────────────────────────────────────────────────
# Profile
# ─────────────────────────────────────────────────────────────────────────────
class Profile:
    def __init__(self, path: Path):
        self.path = path
        d = json.loads(path.read_text(encoding="utf-8"))
        self.d = d
        base = path.parent

        def rel(p):
            q = Path(p)
            return q if q.is_absolute() else (base / q).resolve()

        self.name = d.get("name", path.stem)
        self.src = rel(d["source"])
        self.out = rel(d["out"])
        self.target = tuple(d.get("target", STD_WIDE))
        self.fonts = d.get("fonts", {})
        self.theme = d.get("theme", {})
        self.office_remap = {k.upper(): v for k, v in d.get("office_remap", {}).items()}
        self.layout_text = d.get("layout_text", {})
        self.title_names = tuple(d.get("title_names", ["Title 1"]))
        self.bg_keep = d.get("background_keep_px")  # [w, h] in actual pixels, with no 1500 x 1125 baseline
        self.harvest = [(h[0], h[1], tuple(h[2])) for h in d.get("harvest", [])]
        self.swatches = [tuple(s) for s in d.get("swatches", [])]
        self.type_ladder = d.get("type_ladder", [])
        self.custom_layouts = d.get("custom_layouts")
        self.blank_layout = d.get("blank_layout")
        self.labels = {**DEFAULT_LABELS, **d.get("labels", {})}
        self.banned_colors = [c.upper() for c in d.get("banned_colors", [])]


# ─────────────────────────────────────────────────────────────────────────────
# Shared helpers
# ─────────────────────────────────────────────────────────────────────────────
def _shape_box(el):
    """Return (x, y, cx, cy, xfrm) for a shape. A graphicFrame uses `p:xfrm`."""
    xfrm = el.find(".//" + A + "xfrm")
    if xfrm is None:
        xfrm = el.find(P + "xfrm")
    if xfrm is None:
        return None
    off, ext = xfrm.find(A + "off"), xfrm.find(A + "ext")
    if off is None or ext is None:
        return None
    return (int(off.get("x")), int(off.get("y")),
            int(ext.get("cx")), int(ext.get("cy")), xfrm)


def _tx_single_run(tx, text: str) -> None:
    """Replace the text in a text frame, keeping only the first run's formatting."""
    if tx is None:
        return
    paras = tx.findall(A + "p")
    if not paras:
        return
    first, runs = paras[0], paras[0].findall(A + "r")
    if not runs:
        return
    for r in runs[1:]:
        first.remove(r)
    for p in paras[1:]:
        tx.remove(p)
    t = runs[0].find(A + "t")
    if t is not None:
        t.text = text


def _solid(shape, hexval):
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(hexval)
    shape.line.fill.background()
    shape.shadow.inherit = False


def _text(shapes, x, y, w, h, txt, size, hexval, *, bold=False, font=None,
          align=PP_ALIGN.LEFT):
    box = shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    para = tf.paragraphs[0]
    para.alignment = align
    run = para.add_run()
    run.text = txt
    run.font.size = Pt(size)
    run.font.bold = bold
    if font:
        run.font.name = font
    run.font.color.rgb = RGBColor.from_string(hexval)
    return box


def renumber_ids(sp_tree) -> int:
    """Renumber shape IDs within a single spTree.

    python-pptx assigns each new shape the current maximum ID plus one. Mixing
    pasted and newly created shapes can produce duplicate IDs. PowerPoint then
    refuses to export the affected slide with `Slide.Export : Illegal value`.
    """
    nid = 1  # The spTree's own nvGrpSpPr/cNvPr gets ID 1
    for nv in sp_tree.iter(P + "cNvPr"):
        nv.set("id", str(nid))
        nid += 1
    return nid - 2


# ─────────────────────────────────────────────────────────────────────────────
# 1. Remove slides and 2. Change slide size
# ─────────────────────────────────────────────────────────────────────────────
def drop_all_slides(prs) -> int:
    lst = prs.slides._sldIdLst
    n = 0
    for sld_id in list(lst):
        prs.part.drop_rel(sld_id.get(R + "id"))
        lst.remove(sld_id)
        n += 1
    return n


# ─────────────────────────────────────────────────────────────────────────────
# 3. Horizontal positioning of layout shapes using three anchor rules
# ─────────────────────────────────────────────────────────────────────────────
def retarget(sp_tree, old_w, new_w, title_names=()) -> None:
    """Move direct children of the spTree into the new slide coordinate system.

    Full bleed (flush left and as wide as the slide) - set the width to the new slide width.
    Right anchored (flush with the right edge) - shift by the width difference.
    Left anchored - leave unchanged.
    **First**, widen title placeholders anchored on both sides by the width difference, keeping x fixed.
    """
    dx = new_w - old_w
    for el in sp_tree:
        if el.tag.split("}")[-1] not in HARVEST_TAGS:
            continue
        nv = el.find(".//" + P + "cNvPr")
        name = nv.get("name") if nv is not None else ""
        box = _shape_box(el)
        if box is None:
            continue
        x, _y, cx, _cy, xfrm = box
        off, ext = xfrm.find(A + "off"), xfrm.find(A + "ext")
        if name in title_names:
            ext.set("cx", str(cx + dx))
        elif x <= 20000 and cx >= old_w - 20000:
            ext.set("cx", str(new_w))
        elif x + cx >= old_w - 200000:
            off.set("x", str(x + dx))


# ─────────────────────────────────────────────────────────────────────────────
# 4. Replace layout text with placeholders
# ─────────────────────────────────────────────────────────────────────────────
def blank_layout_text(layout, tokens: dict) -> int:
    n = 0
    for sp in layout.element.iter(P + "sp"):
        nv = sp.find(".//" + P + "cNvPr")
        if nv is not None and nv.get("name") in tokens:
            _tx_single_run(sp.find(P + "txBody"), tokens[nv.get("name")])
            n += 1
    return n


# ─────────────────────────────────────────────────────────────────────────────
# 5. Widen background images
# ─────────────────────────────────────────────────────────────────────────────
def widen_background(blob: bytes, k: float, keep_px=None) -> bytes:
    """Scale only the width by k. Restore the **original pixels** in `keep_px=[w,h]`.

    Stretching a diagonal wedge or logo in the upper left distorts its angles.
    Stretching abstract textures such as hexagons or checks is imperceptible in projection.
    """
    src = Image.open(io.BytesIO(blob)).convert("RGB")
    w, h = src.size
    out = src.resize((round(w * k), h), Image.Resampling.LANCZOS)
    if keep_px:
        kw, kh = int(keep_px[0]), int(keep_px[1])
        out.paste(src.crop((0, 0, kw, kh)), (0, 0))
    buf = io.BytesIO()
    out.save(buf, "JPEG", quality=92, subsampling=0)
    return buf.getvalue()


def swap_backgrounds(prs, k: float, keep_px) -> list[str]:
    done, log = set(), []
    for layout in prs.slide_masters[0].slide_layouts:
        for sh in layout.shapes:
            if sh.shape_type != 13:
                continue
            part = sh.part.related_part(str(sh._element.blip_rId))
            if part.partname in done:
                continue
            part._blob = widen_background(part.blob, k, keep_px)
            done.add(part.partname)
            log.append(str(part.partname))
    return log


# ─────────────────────────────────────────────────────────────────────────────
# 6. Register the theme and replace Office default colors
# ─────────────────────────────────────────────────────────────────────────────
def scrub_office_colors(root, remap: dict) -> int:
    n = 0
    for el in root.iter(A + "srgbClr"):
        val = (el.get("val") or "").upper()
        if val in remap:
            el.set("val", remap[val])
            n += 1
    return n


def scrub_all_themes(prs, remap: dict) -> int:
    """Scan the separate theme parts referenced by slide, notes, and handout masters.
    Editing just the slide master's theme leaves default colors in the other themes."""
    n = 0
    for part in prs.part.package.iter_parts():
        if part.content_type != CT.OFC_THEME:
            continue
        root = etree.fromstring(part.blob)
        hit = scrub_office_colors(root, remap)
        if hit:
            part._blob = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True)
            n += hit
    return n


def register_theme(master, colors: dict, fonts: dict, remap: dict) -> None:
    theme = master.part.part_related_by(RT.THEME)
    root = etree.fromstring(theme.blob)
    ns = {"a": A[1:-1]}
    if colors:
        scheme = root.find(".//a:clrScheme", ns)
        for slot, hexval in colors.items():
            node = scheme.find("a:" + slot, ns)
            if node is None:
                continue
            for child in list(node):
                node.remove(child)
            etree.SubElement(node, A + "srgbClr").set("val", hexval)
    if fonts:
        fs = root.find(".//a:fontScheme", ns)
        for which, key in (("majorFont", "major"), ("minorFont", "minor")):
            face = fonts.get(key)
            if not face:
                continue
            blk = fs.find("a:" + which, ns)
            for tag in ("latin", "ea"):
                el = blk.find("a:" + tag, ns)
                if el is not None:
                    el.set("typeface", face)
    scrub_office_colors(root, remap)
    theme._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                                 standalone=True)


# ─────────────────────────────────────────────────────────────────────────────
# 7. Clone layouts for the custom layout hook
# ─────────────────────────────────────────────────────────────────────────────
def clone_layout(prs, src_layout, new_name: str):
    master = prs.slide_masters[0]
    element = copy.deepcopy(src_layout.element)
    csld = element.find(P + "cSld")
    csld.set("name", new_name)
    # p14:creationId inside p:cSld uniquely identifies a layout. If the clone shares
    # the source ID, PowerPoint may flag the file for repair.
    for ext_lst in csld.findall(P + "extLst"):
        csld.remove(ext_lst)
    used = {int(str(l.part.partname).rsplit("slideLayout", 1)[1].split(".")[0])
            for l in master.slide_layouts}
    part = SlideLayoutPart(
        PackURI(f"/ppt/slideLayouts/slideLayout{max(used) + 1}.xml"),
        src_layout.part.content_type, prs.part.package, element)
    part.relate_to(master.part, RT.SLIDE_MASTER)
    rid = master.part.relate_to(part, RT.SLIDE_LAYOUT)
    lst = master.element.find(P + "sldLayoutIdLst")
    # Use the highest existing ID plus one. Reusing a gap below it triggers repair
    # in PowerPoint. In practice, the file failed to open without an error message.
    max_id = max(int(n.get("id")) for n in lst)
    node = etree.SubElement(lst, P + "sldLayoutId")
    node.set("id", str(max_id + 1))
    node.set(R + "id", rid)
    return [l for l in master.slide_layouts if l.name == new_name][0]


def transplant(prs, layout, builder, blank) -> None:
    """Build shapes on a temporary slide and move them to the layout's spTree.
    This workaround is necessary because `_LayoutShapes` has no shape creation API."""
    tmp = prs.slides.add_slide(blank)
    builder(tmp.shapes)
    dst = layout.element.find(P + "cSld").find(P + "spTree")
    for el in list(tmp.shapes._spTree):
        if el.tag.split("}")[-1] in HARVEST_TAGS:
            dst.append(copy.deepcopy(el))
    renumber_ids(dst)
    lst = prs.slides._sldIdLst
    sld_id = lst[-1]
    prs.part.drop_rel(sld_id.get(R + "id"))
    lst.remove(sld_id)


# ─────────────────────────────────────────────────────────────────────────────
# 8. Harvest components
# ─────────────────────────────────────────────────────────────────────────────
PIC_SP = (
    '<p:sp xmlns:p="{p}" xmlns:a="{a}"><p:nvSpPr>'
    '<p:cNvPr id="{id}" name="Picture placeholder"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
    "<p:spPr>{xfrm}"
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    '<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>'
    '<a:ln w="6350"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln>'
    "</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>"
)


def _pic_placeholder_el(pic):
    xfrm = pic.find(".//" + A + "xfrm")
    xml = etree.tostring(xfrm, encoding="unicode") if xfrm is not None else ""
    xml = xml.replace(' xmlns:a="' + A[1:-1] + '"', "")
    return etree.fromstring(PIC_SP.format(
        p=P[1:-1], a=A[1:-1], id=900, xfrm=xml, fill=PLACEHOLDER_FILL))


def _strip_shadows(el) -> int:
    n = 0
    for lst in list(el.iter(A + "effectLst")):
        for child in list(lst):
            if child.tag.split("}")[-1] in SHADOW_TAGS:
                lst.remove(child)
                n += 1
    return n


def _strip_rel_refs(el) -> int:
    """Remove elements that reference relationships (r:id or r:embed).

    Copying a shape leaves its relationships behind. If picture bullets (`a:buBlip`),
    picture fills (`a:blipFill`), or pictures (`p:pic`) remain, PowerPoint refuses to export
    just that slide with `Slide.Export : Illegal value`. A string-based check misses this.
    """
    n = 0
    for blip in list(el.iter(A + "buBlip")):
        parent = blip.getparent()
        idx = parent.index(blip)
        parent.remove(blip)
        parent.insert(idx, parent.makeelement(A + "buNone", {}))
        n += 1
    for fill in list(el.iter(A + "blipFill")):
        parent = fill.getparent()
        idx = parent.index(fill)
        parent.remove(fill)
        solid = parent.makeelement(A + "solidFill", {})
        solid.append(solid.makeelement(A + "srgbClr", {"val": PLACEHOLDER_FILL}))
        parent.insert(idx, solid)
        n += 1
    for pic in list(el.iter(P + "pic")):
        parent = pic.getparent()
        if parent is None:      # A deep copy of a top-level pic has no parent
            continue            # harvest handles it just before collection
        parent.replace(pic, _pic_placeholder_el(pic))
        n += 1
    return n


def _dangling_rels(el) -> list[str]:
    return [f"{k}={v}" for node in el.iter() for k, v in node.attrib.items()
            if k.startswith(R)]


def _generic_label(text: str, labels=None):
    t = (text or "").strip()
    if not t or KEEP_AS_IS.match(t):
        return None
    n = len(t)
    lab = labels or DEFAULT_LABELS
    return lab["short"] if n <= 6 else (lab["medium"] if n <= 15 else lab["long"])


def genericize(el, labels=None) -> int:
    """Replace shape and table cell text by length to remove proper names and numeric values."""
    n = 0
    for tx in list(el.iter(P + "txBody")) + list(el.iter(A + "txBody")):
        raw = "".join(t.text or "" for t in tx.iter(A + "t"))
        label = _generic_label(raw, labels)
        if label:
            _tx_single_run(tx, label)
            n += 1
    return n


def fit_to_wide(picked, k: float) -> None:
    """Convert horizontal coordinates to the new slide size in place.

    Components laid out for the original width would leave a gap on the right.
    Multiply x coordinates by k and scale the widths of stretchable shapes only.
    """
    for el in picked:
        box = _shape_box(el)
        if box is None:
            continue
        x, _y, cx, _cy, xfrm = box
        geo = el.find(".//" + A + "prstGeom")
        prst = geo.get("prst") if geo is not None else None
        stretch = el.tag == P + "graphicFrame" or prst in STRETCH_GEOM
        if stretch:
            new_x, new_cx = round(x * k), round(cx * k)
        else:
            new_cx = cx
            new_x = round((x + cx / 2) * k - cx / 2)
        xfrm.find(A + "off").set("x", str(new_x))
        xfrm.find(A + "ext").set("cx", str(new_cx))
        if stretch:
            # The sum of gridCol widths determines table width, regardless of the graphicFrame ext.
            for col in el.iter(A + "gridCol"):
                col.set("w", str(round(int(col.get("w")) * k)))


def harvest(prs, spec, k: float, remap=None, labels=None):
    """Copy top-level shapes fully enclosed by the rectangle on the source slide.
    Return (shapes, origin x, origin y, width in inches, height in inches) or None if empty."""
    name, slide_no, (x0, y0, x1, y1) = spec
    slides = list(prs.slides)
    if not 1 <= slide_no <= len(slides):
        return None
    lo_x, lo_y, hi_x, hi_y = Inches(x0), Inches(y0), Inches(x1), Inches(y1)
    picked = []
    for el in slides[slide_no - 1].shapes._spTree:
        if el.tag.split("}")[-1] not in HARVEST_TAGS:
            continue
        box = _shape_box(el)
        if box is None:
            continue
        x, y, cx, cy, _ = box
        if (x >= lo_x - 9144 and y >= lo_y - 9144
                and x + cx <= hi_x + 9144 and y + cy <= hi_y + 9144):
            node = copy.deepcopy(el)
            if node.tag == P + "pic":
                node = _pic_placeholder_el(node)
            picked.append(node)
    if not picked:
        return None
    for el in picked:
        _strip_shadows(el)
        _strip_rel_refs(el)
        # Replace Office default colors even in original text runs with zero alpha.
        # Otherwise, hundreds of slide-level color matches can remain after cleaning the themes.
        scrub_office_colors(el, remap or {})
        genericize(el, labels)
    fit_to_wide(picked, k)
    left = [r for el in picked for r in _dangling_rels(el)]
    if left:
        print(f"  Warning - dangling relationship references in {name[:26]} {left[:2]}", file=sys.stderr)
    boxes = [_shape_box(e) for e in picked]
    ox = min(b[0] for b in boxes)
    oy = min(b[1] for b in boxes)
    w = (max(b[0] + b[2] for b in boxes) - ox) / EMU_IN
    h = (max(b[1] + b[3] for b in boxes) - oy) / EMU_IN
    return picked, ox, oy, w, h


def place(dst_tree, picked, ox, oy, tx, ty) -> None:
    dx, dy = Inches(tx) - ox, Inches(ty) - oy
    for el in picked:
        node = copy.deepcopy(el)
        box = _shape_box(node)
        if box:
            x, y, _cx, _cy, xfrm = box
            xfrm.find(A + "off").set("x", str(x + dx))
            xfrm.find(A + "off").set("y", str(y + dy))
        dst_tree.append(node)


def pack(harvested, page_w_in: float):
    """Pack components in order. Each page is a list of (index, x, y) tuples."""
    pages, cur = [], []
    x, y, row_h = PAGE_X0, PAGE_Y0, 0.0
    for idx, h in enumerate(harvested):
        if h is None:
            continue
        w, ht = h[3], h[4]
        full = w >= FULL_W
        need_w = (PAGE_X1 - PAGE_X0) if full else w
        need_h = ht + CAP_H
        if cur and (full or x + need_w > PAGE_X1 + 1e-6):
            x, y, row_h = PAGE_X0, y + row_h + GAP_Y, 0.0
        if cur and y + need_h > PAGE_Y1 + 1e-6:
            pages.append(cur)
            cur, x, y, row_h = [], PAGE_X0, PAGE_Y0, 0.0
        cur.append((idx, max(0.0, (page_w_in - w) / 2) if full else x, y))
        row_h = max(row_h, need_h)
        x = PAGE_X1 + 1 if full else x + w + GAP_X
    if cur:
        pages.append(cur)
    return pages


def add_stencil(prs, harvested, prof: Profile, blank) -> int:
    w_in, h_in = prof.target[0] / EMU_IN, prof.target[1] / EMU_IN
    minor = prof.fonts.get("minor")
    major = prof.fonts.get("major")
    pages = pack(harvested, w_in)

    def new_page(title):
        slide = prs.slides.add_slide(blank)
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0,
                                    Emu(prof.target[0]), Emu(prof.target[1]))
        _solid(bg, "FFFFFF")
        _text(slide.shapes, PAGE_X0, 0.42, w_in - 0.8, 0.40, title, 18, "222222",
              bold=True, font=major)
        return slide

    for n, items in enumerate(pages):
        mark = CIRCLED[n] if n < len(CIRCLED) else f"({n + 1})"
        slide = new_page(f"Shape palette {mark}")
        for idx, x, y in items:
            picked, ox, oy, _w, _h = harvested[idx]
            cx = max(PAGE_X0, x)
            _text(slide.shapes, cx, y, PAGE_X1 - cx, 0.20, prof.harvest[idx][0],
                  9, "595959", font=minor)
            place(slide.shapes._spTree, picked, ox, oy, x, y + CAP_H)
        renumber_ids(slide.shapes._spTree)

    if prof.swatches or prof.type_ladder:
        mark = CIRCLED[len(pages)] if len(pages) < len(CIRCLED) else f"({len(pages) + 1})"
        slide = new_page(f"Shape palette {mark} Color tokens and type scale")
        _token_page(slide.shapes, prof, w_in, h_in)
        renumber_ids(slide.shapes._spTree)
        return len(pages) + 1
    return len(pages)


def _token_page(shapes, prof: Profile, w_in, h_in) -> None:
    minor, major = prof.fonts.get("minor"), prof.fonts.get("major")
    cols = 5
    cell_w = (w_in - 2 * PAGE_X0) / cols
    if prof.swatches:
        _text(shapes, PAGE_X0, 1.15, 6.0, 0.30,
              f"Color tokens — {len(prof.swatches)} colors measured in the source deck", 14, "222222",
              bold=True, font=major)
        for i, sw in enumerate(prof.swatches):
            hexval, label = (sw + ("",))[:2]
            col, row = i % cols, i // cols
            x, y = PAGE_X0 + col * cell_w, 1.60 + row * 1.00
            chip = shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                    Inches(cell_w - 0.25), Inches(0.46))
            _solid(chip, hexval)
            _text(shapes, x, y + 0.50, cell_w - 0.25, 0.18, f"#{hexval}", 9,
                  "222222", bold=True, font=minor)
            _text(shapes, x, y + 0.70, cell_w - 0.25, 0.18, label, 9, "595959",
                  font=minor)
    if prof.type_ladder:
        top = 1.60 + ((len(prof.swatches) + cols - 1) // cols) * 1.00 + 0.35
        _text(shapes, PAGE_X0, top, 6.0, 0.30,
              f"Type scale — {len(prof.type_ladder)} sizes measured in the source deck", 14, "222222",
              bold=True, font=major)
        for i, pt in enumerate(prof.type_ladder):
            col, row = i % cols, i // cols
            x, y = PAGE_X0 + col * cell_w, top + 0.45 + row * 1.10
            _text(shapes, x, y, 0.70, 0.30, f"{pt}pt", 9, "595959", font=minor)
            _text(shapes, x + 0.75, y - 0.06, cell_w - 1.0, 0.60, "Body text sample", pt,
                  "222222", bold=(pt >= 14), font=major if pt >= 14 else minor)


# ─────────────────────────────────────────────────────────────────────────────
# 9. Reset document properties
# ─────────────────────────────────────────────────────────────────────────────
# python-pptx preserves docProps. Deleting all slides leaves the original slide titles
# in app.xml, the title, keywords, and author in core.xml, and the cover thumbnail
# in the package. These items are invisible in renders and escape visual checks.
_THUMB = "docProps/thumbnail"
_CORE_FIELDS = ("title", "subject", "creator", "keywords", "description",
                "lastModifiedBy", "category")
_CORE_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<cp:coreProperties'
    ' xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
    ' xmlns:dc="http://purl.org/dc/elements/1.1/"'
    ' xmlns:dcterms="http://purl.org/dc/terms/"'
    ' xmlns:dcmitype="http://purl.org/dc/dcmitype/"'
    ' xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"/>'
)
_APP_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Properties'
    ' xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"'
    ' xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
    '<Application>Microsoft Office PowerPoint</Application>'
    '<Slides>{n}</Slides>{listing}</Properties>'
)
_APP_LISTING = (
    '<HeadingPairs><vt:vector size="2" baseType="variant">'
    '<vt:variant><vt:lpstr>Slide Titles</vt:lpstr></vt:variant>'
    '<vt:variant><vt:i4>{n}</vt:i4></vt:variant></vt:vector></HeadingPairs>'
    '<TitlesOfParts><vt:vector size="{n}" baseType="lpstr">{items}</vt:vector>'
    '</TitlesOfParts>'
)


def _slide_titles(path: Path) -> list[str]:
    out = []
    for i, slide in enumerate(Presentation(str(path)).slides, 1):
        title = slide.shapes.title
        # split() removes line breaks and vertical tabs (forbidden in XML 1.0)
        text = " ".join(title.text_frame.text.split()) if title is not None else ""
        out.append(escape(text or f"Slide {i}"))
    return out


def reset_docprops(path: Path) -> None:
    """Rebuild the title list from the current slides, clear core.xml, and remove the thumbnail.

    Copy parts outside docProps byte for byte when rewriting the ZIP archive.
    """
    titles = _slide_titles(path)
    listing = _APP_LISTING.format(
        n=len(titles), items="".join(f"<vt:lpstr>{t}</vt:lpstr>" for t in titles)
    ) if titles else ""
    app = _APP_XML.format(n=len(titles), listing=listing)
    tmp = path.with_name(path.name + ".tmp")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w") as zout:
        for item in zin.infolist():
            if item.filename.startswith(_THUMB):
                continue
            data = zin.read(item.filename)
            if item.filename == "docProps/app.xml":
                data = app.encode("utf-8")
            elif item.filename == "docProps/core.xml":
                data = _CORE_XML.encode("utf-8")
            elif item.filename == "_rels/.rels":
                data = re.sub(rb"<Relationship\b[^>]*metadata/thumbnail[^>]*/>", b"", data)
            zout.writestr(item, data)
    os.replace(tmp, path)


def docprops_residue(path: Path) -> list[str]:
    """Return only the names of residual properties. Values may contain real names."""
    with zipfile.ZipFile(path) as z:
        names = z.namelist()

        def part(name):
            return z.read(name).decode("utf-8") if name in names else ""

        app, core, rels = part("docProps/app.xml"), part("docProps/core.xml"), part("_rels/.rels")
    found = []
    if any(n.startswith(_THUMB) for n in names) or "metadata/thumbnail" in rels:
        found.append("Original thumbnail remains")
    for field in _CORE_FIELDS:
        m = re.search(rf"<(?:\w+:)?{field}\b[^>]*>([^<]*)<", core)
        if m and m.group(1).strip():
            found.append(f"core.xml {field} remains")
    m = re.search(r"<TitlesOfParts>(.*?)</TitlesOfParts>", app, re.S)
    listed = re.findall(r"<vt:lpstr>(.*?)</vt:lpstr>", m.group(1), re.S) if m else []
    titles = _slide_titles(path)
    if listed != titles:
        found.append(f"app.xml Slide Titles ({len(listed)} entries) != current slides ({len(titles)} slides)")
    return found


def docprops_selftest() -> int:
    """Check that seeded properties are detected and that the reset deck passes."""
    def rest(p):
        with zipfile.ZipFile(p) as z:
            return {n: z.read(n) for n in z.namelist()
                    if not n.startswith("docProps/") and n != "_rels/.rels"}

    with tempfile.TemporaryDirectory() as d:
        p = Path(d) / "probe.pptx"
        prs = Presentation()  # The default template includes a thumbnail and an unrelated title list
        prs.slides.add_slide(prs.slide_layouts[0]).shapes.title.text_frame.text = "A & B\x0bC"
        prs.slides.add_slide(prs.slide_layouts[6])
        cp = prs.core_properties
        cp.title, cp.keywords, cp.author = "Original deck title", "Original keywords", "Original author"
        prs.save(str(p))
        before = rest(p)

        dirty = docprops_residue(p)
        for want in ("thumbnail", "title", "keywords", "creator", "Slide Titles"):
            assert any(want in f for f in dirty), f"Positive control missed {want} / {dirty}"

        reset_docprops(p)
        clean = docprops_residue(p)
        assert clean == [], f"False positive in negative control - {clean}"
        assert rest(p) == before, "Parts outside docProps changed"
        assert len(Presentation(str(p)).slides) == 2, "Could not reopen the two-slide deck after reset"
    print(f"PASS document properties self-test - positive control {len(dirty)} findings, negative control 0, "
          f"{len(before)} parts outside docProps byte-for-byte identical")
    return 0


# ─────────────────────────────────────────────────────────────────────────────
# 10. Self-checks
# ─────────────────────────────────────────────────────────────────────────────
def selftest(prof: Profile) -> int:
    prs = Presentation(str(prof.out))
    fails = []
    if (prs.slide_width, prs.slide_height) != tuple(prof.target):
        fails.append(f"Slide size {prs.slide_width}x{prs.slide_height} != {prof.target}")
    names = [l.name for l in prs.slide_masters[0].slide_layouts]
    for layout in prs.slide_masters[0].slide_layouts:
        for sh in layout.shapes:
            w, h, x = sh.width, sh.height, sh.left
            if w is None or h is None or x is None:
                continue
            if w < 0 or h < 0 or (w == 0 and h == 0):
                fails.append(f"Negative or zero size - {layout.name}/{sh.name}")
            if sh.shape_type != 13 and x + w > prof.target[0] + 20000:
                fails.append(f"Extends past the right edge - {layout.name}/{sh.name}")
    scopes = [("master", prs.slide_masters[0].element.xml)]
    scopes += [(l.name, l.element.xml) for l in prs.slide_masters[0].slide_layouts]
    scopes += [("theme", prs.slide_masters[0].part.part_related_by(RT.THEME)
                .blob.decode("utf-8"))]
    for label, xml in scopes:
        for banned in prof.office_remap:
            if f'val="{banned}"' in xml:
                fails.append(f"Office default color remains - {label}/{banned}")
        for banned in ("Calibri", "Cambria"):
            if banned in xml:
                fails.append(f"Office default font remains - {label}/{banned}")
        for banned in prof.banned_colors:
            if banned in xml:
                fails.append(f"Prohibited color found - {label}/{banned}")
    for word in prof.d.get("forbidden_strings", []):
        for label, xml in scopes:
            if word in xml:
                fails.append(f"Source text remains - {label}/{word}")
    fails += [f"Document properties - {m}" for m in docprops_residue(prof.out)]

    print(f"Layouts ({len(names)}) - {', '.join(names)}")
    print(f"Slides ({len(prs.slides._sldIdLst)})")
    if fails:
        for f in fails:
            print("FAIL", f)
        return 1
    print("PASS all six checks - slide size, shape size, right edge, theme, text removal, document properties")
    return 0


# ─────────────────────────────────────────────────────────────────────────────
# main
# ─────────────────────────────────────────────────────────────────────────────
def _load_hook(prof: Profile):
    if not prof.custom_layouts:
        return None
    path = prof.path.parent / prof.custom_layouts
    spec = importlib.util.spec_from_file_location("deck_custom", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    mod.ENGINE = sys.modules[__name__]   # Let the hook use _text, _solid, and other helpers
    return mod


def main() -> int:
    if sys.argv[1:2] and sys.argv[1] in (
        "faithful-extract", "faithful-aspect", "faithful-check", "faithful-report"
    ):
        from faithful_profile import dispatch
        return dispatch(sys.argv[1:], Profile, reset_docprops, docprops_residue, drop_all_slides)
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("profile", nargs="?")
    ap.add_argument("--sample", action="store_true", help="also create a sample deck covering each layout")
    ap.add_argument("--no-stencil", dest="stencil", action="store_false",
                    help="omit the shape palette")
    ap.add_argument("--selftest", action="store_true", help="check the output only")
    ap.add_argument("--docprops", nargs="+", metavar="PPTX",
                    help="reset only the document properties of existing .pptx files (no profile required)")
    ap.add_argument("--docprops-selftest", action="store_true",
                    help="test the document property reset with positive and negative controls")
    args = ap.parse_args()

    if args.docprops_selftest:
        return docprops_selftest()
    if args.docprops:
        rc = 0
        for p in map(Path, args.docprops):
            before = docprops_residue(p)
            reset_docprops(p)
            left = docprops_residue(p)
            print("FAIL" if left else "PASS", p.name,
                  f"- before reset {len(before)} findings, after reset {len(left)} findings", *left)
            rc |= bool(left)
        return rc
    if not args.profile:
        ap.error("a profile is required")

    prof = Profile(Path(args.profile).resolve())
    if args.selftest:
        return selftest(prof)
    if not prof.src.exists():
        print(f"Source file not found - {prof.src}", file=sys.stderr)
        return 2

    prof.out.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(prof.src, prof.out)
    prs = Presentation(str(prof.out))
    old_w, old_h = prs.slide_width, prs.slide_height
    new_w, new_h = prof.target
    k = new_w / old_w
    print(f"Slide size {old_w}x{old_h} -> {new_w}x{new_h} (horizontal scale x{k:.4f})")
    if old_h != new_h:
        print("  Warning - slide height is changing. The engine leaves vertical coordinates unchanged.",
              file=sys.stderr)

    # 1. Harvest before deleting slides because body shapes exist only on slides
    harvested = ([harvest(prs, s, k, prof.office_remap, prof.labels) for s in prof.harvest]
                 if args.stencil else [])
    if args.stencil:
        miss = [prof.harvest[i][0] for i, h in enumerate(harvested) if h is None]
        print(f"Harvested {sum(1 for h in harvested if h)}/{len(prof.harvest)} components"
              + (f", failed {miss}" if miss else ""))

    print(f"Removed {drop_all_slides(prs)} slides")
    prs.slide_width, prs.slide_height = Emu(new_w), Emu(new_h)
    master = prs.slide_masters[0]

    retarget(master.element.find(P + "cSld").find(P + "spTree"), old_w, new_w)
    scrubbed = scrub_office_colors(master.element, prof.office_remap)
    for layout in master.slide_layouts:
        retarget(layout.element.find(P + "cSld").find(P + "spTree"), old_w, new_w,
                 prof.title_names)
        blank_layout_text(layout, prof.layout_text)
        scrubbed += scrub_office_colors(layout.element, prof.office_remap)
    print(f"Replaced {scrubbed} Office default colors in layouts and the master")

    for pn in swap_backgrounds(prs, k, prof.bg_keep):
        print(f"Widened background - {pn}")

    register_theme(master, prof.theme, prof.fonts, prof.office_remap)
    print(f"Replaced {scrub_all_themes(prs, prof.office_remap)} default colors in theme parts")

    blank_name = prof.blank_layout or master.slide_layouts[-1].name
    blank = [l for l in master.slide_layouts if l.name == blank_name][0]

    hook = _load_hook(prof)
    if hook:
        for name, fn in getattr(hook, "LAYOUTS", []):
            transplant(prs, clone_layout(prs, blank, name), fn, blank)
            print(f"Added custom layout - {name}")

    if args.stencil and harvested:
        print(f"Added {add_stencil(prs, harvested, prof, blank)} shape palette slides")

    prs.save(str(prof.out))
    reset_docprops(prof.out)
    print(f"Saved {prof.out.name} "
          f"({prof.out.stat().st_size / 1048576:.1f} MB, "
          f"slides {len(prs.slides._sldIdLst)})")

    if args.sample:
        smp = Presentation(str(prof.out))
        for layout in smp.slide_masters[0].slide_layouts:
            slide = smp.slides.add_slide(layout)
            if slide.shapes.title is not None:
                slide.shapes.title.text_frame.text = f"Sample · {layout.name}"
        sp = prof.out.with_name(prof.out.stem + "_sample.pptx")
        smp.save(str(sp))
        reset_docprops(sp)
        print(f"Saved {sp.name} ({len(smp.slides._sldIdLst)} slides)")

    return selftest(prof)


if __name__ == "__main__":
    raise SystemExit(main())
