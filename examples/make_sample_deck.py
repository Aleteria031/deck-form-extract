#!/usr/bin/env python
"""Build a synthetic 4:3 sample deck for trying deck_form_extract.py.

Everything in the deck is made here: shapes, text and the small PNG images.
It contains the cases the extractor has to handle:

  master / layouts : a full-bleed header band, a right-anchored badge, a
                     left-anchored mark, a full-bleed background picture,
                     and a footer text box whose wording should not survive
  slides           : rounded cards and a chip, circles (must stay circles),
                     a table (its width lives in gridCol), a group, a top-level
                     picture, a picture fill, a picture bullet and a shadow

Usage:
    python make_sample_deck.py [output.pptx]      # default: sample_4x3.pptx next to this file
"""
from __future__ import annotations

import copy
import io
import sys
from pathlib import Path

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Emu, Inches, Pt

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

# Strings that must not appear in the extracted template (see sample_profile.json).
BRAND = "Sample Deck Co."
PROJECT = "Project Nimbus"

INK = "1F2A44"      # dark navy, used as a brand color
ACCENT = "4F81BD"   # an Office default blue, so the color remap has work to do
WARM = "E07A3F"


def _png(color, size=(64, 64), gradient=False) -> io.BytesIO:
    img = Image.new("RGB", size, color)
    if gradient:
        w, h = size
        px = img.load()
        for x in range(w):
            shade = 200 + int(55 * x / max(1, w - 1))
            for y in range(h):
                px[x, y] = (shade, shade, 255)
    buf = io.BytesIO()
    img.save(buf, "PNG")
    buf.seek(0)
    return buf


def _fill(shape, hexval, line=False):
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(hexval)
    if not line:
        shape.line.fill.background()


def _label(shape, text, size=12, hexval="FFFFFF", bold=False):
    tf = shape.text_frame
    tf.text = text
    run = tf.paragraphs[0].runs[0]
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(hexval)


def _name(shape, name):
    shape._element.find(".//" + P + "cNvPr").set("name", name)


def _move_to(tree, slide, names):
    """Move shapes built on a scratch slide into a master or layout spTree."""
    for el in list(slide.shapes._spTree):
        nv = el.find(".//" + P + "cNvPr")
        if nv is not None and nv.get("name") in names:
            tree.append(copy.deepcopy(el))


def _drop_slide(prs, slide):
    lst = prs.slides._sldIdLst
    for sld_id in list(lst):
        if prs.part.related_part(sld_id.get(R + "id")) is slide.part:
            prs.part.drop_rel(sld_id.get(R + "id"))
            lst.remove(sld_id)


def _renumber(tree):
    for n, nv in enumerate(tree.iter(P + "cNvPr"), 1):
        nv.set("id", str(n))


def build_chrome(prs):
    """Header band, badge and mark on the master; background and footer on one layout."""
    w, h = prs.slide_width, prs.slide_height
    master = prs.slide_masters[0]
    layout = [l for l in master.slide_layouts if l.name == "Title Only"][0]
    scratch = prs.slides.add_slide(master.slide_layouts[6])

    band = scratch.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, w, Inches(0.35))
    _fill(band, INK)
    _name(band, "Header Band")
    badge = scratch.shapes.add_shape(MSO_SHAPE.OVAL, w - Inches(0.65), Inches(6.75),
                                     Inches(0.5), Inches(0.5))
    _fill(badge, WARM)
    _name(badge, "Page Badge")
    mark = scratch.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.4), Inches(6.85),
                                    Inches(0.3), Inches(0.3))
    _fill(mark, ACCENT)
    _name(mark, "Corner Mark")
    footer = scratch.shapes.add_textbox(Inches(0.8), Inches(6.85), Inches(5.5), Inches(0.3))
    _label(footer, f"{BRAND} | {PROJECT} | internal", 10, INK)
    _name(footer, "Footer Text")
    rule = scratch.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(6.65), w, Emu(19050))
    _fill(rule, ACCENT)
    _name(rule, "Footer Rule")

    master_tree = master.element.find(P + "cSld").find(P + "spTree")
    _move_to(master_tree, scratch, {"Header Band", "Page Badge", "Corner Mark"})
    layout_tree = layout.element.find(P + "cSld").find(P + "spTree")

    # Background picture: the image relationship has to belong to the layout part.
    _img_part, rid = layout.part.get_or_add_image_part(_png("white", (400, 300), True))
    pic = scratch.shapes.add_picture(_png("white"), 0, 0, w, h)
    _name(pic, "Background")
    pic_el = copy.deepcopy(pic._element)
    pic_el.find(".//" + A + "blip").set(R + "embed", rid)
    layout_tree.insert(2, pic_el)          # behind everything after nvGrpSpPr/grpSpPr
    _move_to(layout_tree, scratch, {"Footer Text", "Footer Rule"})

    # Give the layout title its own position so the title-width rule has something to act on.
    title = [s for s in layout.placeholders if s.name == "Title 1"][0]
    title.left, title.top, title.width, title.height = (
        Inches(0.5), Inches(0.5), Inches(9.0), Inches(0.9))

    _renumber(master_tree)
    _renumber(layout_tree)
    _drop_slide(prs, scratch)


def slide_cards(prs, blank):
    s = prs.slides.add_slide(blank)
    for i, word in enumerate(("Collect field notes", "Sort by theme", "Share the summary")):
        card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6 + i * 3.0),
                                  Inches(1.6), Inches(2.8), Inches(1.8))
        _fill(card, ACCENT)
        _label(card, f"{word} for {PROJECT}", 14)
    chip = s.shapes.add_shape(MSO_SHAPE.PENTAGON, Inches(0.6), Inches(0.9),
                              Inches(1.6), Inches(0.45))
    _fill(chip, WARM)
    _label(chip, "Step", 12, bold=True)


def slide_circles(prs, blank):
    s = prs.slides.add_slide(blank)
    xs = []
    for i in range(3):
        x = Inches(1.2 + i * 2.9)
        dot = s.shapes.add_shape(MSO_SHAPE.OVAL, x, Inches(2.4), Inches(1.0), Inches(1.0))
        _fill(dot, INK)
        _label(dot, f"0{i + 1}", 20, bold=True)
        xs.append(x)
    for a, b in zip(xs, xs[1:]):
        s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, a + Inches(1.0), Inches(2.9),
                               b, Inches(2.9))


def slide_table(prs, blank):
    s = prs.slides.add_slide(blank)
    rows = (("Item", "Owner", "Due"),
            ("Draft outline", f"{BRAND} team", "Week 1"),
            ("Review round", "Editors", "Week 2"))
    frame = s.shapes.add_table(3, 3, Inches(0.8), Inches(1.5), Inches(8.0), Inches(1.5))
    for r, row in enumerate(rows):
        for c, text in enumerate(row):
            frame.table.cell(r, c).text = text


def slide_media(prs, blank):
    s = prs.slides.add_slide(blank)
    group = s.shapes.add_group_shape()
    left = group.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.4),
                                  Inches(1.5), Inches(1.0))
    _fill(left, INK)
    right = group.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(2.3), Inches(1.4),
                                   Inches(1.0), Inches(1.0))
    _fill(right, WARM)

    s.shapes.add_picture(_png((120, 160, 200)), Inches(4.0), Inches(1.4),
                         Inches(1.6), Inches(1.2))

    # A rectangle filled with a picture (a:blipFill inside spPr).
    filled = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.0), Inches(1.4),
                                Inches(2.4), Inches(1.2))
    _part, rid = s.part.get_or_add_image_part(_png((200, 120, 90)))
    sppr = filled._element.spPr
    for tag in ("solidFill", "noFill", "gradFill"):
        for old in sppr.findall(A + tag):
            sppr.remove(old)
    blip_fill = etree.SubElement(sppr, A + "blipFill")
    sppr.remove(blip_fill)
    sppr.insert(list(sppr).index(sppr.find(A + "prstGeom")) + 1, blip_fill)
    etree.SubElement(blip_fill, A + "blip").set(R + "embed", rid)
    etree.SubElement(etree.SubElement(blip_fill, A + "stretch"), A + "fillRect")

    # A text box whose bullets are pictures (a:buBlip), and a card with a shadow.
    box = s.shapes.add_textbox(Inches(0.6), Inches(3.4), Inches(4.0), Inches(1.4))
    box.text_frame.text = f"Picture bullet line about {PROJECT}"
    _p2, bullet_rid = s.part.get_or_add_image_part(_png((40, 40, 40), (16, 16)))
    ppr = box.text_frame.paragraphs[0]._p.get_or_add_pPr()
    etree.SubElement(etree.SubElement(ppr, A + "buBlip"), A + "blip").set(R + "embed", bullet_rid)

    card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(5.0), Inches(3.4),
                              Inches(3.4), Inches(1.4))
    _fill(card, "FFFFFF", line=True)
    _label(card, "Shadowed note card with several words", 12, INK)
    effect = etree.SubElement(card._element.spPr, A + "effectLst")
    shadow = etree.SubElement(effect, A + "outerShdw",
                              blurRad="38100", dist="25400", dir="5400000")
    etree.SubElement(etree.SubElement(shadow, A + "srgbClr", val="000000"),
                     A + "alpha", val="40000")


def slide_title(prs):
    layout = [l for l in prs.slide_masters[0].slide_layouts if l.name == "Title Only"][0]
    s = prs.slides.add_slide(layout)
    s.shapes.title.text = f"{PROJECT} quarterly review"


def build(path: Path) -> Path:
    prs = Presentation()                       # python-pptx default: 4:3, 10 x 7.5 in
    assert (prs.slide_width, prs.slide_height) == (Inches(10), Inches(7.5))
    build_chrome(prs)
    blank = prs.slide_masters[0].slide_layouts[6]
    slide_title(prs)
    slide_cards(prs, blank)
    slide_circles(prs, blank)
    slide_table(prs, blank)
    slide_media(prs, blank)
    for slide in prs.slides:
        _renumber(slide.shapes._spTree)
    cp = prs.core_properties
    cp.title, cp.author, cp.keywords = f"{PROJECT} deck", f"{BRAND} author", PROJECT
    prs.save(str(path))
    return path


if __name__ == "__main__":
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name("sample_4x3.pptx")
    print("written:", build(out))
