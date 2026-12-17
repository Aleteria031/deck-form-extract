#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Measure a deck and automatically identify candidate components.

**Measure the source deck first** with this script before writing a `deck_form_extract.py` profile.
Errors in estimated values propagate throughout the template.

Output
----
    --facts    Measure slide size, layouts, theme, fonts, colors, shapes, and backgrounds (default)
    --clusters List candidate bounding boxes by grouping nearby shapes
    --profile <path>  Combine both results in a **draft JSON profile**

Usage
------
    python survey_deck.py <deck.pptx>
    python survey_deck.py <deck.pptx> --clusters --min-shapes 3 --top 40
    python survey_deck.py <deck.pptx> --profile draft.json
"""
from __future__ import annotations

import argparse
import collections
import json
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
RT_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
EMU_IN = 914400
SHAPE_TAGS = ("sp", "pic", "cxnSp", "graphicFrame", "grpSp")

# Office 2007/2013 default palette. Flag any remaining matches for replacement.
OFFICE_DEFAULTS = ["4F81BD", "4472C4", "5B9BD5", "44546A", "ED7D31", "FFC000",
                   "A5A5A5", "70AD47", "E7E6E6", "0563C1", "954F72"]


def box(el):
    xfrm = el.find(".//" + A + "xfrm")
    if xfrm is None:
        xfrm = el.find(P + "xfrm")   # A graphicFrame containing a table uses p:xfrm
    if xfrm is None:
        return None
    off, ext = xfrm.find(A + "off"), xfrm.find(A + "ext")
    if off is None or ext is None:
        return None
    return (int(off.get("x")), int(off.get("y")),
            int(ext.get("cx")), int(ext.get("cy")))


def facts(prs, path: Path) -> dict:
    w, h = prs.slide_width, prs.slide_height
    m = prs.slide_masters[0]
    out = {
        "file": path.name,
        "slide_size_emu": [w, h],
        "slide_size_in": [round(w / EMU_IN, 4), round(h / EMU_IN, 4)],
        "ratio": round(w / h, 4),
        "slides": len(prs.slides._sldIdLst),
        "layouts": [l.name for l in m.slide_layouts],
    }
    theme = m.part.part_related_by(RT_THEME)
    root = etree.fromstring(theme.blob)
    ns = {"a": A[1:-1]}
    scheme = {}
    for ch in root.find(".//a:clrScheme", ns):
        tag = ch.tag.split("}")[1]
        v = ch.find("a:srgbClr", ns)
        sv = ch.find("a:sysClr", ns)
        scheme[tag] = v.get("val") if v is not None else (
            sv.get("lastClr") if sv is not None else "?")
    fs = root.find(".//a:fontScheme", ns)
    out["theme_colors"] = scheme
    out["theme_fonts"] = {
        which: (fs.find("a:" + which, ns).find("a:latin", ns).get("typeface"))
        for which in ("majorFont", "minorFont")
    }

    geom, hexes, sizes, faces = (collections.Counter() for _ in range(4))
    eff = collections.Counter()
    tbl = grp = pic = grad = 0
    for s in prs.slides:
        t = s.shapes._spTree
        for sp in t.iter(P + "sp"):
            g = sp.find(".//" + A + "prstGeom")
            geom[g.get("prst") if g is not None else "custom"] += 1
            spPr = sp.find(P + "spPr")
            if spPr is not None:
                if spPr.find(A + "gradFill") is not None:
                    grad += 1
                e = spPr.find(A + "effectLst")
                if e is not None and len(e):
                    eff[e[0].tag.split("}")[1]] += 1
            for c in sp.iter(A + "srgbClr"):
                hexes["#" + c.get("val")] += 1
            for r in sp.iter(A + "rPr"):
                if r.get("sz"):
                    sizes[int(r.get("sz")) / 100] += 1
                f = r.find(A + "latin")
                if f is not None:
                    faces[f.get("typeface")] += 1
        grp += len(list(t.iter(P + "grpSp")))
        pic += len(list(t.iter(P + "pic")))
        for gf in t.iter(P + "graphicFrame"):
            if "<a:tbl>" in gf.xml:
                tbl += 1
    out["prst_geom"] = geom.most_common(24)
    out["colors_top"] = hexes.most_common(20)
    out["font_sizes"] = sorted(sizes.items())
    out["fonts_used"] = faces.most_common()
    out["effects"] = eff.most_common()
    out["counts"] = {"tables": tbl, "groups": grp, "pictures": pic,
                     "gradient_fills": grad}
    out["office_defaults_present"] = [
        hx for hx in OFFICE_DEFAULTS
        if any(f'val="{hx}"' in x for x in
               [m.element.xml, theme.blob.decode("utf-8")]
               + [l.element.xml for l in m.slide_layouts])]

    bgs = []
    seen = set()
    for l in m.slide_layouts:
        for sh in l.shapes:
            if sh.shape_type == 13 and sh.width >= w - 20000:
                im = sh.image
                if im.sha1 in seen:
                    continue
                seen.add(im.sha1)
                bgs.append({"layout": l.name, "size_px": list(im.size),
                            "ext": im.ext, "bytes": len(im.blob)})
    out["layout_backgrounds"] = bgs
    return out


def clusters(prs, gap_in: float, min_shapes: int, top: int):
    """Group top-level shapes within the gap on each slide into candidate components."""
    gap = int(gap_in * EMU_IN)
    cands = []
    for sn, s in enumerate(prs.slides, 1):
        items = []
        for el in s.shapes._spTree:
            if el.tag.split("}")[-1] not in SHAPE_TAGS:
                continue
            b = box(el)
            if b and b[2] > 0 and b[3] > 0:
                items.append((b, el))
        n = len(items)
        parent = list(range(n))

        def find(i):
            while parent[i] != i:
                parent[i] = parent[parent[i]]
                i = parent[i]
            return i

        for i in range(n):
            xi, yi, wi, hi = items[i][0]
            for j in range(i + 1, n):
                xj, yj, wj, hj = items[j][0]
                if (xi - gap < xj + wj and xj - gap < xi + wi
                        and yi - gap < yj + hj and yj - gap < yi + hi):
                    a, b_ = find(i), find(j)
                    if a != b_:
                        parent[a] = b_
        groups = collections.defaultdict(list)
        for i in range(n):
            groups[find(i)].append(i)
        for idxs in groups.values():
            if len(idxs) < min_shapes:
                continue
            xs = [items[i][0] for i in idxs]
            x0 = min(b[0] for b in xs) / EMU_IN
            y0 = min(b[1] for b in xs) / EMU_IN
            x1 = max(b[0] + b[2] for b in xs) / EMU_IN
            y1 = max(b[1] + b[3] for b in xs) / EMU_IN
            geoms = collections.Counter()
            for i in idxs:
                g = items[i][1].find(".//" + A + "prstGeom")
                geoms[g.get("prst") if g is not None else
                      items[i][1].tag.split("}")[-1]] += 1
            cands.append({
                "slide": sn, "shapes": len(idxs),
                "bbox": [round(x0 - 0.02, 2), round(y0 - 0.02, 2),
                         round(x1 + 0.02, 2), round(y1 + 0.02, 2)],
                "size_in": [round(x1 - x0, 2), round(y1 - y0, 2)],
                "geom": geoms.most_common(5),
            })
    cands.sort(key=lambda c: (-c["shapes"],
                              -(c["size_in"][0] * c["size_in"][1])))
    return cands[:top]


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("deck")
    ap.add_argument("--clusters", action="store_true")
    ap.add_argument("--gap", type=float, default=0.25, help="group shapes within this gap (inches)")
    ap.add_argument("--min-shapes", type=int, default=2)
    ap.add_argument("--top", type=int, default=40)
    ap.add_argument("--profile", help="write the draft JSON profile to this path")
    args = ap.parse_args()

    path = Path(args.deck).resolve()
    prs = Presentation(str(path))
    f = facts(prs, path)

    print(f"== {f['file']}")
    print(f"  Slide size {f['slide_size_in'][0]}x{f['slide_size_in'][1]}in "
          f"({f['slide_size_emu']}) ratio {f['ratio']}, slides ({f['slides']})")
    print(f"  Layouts ({len(f['layouts'])}) - {', '.join(f['layouts'])}")
    print(f"  Theme fonts {f['theme_fonts']}")
    print(f"  Theme colors {f['theme_colors']}")
    print(f"  Fonts used {f['fonts_used']}")
    print(f"  Font sizes {f['font_sizes']}")
    print(f"  Most common colors {f['colors_top'][:12]}")
    print(f"  Shapes {f['prst_geom'][:12]}")
    print(f"  Effects {f['effects']}, {f['counts']}")
    print(f"  Remaining Office default colors {f['office_defaults_present']}")
    print(f"  Layout backgrounds {f['layout_backgrounds']}")

    cl = []
    if args.clusters or args.profile:
        cl = clusters(prs, args.gap, args.min_shapes, args.top)
        print(f"\n== Candidate components ({len(cl)}) (gap {args.gap}in, minimum {args.min_shapes} shapes)")
        for c in cl:
            print(f"  s{c['slide']:<3} {c['shapes']:>3} shapes "
                  f"{c['size_in'][0]:>5.2f}x{c['size_in'][1]:<5.2f} "
                  f"bbox={c['bbox']} {c['geom']}")

    if args.profile:
        w = f["slide_size_emu"][0]
        draft = {
            "name": path.stem,
            "source": str(path),
            "out": str(path.with_name(path.stem + "_template.pptx")),
            "target": [12192000, 6858000],
            "title_names": ["Title 1"],
            "fonts": {"major": f["theme_fonts"]["majorFont"],
                      "minor": f["theme_fonts"]["minorFont"]},
            "theme": {},
            "office_remap": {hx: "TODO" for hx in f["office_defaults_present"]},
            "layout_text": {},
            "background_keep_px": None,
            "forbidden_strings": [],
            "swatches": [[c[0].lstrip("#"), "TODO"] for c in f["colors_top"][:10]],
            "type_ladder": [int(s) for s, _ in f["font_sizes"]],
            "harvest": [[f"Candidate s{c['slide']} {c['geom'][0][0]}", c["slide"], c["bbox"]]
                        for c in cl],
            "_facts": f,
        }
        Path(args.profile).write_text(
            json.dumps(draft, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\nDraft profile - {args.profile} "
              f"(harvest {len(cl)} entries, fill in the TODO values manually)")
        if w != 9144000:
            print("  Warning - the source width differs from 10in. Check target.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
