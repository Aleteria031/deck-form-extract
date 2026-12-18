"""Turn selected PDF drawing paths into editable, ordered slide objects."""
from bisect import bisect_left
from collections import Counter
import math
import re
import sys
from zipfile import ZipFile

import fitz
from lxml import etree as ET
import numpy as np
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

from faithful_aspect import eligible, indexed
from faithful_metric_v1 import near, spans
from faithful_profile import color, outputs, require, save_new, sha, write

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def node(parent, tag, **data):
    return ET.SubElement(parent, qn("a:" + tag), **{k: str(v) for k, v in data.items()})


def hexcolor(rgb):
    return "".join(f"{round(v):02X}" for v in rgb)


def pdfcolor(rgb):
    return hexcolor(255 * v for v in rgb) if rgb else None


def lum(c):
    rgb = [v / 255 for v in bytes.fromhex(c)]
    return sum(w * (v / 12.92 if v <= .04045 else ((v + .055) / 1.055)**2.4)
               for w, v in zip((.2126, .7152, .0722), rgb))


def contrast(a, b):
    l, h = sorted([lum(a), lum(b)])
    return (h + .05) / (l + .05)


def paint(fill, color, opacity=None):
    if color is None:
        fill.background()
        return
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(color)
    if opacity is not None and opacity < 1:
        node(fill._xPr.solidFill[0], "alpha", val=round(opacity * 100000))


def gradient(obj, stops, deg=0):
    obj.fill.gradient()
    g = obj._element.spPr.find(qn("a:gradFill"))
    g.clear()
    gs = node(g, "gsLst")
    for i, color in enumerate(stops):
        node(node(gs, "gs", pos=round(i*100000/(len(stops)-1))), "srgbClr", val=color)
    node(g, "lin", ang=int(deg*60000), scaled=0)


def curve(obj, items, bound, closed):
    """Keep PDF subpaths and cubic controls in local EMU."""
    pr = obj._element.spPr
    geom = ET.Element(qn("a:custGeom"))
    pr.replace(pr.prstGeom, geom)
    for k in ("avLst", "gdLst", "ahLst", "cxnLst"):
        node(geom, k)
    node(geom, "rect", l="l", t="t", r="r", b="b")
    path = node(node(geom, "pathLst"), "path", w=max(1, Pt(bound.width)), h=max(1, Pt(bound.height)))
    def point(par, pt):
        node(par, "pt", x=round(12700*(pt[0]-bound.x0)), y=round(12700*(pt[1]-bound.y0)))
    last = None
    for op, *pts in items:
        if op == "re":
            r = pts[0]
            pts = [r.tl, r.tr, r.br, r.bl, r.tl]
        elif op == "qu":
            q = pts[0]
            pts = [q.ul, q.ur, q.lr, q.ll, q.ul]
        elif op not in ("l", "c"):
            raise ValueError(f"Unsupported PDF operation {op}")
        if last is None or math.dist(last, pts[0]) > .01:
            if last is not None and closed:
                node(path, "close")
            point(node(path, "moveTo"), pts[0])
        cubic = node(path, "cubicBezTo") if op == "c" else None
        for pt in pts[1:]:
            point(cubic if cubic is not None else node(path, "lnTo"), pt)
        last = pts[-1]
    if closed:
        node(path, "close")


def ellipse(items, rect):
    if len(items) != 4 or any(it[0] != "c" for it in items):
        return False
    for _, a, b, c, d in items:
        for t in (0, .25, .5, .75, 1):
            v = a*(1-t)**3 + b*(3*t*(1-t)**2) + c*(3*t*t*(1-t)) + d*t**3
            r = math.hypot(2*(v.x-rect.x0)/rect.width-1, 2*(v.y-rect.y0)/rect.height-1)
            if abs(r-1) > .01:
                return False
    return True


def luminance(color):
    def linear(c):
        v = c / 255
        return v / 12.92 if v <= .04045 else ((v + .055) / 1.055) ** 2.4
    return sum(linear(c) * w for c, w in zip(bytes.fromhex(color), (.2126729, .7151522, .0721750)))


def color_map(colors, palette, curve=None, neutral=False):
    keys = sorted(palette, key=lambda k: luminance(palette[k]))
    require(len(keys) >= 2, "A curve requires at least two theme colors")
    ramp = {}
    for a, b in zip(keys, keys[1:]):
        x, y = bytes.fromhex(palette[a]), bytes.fromhex(palette[b])
        for i in range(256):
            rgb = bytes(round(u + (v-u)*i/255) for u, v in zip(x, y)).hex().upper()
            ramp[luminance(rgb)] = (rgb, a, b, i)
    if neutral:
        for c in colors:
            if len(set(bytes.fromhex(c))) == 1:
                ramp[luminance(c)] = (c, None, None, 0)
    levels = sorted(ramp)
    ordered = sorted(set(map(luminance, colors)))
    if len(ordered) > len(levels):
        raise ValueError("Not enough palette levels")
    lookup = {}
    hi = len(levels)
    for lo in reversed(range(len(ordered))):
        y = ordered[lo]
        goal = y
        if curve:
            for (a, u), (b, v) in zip(curve, curve[1:]):
                if a <= goal <= b:
                    goal = u + (v-u)*(goal-a)/(b-a)
                    break
        j = bisect_left(levels, goal, lo, hi)
        if j == hi or (j > lo and goal-levels[j-1] < levels[j]-goal):
            j -= 1
        lookup[y] = ramp[levels[j]]
        hi = j
    return {c: lookup[luminance(c)] for c in sorted(colors)}


def painted(name):
    return name.endswith(".xml") and name.startswith(("ppt/slides/", "ppt/theme/", "ppt/charts/"))


def recolor(stage, cfg, receipt):
    theme = cfg.profile.theme
    palette = {k:color(v) for k,v in theme.items() if isinstance(v,str) and re.fullmatch(r"[0-9a-fA-F]{6}", v)}
    tokens = {k.upper():palette[v] for k,v in cfg.colors["tokens"].items()}
    curves = cfg.colors["curves"]
    if not (tokens or curves or cfg.colors["stops"]):
        return
    converted = stage.with_name("color.pptx")
    with ZipFile(stage) as archive, ZipFile(converted, "x") as dest:
        for entry in archive.infolist():
            name = entry.filename
            data = archive.read(entry)
            if painted(name):
                xml = ET.fromstring(data)
                nodes = list(xml.iter(qn("a:srgbClr")))
                match = re.fullmatch(r"ppt/slides/slide(\d+)\.xml", name)
                curve = curves.get(match[1]) if match else None
                table = dict(tokens)
                if curve:
                    values = {el.get("val").upper() for el in nodes} - tokens.keys()
                    table.update({k:v[0] for k,v in color_map(values,palette,curve["points"],
                                                               curve.get("neutral", False)).items()})
                used = {}
                for el in nodes:
                    old = el.get("val").upper()
                    if old in table:
                        used[old] = table[old]
                        el.set("val", table[old])
                if used:
                    receipt[name] = used
                if name.startswith("ppt/theme/"):
                    scheme = xml.find(".//"+qn("a:clrScheme"))
                    if scheme is not None:
                        for slot in scheme:
                            key = ET.QName(slot).localname
                            if key in palette:
                                slot.clear()
                                node(slot, "srgbClr", val=palette[key])
                data = ET.tostring(xml, xml_declaration=True, encoding="UTF-8", standalone=True)
            dest.writestr(entry,data)
    converted.replace(stage)


def measure(cfg, role):
    from faithful_check import bold_flag, stroke
    pg = cfg.page(role.get("doc","main"),role["page"])
    sp = min((sp for sp,_ in spans(pg)), key=lambda x:math.dist(x["bbox"][:2],role["at"]))
    size = sp["size"]
    x,y = sp["origin"]
    gaps = [s["origin"][1]-y for s,_ in spans(pg) if abs(s["origin"][0]-x)<22
            and abs(s["size"]-size)<1 and size<s["origin"][1]-y<2.2*size]
    scale = cfg.profile.target[1]/12700/pg.rect.height
    sw = stroke(pg,sp)
    bold = bold_flag(sp,cfg.markers) or (sw is not None and sw >= .085)
    pt = max(role.get("min_pt",12), round(size*scale,2))
    return dict(box=sp["bbox"], size=size, pt=pt, bold=bold, stroke_em=sw,
                leading=max(pt*1.18,min(gaps)*scale if gaps else pt*1.28))


def outline(page, sample):
    clip = fitz.Rect(sample["box"])*page.rotation_matrix
    pm = page.get_pixmap(clip=clip, dpi=300, alpha=False, colorspace=fitz.csRGB)
    rgb = np.frombuffer(pm.samples,np.uint8).reshape(pm.height,pm.width,3).astype(np.int16)
    channels = dict(zip("rgb",rgb.transpose(2,0,1)))
    mask = np.logical_and.reduce([channels[a]-channels.get(b,b) >= threshold
                                  for a,b,threshold in sample["test"]])
    lines = np.flatnonzero(mask.any(axis=1))
    require(len(lines)>=3, "Insufficient sample support")
    left,right = mask.argmax(axis=1), mask.shape[1]-mask[:,::-1].argmax(axis=1)
    def edge(i,j):
        return [(pm.x+int(j))*.24,(pm.y+int(i))*.24]
    use = [*lines[::3],lines[-1]]
    return dict(rgb=hexcolor(np.median(rgb[mask],axis=0)),
                outline=[edge(i,left[i]) for i in use]+[edge(i+1,right[i]) for i in reversed(use)])


def objects(slide, layout, roles, replace):
    keep = {v["id"] for v in layout.get("objects", [])}
    items = {z.shape_id:z for z in slide.shapes}
    require(keep <= items.keys(), "Prepared shape not found")
    removed = []
    for sid, z in items.items():
        if replace and sid not in keep and not (z.has_table or z.has_chart or hasattr(z,"shapes")
                                                 or (z.has_text_frame and z.text.strip())):
            z._element.getparent().remove(z._element)
            removed.append(sid)
    for item in layout.get("objects", []):
        z = items[item["id"]]
        if "box" in item:
            x,y,r,b = item["box"]
            z.left,z.top,z.width,z.height = Pt(x),Pt(y),Pt(r-x),Pt(b-y)
        require(z.has_table or not {"columns","row_heights"}.intersection(item), "Expected table")
        if z.has_table:
            cols, rows = z.table.columns,z.table.rows
            values = item.get("columns", [c.width for c in cols])
            require(len(values)==len(cols), "Column count differs")
            width = z.width
            used = 0
            for i,col in enumerate(cols):
                col.width = width-used if i==len(cols)-1 else round(width*values[i]/sum(values))
                used += col.width
            if "row_heights" in item:
                require(len(item["row_heights"]) == len(rows), "Row count differs")
                for row,h in zip(rows,item["row_heights"]):
                    row.height = Pt(h)
        role = roles.get(item.get("role"),{})
        leading = item.get("leading_pt",role.get("leading"))
        if role or leading:
            require(z.has_table or z.has_text_frame, "Expected text or table")
            frames = [cell.text_frame for cell in z.table.iter_cells()] if z.has_table else [z.text_frame]
            for tf in frames:
                for p in tf.paragraphs:
                    if leading:
                        p.line_spacing = Pt(leading)
                    if role:
                        for run in p.runs:
                            run.font.size,run.font.bold = Pt(role["pt"]),role["bold"]
    return removed


def plan(cfg, row, excluded):
    if row["use"] is None:
        return []
    width, height = [v/12700 for v in cfg.profile.target]
    layout = cfg.layouts.get(row["layout"], {})
    sources = {}
    def source(doc, page):
        if (doc,page) not in sources:
            pg = cfg.page(doc,page)
            sources[doc,page] = pg, pg.get_drawings()
        return sources[doc,page]
    _, paths = source(row["doc"],row["use"])
    specs = layout.get("vectors")
    if specs is None:
        specs = [dict(id=f"V{i+1}") for i in range(len(paths))]
    jobs = []
    counts = Counter()
    for spec in specs:
        doc = spec.get("doc",row["doc"])
        page = spec.get("page", row["use"])
        pg, drawings = source(doc,page)
        vid = spec["id"]
        i = int(vid[1:])-1
        require(i < len(drawings), f"Unknown vector {doc}/{page}/{vid}")
        d = drawings[i]
        r = d["rect"]*pg.rotation_matrix
        key = (doc,page,vid)
        counts[key] += 1
        item = dict(doc=doc,page=page,id=vid,instance=counts[key],pdf_sha256=cfg.files[doc]["sha256"],
                    seqno=d["seqno"],order=spec.get("order",d["seqno"]),source_box=list(r))
        overlaps = []
        for m in cfg.masks:
            if m.get("doc","main") != doc or m["page"] != page:
                continue
            mask = fitz.Rect(m["box"])*pg.rotation_matrix
            stroke = (d.get("width") or 0)/2
            hit = (r + (-stroke,-stroke,stroke,stroke)) & mask
            if not hit.is_empty:
                overlaps.append(dict(reason=m["reason"],intersection=list(hit)))
        if overlaps:
            require("vectors" not in layout, f"Selected vector intersects mask: {key}")
            excluded.append(item | dict(overlaps=overlaps))
            continue
        scale = height/pg.rect.height
        extra = width - pg.rect.width*scale
        anchor = spec.get("anchor","center")
        ref = f"{row['slide']}:{vid}"
        closed = (d.get("closePath") or d["fill"] is not None or
                  (d["items"] and (d["items"][0][0]=="re" or d["items"][0][1]==d["items"][-1][-1])))
        lock = ref in cfg.aspect["lock"]
        require(not lock or (closed and min(r.width,r.height)>0), "Invalid lock")
        lock = lock or (closed and eligible(r,pg.rect.width,cfg.aspect | {
            "min_short_pt":cfg.aspect["min_short_pt"]/scale}))
        band = anchor == "band" or ref in cfg.aspect["stretch"]
        require(not band or (not lock and r.width>r.height and r.width*scale+extra>0
                             and not (min(r.width,r.height)>0 and ellipse(d["items"],d["rect"]))),
                "Only unlocked strips may stretch")
        dx = 0 if band or anchor=="left" else extra if anchor=="right" else extra/2
        target = spec.get("box",[r.x0*scale+dx,r.y0*scale,r.x1*scale+dx+(extra if band else 0),r.y1*scale])
        if lock and "box" in spec:
            require(abs((target[2]-target[0])/(target[3]-target[1])*r.height/r.width-1)
                    <= cfg.aspect["tolerance"]+1e-9, "Locked ratio cannot stretch")
        item.update(anchor=anchor, target_box=target, scale=scale, policy="lock" if lock else
                    "stretch" if band else "free", clipped=target[0]<-.001 or target[2]>width+.001
                    or target[1]<-.001 or target[3]>height+.001)
        jobs.append((item,d,spec))
    return sorted(jobs,key=lambda job:job[0]["order"])


def transformed(items, rot, bound, extend):
    def move(point):
        pt = point*rot
        if pt.x > (bound.x0+bound.x1)/2:
            pt.x += extend
        return pt
    for op,*pts in items:
        if op == "re":
            r = pts[0]
            pts = [r.tl,r.tr,r.br,r.bl,r.tl] if pts[-1]!=-1 else [r.tl,r.bl,r.br,r.tr,r.tl]
        elif op == "qu":
            q = pts[0]
            pts = [q.ul,q.ur,q.lr,q.ll,q.ul]
        if op in ("qu","re"):
            for p,q in zip(pts,pts[1:]):
                yield ("l",move(p),move(q))
        else:
            yield (op,*map(move,pts))


def draw(slide, item, d, spec, cfg):
    page = cfg.page(item["doc"],item["page"])
    x,y,r,b = item["target_box"]
    items = d["items"]
    simple = len(items)==1 and items[0][0]=="re"
    oval = min(d["rect"].width,d["rect"].height)>0 and ellipse(items,d["rect"])
    z = slide.shapes.add_shape(MSO_SHAPE.OVAL if oval else MSO_SHAPE.RECTANGLE,
                               Pt(x),Pt(y),max(1,Pt(r-x)),max(1,Pt(b-y)))
    z.name = f"{item['doc']} p{item['page']} {item['id']} #{item['instance']}"
    for style in z._element.xpath("p:style"):
        z._element.remove(style)
    if not (simple or oval):
        bound = fitz.Rect(item["source_box"])
        extend = (r-x)/item["scale"]-bound.width if item["policy"]=="stretch" else 0
        paths = list(transformed(items,page.rotation_matrix,bound,extend))
        bound.x1 += extend
        curve(z,paths,bound,d["closePath"] or d["fill"] is not None)
    if "stops" in spec or "gradient" in spec:
        if "gradient" in spec:
            gradient(z,spec["gradient"]["rgb"],spec["gradient"]["angle"])
        else:
            gradient(z,[color(cfg.profile.theme[k]) for k in cfg.colors["stops"][spec["stops"]]])
        if d["fill_opacity"] is not None and d["fill_opacity"] < 1:
            for el in z._element.xpath("p:spPr/a:gradFill/a:gsLst/a:gs/a:srgbClr"):
                node(el,"alpha",val=round(d["fill_opacity"]*100000))
    else:
        paint(z.fill,spec.get("fill",pdfcolor(d["fill"])),d["fill_opacity"])
    z.line.fill.background()
    if d["color"] is not None:
        z.line.width = Pt((d["width"] or 0)*item["scale"])
        paint(z.line.fill,pdfcolor(d["color"]),d["stroke_opacity"])
        if "dash" in spec:
            node(z._element.spPr.ln,"prstDash",val=spec["dash"])
    item.update(shape_id=z.shape_id,name=z.name)
    if "dash" not in spec and (d.get("dashes") or "").replace(" ","") not in ("","[]0"):
        item["approximation"] = "solid stroke for PDF dash pattern"
    return z


def layout_text(tf, text, style, family):
    tf.clear()
    tf.word_wrap = not style.get("vertical")
    if style.get("vertical"):
        tf._txBody.bodyPr.set("vert","vert")
    for i,line in enumerate(text.split("\n")):
        p = tf.add_paragraph() if i else tf.paragraphs[0]
        p.alignment = {"left":PP_ALIGN.LEFT,"right":PP_ALIGN.RIGHT,
                       "center":PP_ALIGN.CENTER}[style.get("align","center")]
        p.space_before = p.space_after = Pt(0)
        p.line_spacing = Pt(style["leading_pt"])
        run = p.add_run()
        run.text = line
        if family:
            run.font.name = family
            for tag in ("ea","cs"):
                node(run._r.get_or_add_rPr(),tag,typeface=family)
        run.font.size,run.font.bold = Pt(style["pt"]),style["bold"]
        run.font.color.rgb = RGBColor.from_string(style["color"])


def layout_table(slide, spec, bounds, resolve, cfg, original):
    x,y,w,h = bounds
    weights, heights = spec["columns"],spec["row_heights"]
    if "id" in spec:
        z = original[spec["id"]]
        require(z.has_table, "Expected prepared table")
        z.left,z.top = x,y
    else:
        z = slide.shapes.add_table(len(heights),len(weights),x,y,w,h)
    t = z.table
    require(len(t.columns)==len(weights) and len(t.rows)==len(heights), "Prepared table dimensions differ")
    for col,weight in zip(t.columns,weights):
        col.width = round(w*weight/sum(weights))
    for i,row in enumerate(t.rows):
        row.height = Pt(heights[i])
        for j,c in enumerate(row.cells):
            index = spec["styles"][i][j]
            require((index is None)==c.is_spanned, "Prepared cell merge differs")
            if index is None:
                continue
            style = cfg.cell_styles[index]
            paint(c.fill,style["fill"])
            props = c._tc.get_or_add_tcPr()
            for k,side in enumerate(("lnL","lnR","lnT","lnB")):
                old = props.find(qn("a:"+side))
                if old is not None:
                    props.remove(old)
                width,rgb,dotted = style["edges"][k//2]
                rule = ET.Element(qn("a:"+side),w=str(Pt(width)))
                props.insert(0,rule)
                node(node(rule,"solidFill"),"srgbClr",val=rgb)
                if dotted:
                    node(rule,"prstDash",val="sysDot")
            c.margin_left = c.margin_right = Pt(style["margin"][0])
            c.margin_top = c.margin_bottom = Pt(style["margin"][1])
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            text = resolve(spec["values"][i][j]) if "values" in spec else c.text
            layout_text(c.text_frame,text,style,cfg.text_font)
    return z


def layout_element(slide, spec, roles, resolve, cfg, original):
    x,y,r,b = spec["box"]
    bounds = tuple(map(Pt,(x,y,r-x,b-y)))
    kind = spec["kind"]
    if kind == "table":
        return layout_table(slide,spec,bounds,resolve,cfg,original)
    if kind == "text":
        z = slide.shapes.add_textbox(*bounds)
        tf = z.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.auto_size = MSO_AUTO_SIZE.NONE
        role = roles[spec["role"]]
        style = dict(pt=role["pt"],bold=role["bold"],leading_pt=role["leading"]) | spec
        layout_text(tf,resolve(spec["value"]),style,cfg.text_font)
        return z
    z = slide.shapes.add_shape(MSO_SHAPE.OVAL if kind=="oval" else MSO_SHAPE.RECTANGLE,*bounds)
    z.line.fill.background()
    paint(z.fill,spec["fill"])
    if "polygon" in spec:
        pts = spec["polygon"]
        curve(z,[("l",a,b) for a,b in zip(pts,pts[1:]+pts[:1])],fitz.Rect(0,0,1,1),True)
    if "gradient" in spec:
        gradient(z,spec["gradient"]["rgb"],spec["gradient"]["angle"])
    return z


def take_text(slide, ids):
    shapes = {z.shape_id:z for z in slide.shapes if z.has_text_frame}
    require(set(ids)<=shapes.keys(), "Missing prepared text")
    values = {}
    for sid in ids:
        z = shapes[sid]
        values[sid] = z.text.replace("\v","\n")
        z._element.getparent().remove(z._element)
    def resolve(v):
        if isinstance(v,str):
            return v
        text = values[v["id"]]
        if "span" not in v:
            return text
        a,b = v["span"]
        require(b<=len(text), "Source text range outside content")
        return text[a:b]
    return resolve


def extract(cfg, out, manifest, hooks):
    outputs((out,".pptx"),(manifest,".json"))
    prs = cfg.prs
    prs.slide_width,prs.slide_height = cfg.profile.target
    if cfg.content == "blank":
        hooks[2](prs)
        blank = cfg.profile.blank_layout
        layout = (next(l for l in prs.slide_layouts if l.name==blank) if blank else
                  min(prs.slide_layouts,key=lambda l:len(l.placeholders)))
        for _ in cfg.pages:
            slide = prs.slides.add_slide(layout)
            for z in list(slide.shapes):
                z._element.getparent().remove(z._element)
    roles = {key:measure(cfg,role) for key,role in cfg.roles.items()}
    records, errors, refs = [], [], set()
    for row in cfg.pages:
        n = row["slide"]
        slide = prs.slides[n-1]
        excluded = []
        jobs = plan(cfg,row,excluded)
        layout = cfg.layouts.get(row["layout"],{})
        replaced = layout.get("replace_text",[])
        resolve = take_text(slide,replaced) if replaced else lambda v:v
        removed = objects(slide,layout,roles,bool(jobs))
        samples = [outline(cfg.page(row["doc"],row["use"]),s) for s in layout.get("samples",[])]
        original = list(slide.shapes)
        record = row | dict(vectors=[], excluded=excluded, removed=removed, samples=samples)
        layers = []
        for item,d,spec in jobs:
            refs.add(f"{n}:{item['id']}")
            record["vectors"].append(item)
            if not d["items"] or any(op[0] not in {"l","c","re","qu"} for op in d["items"]):
                item["missing"] = "empty or unsupported path"
                errors.append([n,item["id"],item["missing"]])
                continue
            z = draw(slide,item,d,spec,cfg)
            layers.append((item["order"],z))
        if layout.get("elements"):
            record.update(replaced_text=replaced,elements=[])
            existing = {z.shape_id:z for z in original}
            for spec in layout["elements"]:
                z = layout_element(slide,spec,roles,resolve,cfg,existing)
                layers.append((spec["order"],z))
                record["elements"].append(dict(kind=spec["kind"],order=spec["order"],shape_id=z.shape_id))
                existing.pop(z.shape_id,None)
            original = list(existing.values())
            for _,z in sorted(layers,key=lambda pair:pair[0]):
                z._element.getparent().append(z._element)
        for z in original:
            z._element.getparent().append(z._element)
        if row["use"] and not jobs and not original:
            errors.append([n,"No drawable content"])
        records.append(record)
    require(set(cfg.aspect["lock"]+cfg.aspect["stretch"]) <= refs, "Unresolved aspect reference")
    colors = {}
    saved, residues = save_new(prs,out,hooks,lambda stage:recolor(stage,cfg,colors))
    errors.extend(residues)
    for record in records:
        n = record["slide"]
        ids = indexed(saved.slides[n-1])
        for v in record["vectors"]:
            if "missing" in v:
                continue
            sid = v["shape_id"]
            if sid not in ids or ids[sid][0].name != v["name"] or not near(ids[sid][1],v["target_box"],.001):
                errors.append([n,v["id"],"Saved geometry or ID differs"])
            else:
                v["actual_box"] = ids[sid][1]
    write(manifest,dict(identity=cfg.identity, deck_sha256=sha(out), pages=records, roles=roles,
                        colors=colors, errors=errors, passed=not errors,
                        limitations=["PDF clipping and blend modes are not reconstructed",
                                     "Image and text layers require prepared objects or explicit exclusions"]))
    print(f"slides={len(records)} vectors={sum(len(r['vectors']) for r in records)} errors={len(errors)}")
    return int(bool(errors))
