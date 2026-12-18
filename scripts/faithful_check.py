"""Independent comparisons. Only score and type require a rendered deck."""
import difflib
import itertools
import math
import os
from pathlib import Path
import platform
import re
import shutil
import subprocess
import sys
import tempfile

import fitz
import numpy as np
import pptx

from faithful_aspect import aspect, greedy, matched, pdf_shapes, slide_shapes
from faithful_metric_v1 import (H, W, box, flatten, frames, geometry, lab, matrix, mean,
                                near, region, score, score_masked, spans)
from faithful_profile import AXES, scratch, digest, ensure_new, load, local, require, sha, write

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def shape(page,objects,overlap_only=False):
    src,dst = pdf_shapes(page,True),slide_shapes(objects)
    pairs = matched(src,dst,page)
    wrong, comparable = [],0
    all_wrong, all_pairs = [],0
    for (a,b),(c,d) in itertools.combinations(pairs,2):
        if a['z']==c['z']:
            continue
        inverted = (a['z']-c['z'])*(b['z']-d['z'])<0
        ids = [a['id'],c['id'],b['id'],d['id']]
        all_pairs += 1
        if inverted:
            all_wrong.append(ids)
        # Non-intersecting objects cannot obscure one another. Keep both rates.
        if (fitz.Rect(a['b']).intersects(fitz.Rect(c['b'])) or
                fitz.Rect(b['b']).intersects(fitz.Rect(d['b']))):
            comparable += 1
            if inverted:
                wrong.append(ids)
    effects = {}
    for k in ('transparent','shadow'):
        required = [a['id'] for a in src if a[k]]
        present = [a['id'] for a,b in pairs if a[k] and b[k]]
        missing = [i for i in required if i not in present]
        extra = [b['id'] for a,b in pairs if b[k] and not a[k]]
        unpaired = [b['id'] for b in dst if b[k] and not any(b is y for _,y in pairs)]
        effects[k] = dict(required=required,present=present,missing=missing,
                          extra=extra,extra_count=len(extra),unmatched_pptx=unpaired)
    visible_rate = 1-len(wrong)/comparable if comparable else None
    full_rate = 1-len(all_wrong)/all_pairs if all_pairs else None
    rate = visible_rate if overlap_only else full_rate
    return dict(order_rate=rate,order_pairs=comparable if overlap_only else all_pairs,
                all_order_rate=full_rate,overlap_order_rate=visible_rate,overlap_pairs=comparable,
                inversions=wrong if overlap_only else all_wrong,effects=effects,
                pdf_candidates=len(src),pptx_candidates=len(dst),eligible=len(src),matched=len(pairs),
                pairs=[dict(source=a['id'],shape=b['id'],name=b['name'],pdf_z=a['z'],
                            pptx_z=b['z'],opacity=a['opacity']) for a,b in pairs],
                passed=rate==1 and not any(v['missing'] or v['extra'] or v['unmatched_pptx']
                                            for v in effects.values()))


def normalize(s):
    return re.sub(r'\W+', '', s).casefold()


def stroke(page,sp):
    # Short black/white or coloured ink runs, normalised by the font em.
    if len(normalize(sp['text'])) < 2 or sp['size']<4:
        return None
    scale = min(6,80/sp['size'])
    pix = page.get_pixmap(clip=fitz.Rect(sp['bbox'])*page.rotation_matrix,
                          matrix=fitz.Matrix(scale,scale),alpha=False,colorspace=fitz.csRGB)
    if pix.width*pix.height<32:
        return None
    rgb = np.frombuffer(pix.samples,np.uint8).reshape(pix.height,pix.width,3)
    c = sp['color']
    ink = np.max(np.abs(rgb.astype(float)-[(c>>16)&255,(c>>8)&255,c&255]),axis=2)<58
    if ink.mean()>.65:
        return None
    runs = []
    for im in (ink,ink.T):
        padded = np.pad(im, ((0,0),(1,1))).ravel().astype(np.int8)
        diff = np.diff(padded)
        widths = (np.flatnonzero(diff==-1)-np.flatnonzero(diff==1))/(scale*sp['size'])
        runs.extend(widths[(widths>=.024)&(widths<=.22)])
    return float(np.median(runs)) if len(runs)>15 else None


def run_list(objects):
    items = []
    for tf,b in frames(objects):
        pars = tf.paragraphs
        for i,par in enumerate(pars):
            total = max(1,len(par.text))
            x,y,w,h = b[0],b[1],b[2]-b[0],(b[3]-b[1])/len(pars)
            for run in par.runs:
                dx = w*len(run.text)/total
                if run.text.strip():
                    size = run.font.size or par.font.size
                    bold = run.font.bold if run.font.bold is not None else par.font.bold
                    items.append(dict(text=run.text,b=(x,y+i*h,x+dx,y+(i+1)*h),
                                      size=size.pt if size else None,bold=bold))
                x += dx
    return items


def text_pairs(src,dst,margin):
    choices = []
    for i,a in enumerate(src):
        x,y,w,h = geometry(a['b'])
        left = normalize(a['text'])
        for j,b in enumerate(dst):
            xx,yy,ww,hh = geometry(b['b'])
            if abs(xx-x)>max(30,(ww+w)/2)+margin or abs(yy-y)>max(22,(hh+h)*.7):
                continue
            right = normalize(b['text'])
            sim = difflib.SequenceMatcher(None,left,right,autojunk=False).ratio() if left and right else 0
            cost = math.hypot((x-xx)/max(25,margin,(w+ww)/2),(y-yy)/max(16,h,hh))
            choices.append((cost-.9*sim,i,j))
    return greedy(choices)

def bold_flag(sp, markers):
    return bool(sp["flags"] & 16 or any(k.casefold() in sp["font"].casefold() for k in markers))


def typography(page,out,objects,t,markers):
    def groups(pg):
        return [dict(text=s['text'],b=b,sp=s) for s,b in spans(pg)]
    src,rendered,runs = groups(page),groups(out),run_list(objects)
    mapped = {j:rendered[i]['sp'] for i,j in text_pairs(rendered,runs,0)}
    result = []
    for i,j in text_pairs(src,runs,max(0,matrix(page).e)):
        a,b = src[i],runs[j]
        sp,actual = a['sp'],mapped.get(j)
        size = sp['size']*matrix(page).a
        pts = b['size'] or (actual['size']*matrix(out).a if actual else None)
        declared = b['bold']
        if declared is None and actual:
            declared = bold_flag(actual,markers)
        sw,tw = stroke(page,sp),stroke(out,actual) if actual else None
        bold = bold_flag(sp,markers) or (sw is not None and sw>=.085)
        same = declared==bold
        err = pts-max(size,t["type_floor_pt"]) if pts is not None else None
        result.append(dict(source_index=i,run_index=j,source_text=a['text'],text=b['text'],
                           source_box=a['b'],box=b['b'],pdf_font=sp['font'],pdf_flags=sp['flags'],
                           source_pt=size,actual_pt=pts,floor_applied=size<t["type_floor_pt"],delta_pt=err,
                           source_stroke_em=sw,actual_stroke_em=tw,source_bold=bold,
                           actual_bold=declared,bold_match=same,
                           passed=err is not None and abs(err)<=t["type_error_pt"] and same))
    return dict(pdf_spans=len(src),runs=len(runs),eligible=len(src),matched=len(result),pairs=result,
                failed=sum(not r['passed'] for r in result),
                passed=bool(result) and all(r['passed'] for r in result))


def stops(s):
    gs = s._element.xpath('p:spPr/a:gradFill/a:gsLst/a:gs')
    if not gs:
        gs = s._element.xpath('p:spPr/a:solidFill')
    result = []
    for node in gs:
        c = node[0]
        require(c.tag.endswith('}srgbClr') and not len(c), f'Unsupported color transform {s.name}')
        color = c.get('val').upper()
        result.append(dict(pos=int(node.get('pos','0')),rgb=color,
                           lightness=float(lab(list(bytes.fromhex(color)))[0])))
    return sorted(result,key=lambda x:x['pos'])


def ordering(points):
    return [int(np.sign(a['lightness']-b['lightness'])) for a,b in itertools.combinations(points,2)]


def type_stats(rows):
    # Pool pairs, not slide means. Unknown sizes are not zero-point errors.
    pairs = [p for r in rows for p in r['pairs']]
    errors = [abs(p['delta_pt']) for p in pairs if p['delta_pt'] is not None]
    return dict(mean_abs_delta_pt=mean(errors),size_pairs=len(errors),
                bold_mismatch_rate=mean(not p['bold_match'] for p in pairs))


def summarize(cmd,rows):
    summary = dict(slides=len(rows),failed=sum(not r['passed'] for r in rows))
    if cmd in ('aspect','shape','type'):
        eligible = sum(r['eligible'] for r in rows)
        count = sum(r['matched'] for r in rows)
        summary.update(eligible=eligible,matched=count,match_rate=count/eligible if eligible else None,
                       low_coverage_slides=sum(bool(r['warnings']) for r in rows))
    if cmd=='score':
        summary.update(mean_score=mean(r['score'] for r in rows),
                       masked_count=sum(r['masked'] is not None for r in rows),
                       aux_count=sum(r['text_only_aux'] is not None for r in rows),
                       masked_mean=mean(r['masked']['score'] for r in rows if r['masked']))
        for name in ('ssim','edge_iou','delta_e00'):
            summary['mean_'+name] = mean((r['masked'] or r['text_only_aux'] or {}).get(name) for r in rows)
    elif cmd=='shape':
        summary.update(mean_order=mean(r['order_rate'] for r in rows),
                       inversions=sum(len(r['inversions']) for r in rows))
    elif cmd=='aspect':
        summary.update(outside=sum(len(r['outside']) for r in rows))
    elif cmd=='type':
        summary.update(failed_pairs=sum(r['failed'] for r in rows),**type_stats(rows))
    return summary


def judge(r, ref, check_colors=False):
    before = ref['score']
    r['baseline_score'] = before
    comparable = r['basis']==ref['basis'] and before is not None and r['score'] is not None
    delta = r['score']-before if comparable else None
    r.update(delta=delta,below_baseline=delta<0 if comparable else None,
             at_or_below=delta<=0 if comparable else None,
             source_changed=(r['source'],r['source_pdf'])!=(ref['source'],ref['source_pdf']))
    r['passed'] = comparable and delta>=0
    if check_colors:
        base = {v['image']:v for v in ref['raster_colors']}
        now = {v['image']:v for v in r['raster_colors']}
        r['color_regressions'] = [i for i,v in base.items()
                                  if i not in now or now[i]['delta_e00']>v['delta_e00']+1e-6]
        r['passed'] = r['passed'] and not r['color_regressions']


def rc(result):
    return 0 if result['passed'] else 1


def gradients(base, result):
    rows = []
    for n,(left,right) in enumerate(zip(base.slides,result.slides),1):
        targets = {s.shape_id:(s,b) for s,b in flatten(right.shapes)}
        for s,b in flatten(left.shapes):
            if not s._element.xpath("p:spPr/a:gradFill"):
                continue
            points = stops(s)
            require(points, "Empty source gradient")
            match = targets.get(s.shape_id)
            missing = not match or not near(b,match[1],.05)
            current = [] if missing else stops(match[0])
            rows.append(dict(slide=n, id=s.shape_id, before=points, after=current, missing_shape=missing,
                             collapsed=len({p["rgb"] for p in points})>1 and len({p["rgb"] for p in current})==1,
                             order_mismatch=ordering(points)!=ordering(current),
                             positions_changed=[p["pos"] for p in points]!=[p["pos"] for p in current]))
    return rows


def render_file(deck, folder):
    exe = (shutil.which("soffice.com") or shutil.which("soffice") or
           "C:/Program Files/LibreOffice/program/soffice.exe")
    # Deep output paths can exceed the renderer's profile path limit on Windows.
    with scratch(Path(tempfile.gettempdir())) as tmp:
        work = Path(tmp)
        src = work/"input.pptx"
        shutil.copyfile(deck, src)
        cmd = [exe, "-env:UserInstallation="+work.as_uri(), "--headless",
               "--nologo", "--norestore", "--convert-to", "pdf", "--outdir", str(work), str(src)]
        # Keep renderer side files (including dep-*.d) inside this job's scratch directory.
        env = dict(os.environ, TMP=str(work), TEMP=str(work), TMPDIR=str(work))
        p = subprocess.run(cmd, timeout=180, env=env,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        pdf = src.with_suffix(".pdf")
        require(p.returncode == 0 and pdf.is_file(),
                f"LibreOffice rc={p.returncode}")
        path = folder/"render.pdf"
        with path.open("xb") as stream:
            stream.write(pdf.read_bytes())
    return path


def renderer(cfg, args, stack, deck_sha):
    path = args.render or render_file(args.deck,args.out)
    ref = dict(deck_sha256=deck_sha, pdf_sha256=sha(path), pages=cfg.count)
    if args.render:
        require(load(path.with_suffix(".render.json")) == ref, "Render provenance mismatch")
    doc = stack.enter_context(fitz.open(path))
    require(len(doc)==cfg.count and all(abs(p.rect.width-W)<.1 and abs(p.rect.height-H)<.1
                                       for p in doc), "Render page count or size mismatch")
    if not args.render:
        write(path.with_suffix(".render.json"),ref)
    return doc, dict(**ref, path=str(path), reused=bool(args.render), producer=doc.metadata.get("producer"))


def pairkey(row):
    return (row["design"],row["kind"],row["now"])


def references(cfg, axes, directory):
    refs, sources = {}, {}
    for axis in axes:
        path = cfg.baselines.get(axis)
        if directory:
            requested = local(directory/(axis+".json"))
            require(not path or path == requested, "Conflicting baseline paths")
            path = requested
        if not path:
            continue
        data = load(path)
        require(data["command"]==axis and data["metric"]==cfg.metric, "Baseline axis or metric differs")
        require(data.get("mask_sha256",digest([]))==digest(cfg.both), "Baseline mask differs")
        rows = {pairkey(r):r for r in data["slides"]}
        expected = {(cfg.id,cfg.kind,r["slide"]) for r in cfg.checked}
        require(len(rows)==len(data["slides"]) and rows.keys()==expected, "Baseline keys differ")
        for row in cfg.checked:
            ref = rows[(cfg.id,cfg.kind,row["slide"])]
            doc = cfg.files[row["doc"]]
            proof = ref.get("source_sha256")
            if not proof:
                alias = local(ref["source_pdf"])
                proof = sha(alias)
            require(ref["source"]==row["page"] and proof==doc["sha256"], "Baseline PDF or page differs")
        refs[axis] = rows
        sources[axis] = dict(path=str(path),sha256=sha(path))
    t = cfg.thresholds
    if "score" in axes:
        if "score" in refs:
            if "score_mode" not in cfg.f.get("thresholds",{}):
                t["score_mode"] = "per_slide"
            require(t["score_mode"]!="available", "Explicit available conflicts with baseline")
        else:
            require(t["score_mode"]=="available" and not t["check_raster_colors"], "Score baseline required")
    return refs, sources


def assess_pairs(axis, r, ref, t):
    r["match_rate"] = r["matched"]/r["eligible"] if r["eligible"] else None
    r["warnings"] = ["low coverage"] if (r["match_rate"] or 0) < t["coverage_warn"] else []
    reasons = []
    if not r["matched"]:
        reasons.append("no matched pairs")
    if axis == "type":
        r.update(type_stats([r]))
        if r["failed"]:
            reasons.append("font size or weight")
    elif axis == "shape":
        count = sum(len(effect[k]) for effect in r["effects"].values()
                    for k in ("missing","extra","unmatched_pptx"))
        r["effect_errors"] = count
        if r["order_rate"] is None:
            reasons.append("no comparable order pairs")
        elif r["order_rate"] < t["order_min"]:
            reasons.append("order")
        if count > t["effect_errors_max"]:
            reasons.append("effects")
    elif r["outside"]:
        reasons.append("ratio")
    r["absolute_passed"] = not reasons
    regressions = []
    if ref is not None:
        r["baseline_matched"] = ref["matched"]
        if r["matched"] < ref["matched"]*t["min_matched_fraction"]:
            regressions.append("matched")
        if axis == "aspect":
            r["baseline_outside"] = len(ref["outside"])
            if len(r["outside"]) > len(ref["outside"]):
                regressions.append("outside")
        elif axis == "type":
            before = ref if "mean_abs_delta_pt" in ref else type_stats([ref])
            for key,limit in [("mean_abs_delta_pt",t["type_mean_increase_pt"]),
                              ("bold_mismatch_rate",t["bold_rate_increase"])]:
                old = r["baseline_"+key] = before[key]
                if old is not None and (r[key] is None or r[key] > old+limit):
                    regressions.append(key)
        elif reasons:
            regressions.append("shape")
    r.update(reasons=reasons, regressions=regressions, passed=not reasons and not regressions)


def assess_score(r, ref, t):
    reasons = []
    value = r["score"]
    if value is None:
        reasons.append("no score support")
    elif t["score_min"] is not None and value < t["score_min"]:
        reasons.append("below score_min")
    if ref is not None:
        require(ref["score"] is not None and ref["basis"]==r["basis"], "Incompatible baseline basis")
        judge(r, ref, t["check_raster_colors"])
        r["per_slide_passed"] = r["passed"]
        if t["score_mode"] == "per_slide" and r["below_baseline"]:
            reasons.append("below baseline")
        if r.get("color_regressions"):
            reasons.append("raster colors")
    r.update(reasons=reasons, passed=not reasons)


def one(axis, cfg, row, page, obj, out, ref):
    n = row["slide"]
    t = cfg.thresholds
    doc = cfg.files[row["doc"]]
    r = dict(design=cfg.id,kind=cfg.kind,now=n,source=row["page"],label=row["label"],
             doc=row["doc"],source_pdf=doc["path"],source_sha256=doc["sha256"])
    if axis == "score":
        masks = [box(page,m["box"]) for m in cfg.both
                 if (m.get("doc","main"),m["page"])==(row["doc"],row["page"])]
        r.update(score_masked(page,out,obj,masks) if masks else score(page,out,obj))
        assess_score(r,ref,t)
    else:
        if axis == "aspect":
            r.update(aspect(page,obj,cfg.aspect,n))
        elif axis == "shape":
            r.update(shape(page,obj,t["shape_order"]=="overlap"))
        else:
            r.update(typography(page,out,obj,t,cfg.markers))
        assess_pairs(axis,r,ref,t)
    return r


def evaluate(cfg, args, stack):
    axes = args.axes.split(",")
    require(len(axes)==len(set(axes)) and set(axes) <= set(AXES), "Invalid axes")
    needs_render = bool({"score","type"}.intersection(axes))
    require(needs_render or not args.render, "Render not used for requested axes")
    prs = cfg.deck(args.deck)
    require(abs(prs.slide_width/12700-W)<.1 and abs(prs.slide_height/12700-H)<.1,
            "Comparison requires a 960 x 540 pt deck")
    refs, baselines = references(cfg,axes,args.baseline)
    ensure_new(args.out)
    args.out.mkdir(parents=True)
    deck_sha = sha(args.deck)
    rendered, receipt = renderer(cfg,args,stack,deck_sha) if needs_render else (None,None)
    common = dict(identity=cfg.identity,metric=cfg.metric,mask_sha256=digest(cfg.both),deck_sha256=deck_sha)
    result = dict(**common, deck=str(args.deck), axes=axes, files={}, render=receipt, baselines=baselines,
                  masks=cfg.masks, thresholds=cfg.thresholds, aspect=cfg.aspect, bold_markers=cfg.markers,
                  scope=cfg.checked, environment=dict(python=platform.python_version(),numpy=np.__version__,
                  pymupdf=fitz.VersionBind,mupdf=fitz.VersionFitz,pptx=pptx.__version__,cpu=platform.machine()))
    rows = {axis:[] for axis in axes}
    for row in cfg.checked:
        n = row["slide"]
        page = cfg.page(row["doc"],row["page"])
        obj = list(flatten(prs.slides[n-1].shapes))
        out = rendered[n-1] if rendered is not None else None
        for axis in axes:
            ref = refs.get(axis,{}).get((cfg.id,cfg.kind,n))
            rows[axis].append(one(axis,cfg,row,page,obj,out,ref))
    require(sha(args.deck)==deck_sha, "Deck changed during evaluation")
    for axis, slides in rows.items():
        summary = summarize(axis,slides)
        reasons = []
        if axis == "score" and axis in refs:
            before = mean(r["baseline_score"] for r in slides)
            summary.update(baseline_mean=before, declined=[r["now"] for r in slides if r["below_baseline"]])
            if cfg.thresholds["score_mode"]=="mean_drop":
                floor = before-cfg.thresholds["mean_drop"]
                summary["mean_floor"] = floor
                if any(r["score"] is None for r in slides) or summary["mean_score"] < floor:
                    reasons.append("mean_drop")
        if axis == "shape" and any(cfg.colors.values()) and cfg.content=="prepared":
            summary["gradients"] = gradients(cfg.prs,prs)
        passed = not summary["failed"] and not reasons
        path = args.out/(axis+".json")
        write(path,dict(**common,command=axis,summary=summary,slides=slides,passed=passed,reasons=reasons))
        result["files"][axis] = dict(file=path.name,sha256=sha(path),passed=passed)
        print(f"{axis}: slides={len(slides)} failed={summary['failed']} passed={passed}")
    result["passed"] = all(entry["passed"] for entry in result["files"].values())
    result["rc"] = rc(result)
    write(args.out/"result.json",result)
    return result["rc"]
