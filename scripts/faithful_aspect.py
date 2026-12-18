"""Shared shape matching and manifest-based, centre-preserving ratio repair."""
import math
import sys

import fitz

from faithful_metric_v1 import box, flatten, geometry, matrix, near
from faithful_profile import load, outputs, require, save_new, sha, write

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def pdf_shapes(page, images=False):
    found = []
    for i,d in enumerate(page.get_drawings()):
        items = d['items']
        if not items:
            continue
        kind = 'path'
        if len(items)==1 and items[0][0]=='re':
            kind = 'rect'
        elif len(items)==4 and all(a[0]=='c' for a in items):
            kind = 'ellipse'
        elif len(items)==3 and all(a[0]=='l' for a in items):
            kind = 'triangle'
        closed = (d.get('closePath') or d['fill'] is not None or kind == 'rect'
                  or items[0][1] == items[-1][-1])
        b = box(page,d['rect'])
        if not closed or min(geometry(b)[2:]) < .5:
            continue
        alpha = [d.get(k+'_opacity') for k in ('fill','stroke')]
        transparent = any(x is not None and x<1 for x in alpha)
        found.append(dict(id=f'V{i+1}',kind=kind,b=b,z=d['seqno'],opacity=alpha,
                          transparent=transparent,shadow=False,fill=d['fill']))
    # PDF shadows lack a standard object tag. Use a displaced, nearly congruent,
    # translucent dark duplicate just below the object as a shadow candidate.
    for i, a in enumerate(found):
        for s in found[max(i-5,0):i]:
            if (s['transparent'] and s['fill'] and max(s['fill']) < .55
                    and near(a['b'],s['b'],9) and not near(a['b'],s['b'],.3)
                    and near(geometry(a['b'])[2:],geometry(s['b'])[2:],1.5)):
                a['shadow'] = True
    if images:
        for i, (op, rect) in enumerate(page.get_bboxlog()):
            if op=='fill-image':
                b = box(page,rect)
                if min(geometry(b)[2:])>=3:
                    found.append(dict(id=f'image@{i}',kind='image',b=b,z=i,
                                      transparent=False,shadow=False,opacity=[None,None]))
    return found


def slide_shapes(objects):
    result = []
    for i,(s,b) in enumerate(objects):
        xml = s._element
        if not xml.xpath('p:spPr') or xml.xpath('p:nvSpPr/p:cNvSpPr[@txBox="1"]'):
            continue
        kind = xml.xpath('p:spPr/a:prstGeom/@prst')
        kind = kind[0] if kind else 'path'
        if kind.endswith('Rect') or kind == 'rect':
            kind = 'rect'
        if kind=='path' and len(xml.xpath('p:spPr/a:custGeom/a:pathLst/a:path/a:lnTo'))==3:
            kind = 'triangle'
        alpha = xml.xpath('p:spPr/*[not(self::a:effectLst or self::a:effectDag)]//a:alpha/@val'
                          ' | p:spPr//a:alphaMod/@val | p:blipFill//a:alphaModFix/@amt')
        shadow = bool(xml.xpath('.//a:outerShdw | .//a:innerShdw | .//a:prstShdw'))
        result.append(dict(id=s.shape_id,name=s.name,kind=kind,b=b,z=i,shadow=shadow,
                           transparent=any(int(v)<100000 for v in alpha)))
    return result


def greedy(candidates):
    used, used2 = set(),set()
    for cost,i,j in sorted(candidates):
        if i not in used and j not in used2:
            used.add(i)
            used2.add(j)
            yield i,j


def matched(src, dst, page):
    # 1:1 nearest centre in the isometric frame, width/height and primitive penalty.
    # Permit horizontal displacement within the extra half-width for narrow originals.
    margin = max(0, matrix(page).e)
    candidates = []
    for i,a in enumerate(src):
        x,y,w,h = geometry(a['b'])
        for j,b in enumerate(dst):
            xx,yy,ww,hh = geometry(b['b'])
            if min(ww,hh)<.5 or abs(yy-y)>max(12,.22*h) or abs(xx-x)>margin+max(14,.20*w):
                continue
            if a['kind']=='image' and not near(a['b'],b['b'],3):
                continue
            if not (.45 < ww/w < 2.25 and .55 < hh/h < 1.82):
                continue
            p = 0 if a['kind']==b['kind'] else (.22 if 'path' in (a['kind'],b['kind']) else .6)
            if a['kind']=='image':
                p = .15
            cost = math.hypot((xx-x)/max(12,margin,w*.3),(yy-y)/max(10,h*.3))
            cost += abs(math.log(ww/w))+abs(math.log(hh/h))+p
            candidates.append((cost,i,j))
    return [(src[i],dst[j]) for i,j in greedy(candidates)]


def eligible(b, width, policy):
    w,h = geometry(b)[2:]
    lo,hi = policy["ratio_range"]
    return (min(w,h) > 0 and policy["min_short_pt"] <= min(w,h) <= policy["max_short_fraction"]*width
            and max(w,h) <= policy["max_long_fraction"]*width and lo <= w/h <= hi)


def aspect(page, objects, policy, n):
    width = page.rect.width * matrix(page).a
    src = [a for a in pdf_shapes(page)
           if eligible(a["b"], width, policy) or f"{n}:{a['id']}" in policy["lock"]]
    pairs = matched(src,slide_shapes(objects),page)
    rows = []
    for a,b in pairs:
        w,h = geometry(a['b'])[2:]
        ww,hh = geometry(b['b'])[2:]
        err = (ww/hh)/(w/h)-1
        rows.append(dict(source=a['id'],shape=b['id'],name=b['name'],kind=a['kind'],
                         source_box=a['b'],box=b['b'],original=w/h,actual=ww/hh,
                         relative_error=err,within_3pct=abs(err)<=.030000001,
                         within_tolerance=abs(err)<=policy["tolerance"]+1e-9))
    bad = [r for r in rows if not r['within_tolerance']]
    return dict(eligible=len(src),matched=len(rows),pairs=rows,outside=bad,
                unmatched=[a['id'] for a in src if not any(a is x for x,_ in pairs)],
                passed=bool(rows) and not bad)


def indexed(slide):
    objects = list(flatten(slide.shapes))
    ids = {s.shape_id:(s,b) for s,b in objects}
    require(len(ids) == len(objects), "Ambiguous shape ID")
    return ids


def relative(b, ratio):
    _,_,w,h = geometry(b)
    require(min(w,h) > 0, "Degenerate ratio target")
    return (w/h)/ratio - 1


def fix(cfg, deck, manifest, out, log, hooks):
    from faithful_extract import plan
    outputs((out,".pptx"), (log,".json"))
    data = load(manifest)
    require(data["identity"] == cfg.identity and data["deck_sha256"] == sha(deck),
            "Manifest inputs or deck hash differ")
    prs = cfg.deck(deck)
    require([r["slide"] for r in data["pages"]] == [r["slide"] for r in cfg.pages],
            "Manifest slide keys differ")
    jobs, missing, errors = [], [], list(data["errors"])
    tol = cfg.aspect["tolerance"] + 1e-9
    for row, record in zip(cfg.pages, data["pages"]):
        n = row["slide"]
        require(all(record[key] == row[key] for key in row), "Manifest page mismatch")
        expected = [item for item, _, _ in plan(cfg, row, [])]
        paths = record["vectors"]
        require(len(paths) == len(expected), "Manifest vector count differs")
        ids = indexed(prs.slides[n-1])
        used = set()
        for item, exp in zip(paths, expected):
            require(all(item[k] == v for k,v in exp.items()), "Manifest vector keys differ")
            sid = item.get("shape_id")
            if sid not in ids:
                missing.append([n,item["id"],sid])
                continue
            obj, before = ids[sid]
            require(sid not in used and obj.name == item["name"] and near(before,item["actual_box"],.001),
                    "Ambiguous or altered shape mapping")
            used.add(sid)
            if item["policy"] != "lock":
                continue
            _,_,w,h = geometry(item["source_box"])
            ratio = w/h
            error = relative(before, ratio)
            changed = abs(error) > tol
            if changed:
                # Group ancestors scale x and y independently. Correct in the local
                # frame by the observed slide-space ratio, leaving path units intact.
                width = max(1,round(obj.width/(1+error)))
                obj.left = round(obj.left + (obj.width-width)/2)
                obj.width = width
            jobs.append((item, dict(slide=n, id=item["id"], shape_id=sid, before=before,
                                     before_error=error, changed=changed, ratio=ratio),
                         obj._element.xpath("p:spPr/a:custGeom | p:spPr/a:ln")))
    saved, residues = save_new(prs,out,hooks)
    errors.extend(residues)
    tables = {r["slide"]:indexed(saved.slides[r["slide"]-1]) for r in cfg.pages}
    from lxml import etree as ET
    def signature(nodes):
        return [ET.tostring(el,method="c14n",exclusive=True) for el in nodes]
    rows = []
    for item, r, original in jobs:
        obj, after = tables[r["slide"]][r["shape_id"]]
        err = relative(after,r["ratio"])
        fixed = near(geometry(after)[:2],geometry(r["before"])[:2],.001)
        unchanged = signature(original) == signature(obj._element.xpath("p:spPr/a:custGeom | p:spPr/a:ln"))
        r.update(after=after, after_error=err, passed=abs(err)<=tol and fixed and unchanged)
        item["actual_box"] = after
        rows.append(r)
    ok = bool(rows) and not (missing or errors) and all(r["passed"] for r in rows)
    result = dict(identity=cfg.identity, input_sha256=sha(deck), manifest_sha256=sha(manifest),
                  deck_sha256=sha(out), pages=data["pages"], targets=rows, unmatched=missing,
                  errors=errors, passed=ok)
    write(log,result)
    print(f"targets={len(rows)} changed={sum(r['changed'] for r in rows)} unmatched={len(missing)} passed={ok}")
    return 0 if ok else 1
