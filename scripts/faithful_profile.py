"""Configuration, evidence and command dispatch for faithful extraction."""
import argparse
import hashlib
import json
import math
import os
from pathlib import Path
import re
import sys
from contextlib import contextmanager
import shutil
from uuid import uuid4
from zipfile import ZipFile

from lxml import etree as ET
from pptx import Presentation

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")

AXES = ("score", "aspect", "shape", "type")
ASPECT = dict(mode="height-center", min_short_pt=1, max_short_fraction=.15,
              max_long_fraction=.48, ratio_range=[1/12, 12], tolerance=.03, lock=[], stretch=[])
THRESHOLDS = dict(score_mode="available", score_min=None, mean_drop=0,
                  check_raster_colors=False, coverage_warn=.05, min_matched_fraction=.8,
                  shape_order="all", order_min=1, effect_errors_max=0, type_floor_pt=12,
                  type_error_pt=1, type_mean_increase_pt=.5, bold_rate_increase=0)


def require(condition, reason):
    if not condition:
        raise ValueError(reason)


def local(path, base=None):
    require(isinstance(path, (str, Path)) and str(path).strip(), "Expected local path")
    p = Path(path)
    require(not str(p).startswith(("\\\\", "//")) and "://" not in str(p), "Local files only")
    p = (base or Path.cwd()) / p
    require(not p.is_symlink() or p.exists(), f"Dangling link: {p}")
    p = p.resolve()
    require(not str(p).startswith(("\\\\", "//")), "Remote path")
    return p


def ensure_new(path):
    if os.path.lexists(path):
        raise FileExistsError(str(path))
    for parent in path.parents:
        if os.path.lexists(parent) and not parent.is_dir():
            raise NotADirectoryError(str(parent))


def outputs(*files):
    seen = set()
    for path, suffix in files:
        if path is None:
            continue
        require(path.suffix.lower() == suffix and path not in seen, f"Invalid output: {path}")
        require(not any(p in path.parents or path in p.parents for p in seen), "Nested output")
        ensure_new(path)
        seen.add(path)


def sha(path):
    with path.open("rb") as f:
        return hashlib.file_digest(f, "sha256").hexdigest()


def digest(data):
    return hashlib.sha256(json.dumps(data, sort_keys=True, allow_nan=False).encode()).hexdigest()


def load(path):
    def unique(pairs):
        result = dict(pairs)
        require(len(result) == len(pairs), "Repeated JSON key")
        return result
    data = json.loads(path.read_text(encoding="utf-8-sig"), object_pairs_hook=unique)
    json.dumps(data, allow_nan=False)
    require(isinstance(data, dict), "Expected JSON object")
    return data


def write(path, data):
    text = json.dumps(data, ensure_ascii=False, indent=2, allow_nan=False) + "\n"
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("x", encoding="utf-8", newline="\n") as f:
        f.write(text)


@contextmanager
def scratch(parent):
    # Inherit the designated output directory's ACL on Windows. Restrictive
    # temporary-directory ACLs can deny a sandboxed child access to its own job.
    work = parent / ("lo" + uuid4().hex[:12])
    work.mkdir(mode=0o777 if os.name == "nt" else 0o700)
    try:
        yield work
    finally:
        shutil.rmtree(work)


def save_new(prs, path, hooks, transform=None):
    reset, residue, _ = hooks
    path.parent.mkdir(parents=True, exist_ok=True)
    with scratch(path.parent) as temp:
        stage = Path(temp) / "deck.pptx"
        prs.save(stage)
        if transform:
            transform(stage)
        reset(stage)
        errors = residue(stage)
        with ZipFile(stage) as package:
            for name in package.namelist():
                if not name.startswith("ppt/") or not name.endswith(".xml"):
                    continue
                root = ET.fromstring(package.read(name))
                refs = {v for elem in root.iter() for k, v in elem.attrib.items()
                        if k.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}") and v}
                if refs:
                    rel = Path(name)
                    links = (rel.parent / "_rels" / (rel.name + ".rels")).as_posix()
                    ids = ({el.get("Id") for el in ET.fromstring(package.read(links))}
                           if links in package.namelist() else set())
                    if refs - ids:
                        errors.append(f"Dangling relationships in {name}: {sorted(refs-ids)}")
        saved = Presentation(stage)
        require(len(saved.slides) == len(prs.slides), "Saved slide count mismatch")
        with path.open("xb") as f:
            f.write(stage.read_bytes())
    return saved, errors


def keys(obj, allowed, required=""):
    require(isinstance(obj, dict), "Expected object")
    unknown = set(obj) - set(allowed.split())
    missing = set(required.split()) - obj.keys()
    require(not unknown and not missing, f"Unknown {sorted(unknown)}, missing {sorted(missing)}")
    return obj


def array(value):
    require(isinstance(value, list), "Expected array")
    return value


def name(value):
    return isinstance(value, str) and bool(value.strip())


def number(value):
    return type(value) in (int, float) and math.isfinite(value)


def positive(value):
    return type(value) is int and value > 0


def coords(v, length):
    require(len(array(v)) == length and all(map(number, v)), f"Invalid coordinates {v}")
    if length == 4:
        require(v[2] > v[0] and v[3] > v[1], f"Invalid box {v}")


def color(v):
    require(name(v) and re.fullmatch("[a-fA-F0-9]{6}", v), f"Invalid RGB {v}")
    return v.upper()


def options(f):
    a = ASPECT | keys(f.get("aspect", {}), " ".join(ASPECT))
    t = THRESHOLDS | keys(f.get("thresholds", {}), " ".join(THRESHOLDS))
    require(a["mode"] == "height-center", "Unknown aspect mode")
    coords(a["ratio_range"], 2)
    lo, hi = a["ratio_range"]
    require(0 < lo <= hi, "Invalid ratio range")
    for key in ("min_short_pt", "tolerance"):
        require(number(a[key]) and a[key] >= 0, key)
    for key in ("lock", "stretch"):
        refs = array(a[key])
        require(all(name(r) and re.fullmatch(r"[1-9]\d*:V[1-9]\d*", r) for r in refs)
                and len(refs) == len(set(refs)), key)
    require(not set(a["lock"]).intersection(a["stretch"]), "Conflicting lock/stretch")
    require(t["score_mode"] in ("available", "per_slide", "mean_drop")
            and t["shape_order"] in ("all", "overlap"), "Invalid threshold mode")
    require(t["score_min"] is None or number(t["score_min"]), "score_min")
    require(type(t["check_raster_colors"]) is bool and type(t["effect_errors_max"]) is int
            and t["effect_errors_max"] >= 0, "Invalid color or effect policy")
    for key in ("coverage_warn", "min_matched_fraction", "order_min", "bold_rate_increase",
                "max_short_fraction", "max_long_fraction"):
        value = (a | t)[key]
        require(number(value) and 0 <= value <= 1, key)
    for key in ("mean_drop", "type_floor_pt", "type_error_pt", "type_mean_increase_pt"):
        require(number(t[key]) and t[key] >= 0, key)
    require(t["type_floor_pt"] > 0, "type_floor_pt")
    return a, t


def palette(f, profile):
    colors = dict(tokens={}, stops={}, curves={}) | keys(f.get("colors", {}), "tokens stops curves")
    tokens, stops, curves = (colors[k] for k in ("tokens", "stops", "curves"))
    def slot(k):
        require(name(k) and k in profile.theme, f"Unknown slot {k}")
        return color(profile.theme[k])
    for key, target in tokens.items():
        color(key)
        slot(target)
    for key, ramp in stops.items():
        require(name(key) and len(array(ramp)) >= 2, "Invalid gradient")
        for k in ramp:
            slot(k)
    for key, curve in curves.items():
        keys(curve, "points neutral", "points")
        pts = array(curve["points"])
        require(re.fullmatch("[1-9][0-9]*", key) and type(curve.get("neutral", False)) is bool
                and len(pts) >= 2, "Invalid curve")
        for p in pts:
            coords(p, 2)
            require(all(0 <= v <= 1 for v in p), "Curve outside [0,1]")
        require(all(x < u and y <= v for (x,y),(u,v) in zip(pts,pts[1:])), "Non-monotone curve")
    return colors


def gradient_spec(g):
    keys(g, "rgb angle", "rgb angle")
    require(number(g["angle"]) and 0 <= g["angle"] < 360 and len(array(g["rgb"])) >= 2,
            "Invalid gradient")
    for rgb in g["rgb"]:
        color(rgb)


def cell_style(style):
    fields = "fill color pt bold leading_pt edges margin"
    keys(style, fields, fields)
    color(style["fill"])
    color(style["color"])
    coords(style["margin"], 2)
    require(min(style["margin"]) >= 0 and type(style["bold"]) is bool and
            all(number(style[k]) and style[k] > 0 for k in ("pt", "leading_pt")), "Invalid cell style")
    require(len(array(style["edges"])) == 2, "Expected vertical and horizontal border styles")
    for width, rgb, dotted in style["edges"]:
        color(rgb)
        require(number(width) and width > 0 and type(dotted) is bool, "Invalid cell border")


def validate_layout(layout, roles, colors, docs, styles, pinned):
    keys(layout, "vectors objects samples elements replace_text")
    for v in array(layout.get("vectors", [])):
        keys(v, "id anchor doc page box fill stops order gradient dash", "id")
        require(re.fullmatch(r"V[1-9]\d*", v["id"]) and v.get("anchor", "center") in
                ("left", "center", "right", "band"), "Invalid vector")
        if "doc" in v:
            require(v["doc"] in docs, "Unknown document")
        if "page" in v:
            require(positive(v["page"]), "Invalid vector page")
        if "box" in v:
            coords(v["box"], 4)
        if "fill" in v:
            color(v["fill"])
        if "stops" in v:
            require(v["stops"] in colors["stops"] and "fill" not in v, "Invalid stops")
        if "gradient" in v:
            require("stops" not in v and "fill" not in v, "Conflicting fills")
            gradient_spec(v["gradient"])
        if "dash" in v:
            require(v["dash"] in ("dot", "dash", "sysDot"), "Invalid stroke pattern")
        require(type(v.get("order", 0)) is int, "Invalid order")
    ids = set()
    for obj in array(layout.get("objects", [])):
        keys(obj, "id box role columns row_heights leading_pt", "id")
        require(positive(obj["id"]) and obj["id"] not in ids, "Invalid or repeated shape ID")
        ids.add(obj["id"])
        if "box" in obj:
            coords(obj["box"], 4)
        if "role" in obj:
            require(obj["role"] in roles, "Unknown role")
        for key in ("columns", "row_heights"):
            if key in obj:
                require(array(obj[key]) and all(number(n) and n > 0 for n in obj[key]), key)
        lead = obj.get("leading_pt", 1)
        require(number(lead) and lead > 0, "leading_pt")
    replace = array(layout.get("replace_text", []))
    require(all(map(positive, replace)) and len(set(replace)) == len(replace)
            and not ids.intersection(replace), "Invalid text replacement IDs")
    if replace:
        require(pinned and layout.get("elements"), "Replacing text requires pinned prepared content")
    def value(v):
        if isinstance(v, str):
            return
        keys(v, "id span", "id")
        require(positive(v["id"]) and v["id"] in replace, "Unknown text reference")
        if "span" in v:
            a, b = array(v["span"])
            require(type(a) is int and positive(b) and 0 <= a < b, "Invalid source text range")
    for e in array(layout.get("elements", [])):
        common = "kind box order "
        kind = e["kind"]
        coords(e["box"], 4)
        require(type(e["order"]) is int, "Invalid element order")
        if kind == "text":
            keys(e, common+"role value color align pt leading_pt bold vertical", "role value color align")
            value(e["value"])
            color(e["color"])
            require(e["align"] in ("left", "right", "center") and e["role"] in roles and
                    all(type(e.get(k, False)) is bool for k in ("bold","vertical")) and
                    all(number(e.get(k,1)) and e.get(k,1)>0 for k in ("pt","leading_pt")), "Text style")
        elif kind == "table":
            keys(e, common+"id values columns row_heights styles", "columns row_heights styles")
            nr, nc = len(array(e["row_heights"])), len(array(e["columns"]))
            require(nr and nc and all(number(x) and x>0 for x in e["row_heights"]+e["columns"])
                    and ("id" in e) != ("values" in e), "Invalid table layout")
            for field in ("styles","values"):
                if field in e:
                    require(len(array(e[field]))==nr and all(len(array(row))==nc for row in e[field]),
                            "Table dimensions differ")
            for row in e["styles"]:
                require(all(i is None or type(i) is int and 0<=i<len(styles) for i in row), "Unknown style")
            if "id" in e:
                require(positive(e["id"]) and e["id"] not in ids, "Repeated table reference")
                ids.add(e["id"])
            else:
                for row in e["values"]:
                    for v in row:
                        value(v)
        else:
            keys(e, common+"fill gradient polygon", "fill")
            require(kind in ("rect","oval"), "Unknown element")
            color(e["fill"])
            if "gradient" in e:
                gradient_spec(e["gradient"])
            if "polygon" in e:
                require(kind=="rect" and len(array(e["polygon"]))>=3, "Invalid polygon")
                for p in e["polygon"]:
                    coords(p,2)
    for sample in array(layout.get("samples", [])):
        keys(sample, "box test", "box test")
        coords(sample["box"], 4)
        require(array(sample["test"]), "No sample conditions")
        for left, right, limit in sample["test"]:
            require(left in ("r", "g", "b") and (right in ("r","g","b") or type(right) is int)
                    and number(limit), "Invalid sample condition")


class Config:
    def __init__(self, path, profile_cls, stack):
        import fitz
        from faithful_metric_v1 import METRIC
        data = load(path)
        keys(data["faithful"], "version id kind pdf pdf_sha256 documents content pages masks aspect "
             "colors roles layouts type metric baseline thresholds text_font cell_styles source_sha256",
             "version pdf pages")
        base = path.parent
        local(data["source"], base)
        local(data["out"], base)
        self.profile = p = profile_cls(path)
        self.f = f = p.d["faithful"]
        require(positive(f["version"]) and f["version"] == 1, "Expected version 1")
        self.id, self.kind = f.get("id", p.name), f.get("kind", "template")
        self.content = f.get("content", "blank")
        require(name(self.id) and self.kind in ("template", "example") and
                self.content in ("blank", "prepared"), "Invalid id, kind or content")
        require(p.src.suffix.lower() == ".pptx" and len(p.target) == 2 and all(map(positive,p.target)),
                "Expected PPTX and target dimensions in EMU")
        self.prs = Presentation(p.src)
        pinned = "source_sha256" in f
        if pinned:
            require(self.content == "prepared" and f["source_sha256"]==sha(p.src), "Prepared input changed")
        self.cell_styles = array(f.get("cell_styles", []))
        for style in self.cell_styles:
            cell_style(style)
        self.text_font = f.get("text_font")
        if self.text_font is not None:
            require(name(self.text_font), "Invalid typeface")
        self.aspect, self.thresholds = options(f)
        self.colors = palette(f, p)
        self.markers = array(keys(f.get("type", {}), "bold_markers").get(
            "bold_markers", ["bold", "black", "heavy"]))
        require(all(map(name, self.markers)), "Invalid bold markers")
        self.baselines = {k:local(v, base) for k,v in keys(f.get("baseline", {})," ".join(AXES)).items()}
        self.docs, self.files = {}, {}
        extra = f.get("documents", {})
        require("main" not in extra, "Cannot redefine main")
        for key, doc in {"main": {k:f[k] for k in ("pdf","pdf_sha256") if k in f}, **extra}.items():
            keys(doc, "pdf pdf_sha256", "pdf")
            require(name(key), "Empty document key")
            file = local(doc["pdf"], base)
            require(file.suffix.lower() == ".pdf", "Expected PDF")
            h = sha(file)
            require(doc.get("pdf_sha256", h).lower() == h, f"PDF hash mismatch: {key}")
            self.files[key] = dict(path=str(file), sha256=h)
            self.docs[key] = stack.enter_context(fitz.open(file))
        self.roles = f.get("roles", {})
        for key, role in self.roles.items():
            keys(role, "doc page at min_pt", "page at")
            self.page(role.get("doc","main"), role["page"])
            coords(role["at"], 2)
            minimum = role.get("min_pt", 12)
            require(name(key) and number(minimum) and minimum > 0, "Invalid role")
        self.layouts = f.get("layouts", {})
        for key, layout in self.layouts.items():
            require(name(key), "Empty layout name")
            validate_layout(layout, self.roles, self.colors, self.docs, self.cell_styles, pinned)
        self.masks = array(f.get("masks", []))
        for m in self.masks:
            keys(m, "doc page box reason scope", "page box reason")
            self.page(m.get("doc", "main"), m["page"])
            coords(m["box"], 4)
            require(name(m["reason"]) and m.get("scope", "extract") in ("extract","both"), "Invalid mask")
        self.both = [m for m in self.masks if m.get("scope") == "both"]
        self.metric = f.get("metric", METRIC)
        require(self.metric == (METRIC + "-masked" if self.both else METRIC), "Wrong metric for masks")
        self.pages = []
        seen = set()
        for row in array(f["pages"]):
            keys(row, "slide page doc label mapped check fallback layout", "slide page")
            n, pg = row["slide"], row["page"]
            require(positive(n) and n not in seen, "Invalid or duplicate slide")
            seen.add(n)
            if self.content == "blank":
                require(n == len(seen), "Blank slides must start at 1 and be consecutive")
            else:
                require(n <= len(self.prs.slides), "Prepared slide missing")
            mapped = row.get("mapped", pg is not None)
            r = dict(doc="main", label=str(n), mapped=mapped, check=mapped, fallback=None, layout=None) | row
            require(r["doc"] in self.docs and name(r["label"]) and
                    (r["layout"] is None or r["layout"] in self.layouts), "Invalid page reference")
            require(type(mapped) is bool and type(r["check"]) is bool and
                    (not r["check"] or mapped) and (not mapped or pg is not None), "Invalid mapping")
            for page in (pg, r["fallback"]):
                if page is not None:
                    self.page(r["doc"], page)
            r["use"] = pg if mapped else r["fallback"]
            require(r["use"] or (self.content == "prepared" and not r["layout"]), "Missing fallback")
            self.pages.append(r)
        self.count = len(self.pages) if self.content == "blank" else len(self.prs.slides)
        require(all(int(n) <= self.count for n in self.colors["curves"]), "Curve slide missing")
        self.checked = [r for r in self.pages if r["check"]]
        require(self.checked, "No slides to check")
        self.identity = dict(id=self.id, kind=self.kind, profile_sha256=sha(path),
                             base_sha256=sha(p.src), documents=self.files, count=self.count)

    def page(self, key, n):
        require(key in self.docs and positive(n) and n <= len(self.docs[key]), f"Invalid page {key}/{n}")
        return self.docs[key][n-1]

    def deck(self, file):
        deck = Presentation(file)
        require(len(deck.slides) == self.count and (deck.slide_width,deck.slide_height) == self.profile.target,
                "Deck slide count or dimensions differ")
        return deck


def dispatch(argv, profile_cls, reset, residue, drop):
    from contextlib import ExitStack
    command = argv[0]
    parser = argparse.ArgumentParser(prog=f"{Path(sys.argv[0]).name} {command}", allow_abbrev=False)
    if command != "faithful-report":
        parser.add_argument("profile", metavar="PROFILE")
    parser.add_argument("--out", required=command != "faithful-extract",
                        metavar={"faithful-check":"DIR", "faithful-report":"REPORT.md"}.get(command, "PPTX"))
    if command in ("faithful-aspect", "faithful-check"):
        parser.add_argument("--deck", required=True, metavar="PPTX")
    if command in ("faithful-extract", "faithful-aspect"):
        parser.add_argument("--manifest", required=True, metavar="MAP")
    if command == "faithful-aspect":
        parser.add_argument("--log", required=True, metavar="FIXLOG")
    if command == "faithful-check":
        parser.add_argument("--axes", default=",".join(AXES), help="Comma-separated: " + ",".join(AXES))
        parser.add_argument("--baseline", metavar="DIR")
        parser.add_argument("--render", metavar="PDF")
    if command == "faithful-report":
        parser.add_argument("--result", action="append", required=True, metavar="FILE")
        parser.add_argument("--json", metavar="SUMMARY")
    args = parser.parse_args(argv[1:])
    try:
        hooks = reset, residue, drop
        for key, val in vars(args).items():
            if key not in ("axes", "result") and val is not None:
                setattr(args, key, local(val))
        if command == "faithful-report":
            from faithful_summary import report
            return report([local(p) for p in args.result], args.out, args.json)
        with ExitStack() as stack:
            cfg = Config(args.profile, profile_cls, stack)
            if command == "faithful-extract":
                from faithful_extract import extract
                return extract(cfg, args.out or cfg.profile.out, args.manifest, hooks)
            if command == "faithful-aspect":
                from faithful_aspect import fix
                return fix(cfg, args.deck, args.manifest, args.out, args.log, hooks)
            from faithful_check import evaluate
            return evaluate(cfg, args, stack)
    except Exception as exc:
        print(f"{command}: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 2
