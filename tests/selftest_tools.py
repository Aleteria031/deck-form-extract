"""Self-test for the table, parts and deck check tools. Needs neither PowerPoint nor LibreOffice.

Every check is shown to pass on a good input and to catch one deliberate defect at a time.
"""
import copy
import io
import json
import pathlib
import subprocess
import sys
import tempfile
from concurrent.futures import ThreadPoolExecutor

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")
ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path[:0] = [str(ROOT/"scripts"), str(ROOT/"examples"/"tables")]

import pymupdf  # noqa: E402
from PIL import Image  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.text import PP_ALIGN  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402

import deck_check  # noqa: E402
import deck_parts  # noqa: E402
import deck_style  # noqa: E402
import make_sample_pdf as sample  # noqa: E402

RESULTS = []


def ok(name, value, detail=""):
    RESULTS.append(bool(value))
    print(f"T{len(RESULTS)} {name}".ljust(76), "PASS" if value else f"FAIL {detail}")


def cli(script, *args):
    return subprocess.run([sys.executable, "-X", "utf8", str(ROOT/"scripts"/script), *map(str, args)], capture_output=True, text=True, encoding="utf-8")


def tables(path):
    return [[s.table for s in slide.shapes if s.has_table] for slide in Presentation(path).slides]


def content(t):
    return [[c.text for c in row.cells] for row in t.rows]


# ---------- tables ----------
def table_cases(tmp):
    src, out, where = tmp/"t.pdf", tmp/"t.pptx", tmp/"t.json"
    sample.make(src)
    res = cli("pdf_tables.py", src, "--pages", "1-3", "--out", out, "--map", where)
    found = tables(out) if res.returncode == 0 else []
    ok("Three pages give three editable tables", res.returncode == 0 and [len(t) for t in found] == [1, 1, 1], res.stderr+res.stdout)
    for name, rows, t in zip(("Ruled", "Merged", "Borderless"), (sample.RULED, sample.MERGED, sample.PLAIN), found):
        ok(f"{name} table keeps every cell text", content(t[0]) == rows, content(t[0]))
    m = found[1][0]
    ok("Merged ranges are kept", (m.cell(0, 0).span_height, m.cell(0, 1).span_width) == (2, 2) and not m.cell(2, 0).is_merge_origin)
    head = found[0][0].cell(0, 0)
    near = max(abs(a-255*b) for a, b in zip(head.fill.fore_color.rgb, (.07, .29, .31)))
    ok("Header fill and text color are kept", near < 2 and str(head.text_frame.paragraphs[0].runs[0].font.color.rgb) == "FFFFFF",
       head.fill.fore_color.rgb)
    info = Presentation(out).core_properties
    ok("The new file carries no author or title", (info.title, info.author, info.last_modified_by) == ("", "", ""))
    ok("Existing output is not overwritten", cli("pdf_tables.py", src, "--pages", "1", "--out", out).returncode == 2)
    ok("A missing page is an input error", cli("pdf_tables.py", src, "--pages", "9", "--out", tmp/"x.pptx").returncode == 2)

    with pymupdf.open() as doc:
        doc.new_page().insert_text((50, 80), "Only a sentence, no table.")
        p = doc.new_page()
        sample.table(p, [["A", "B", "C"], ["1", "2", ""], ["4", "5", "6"]])
        p.draw_circle((420, 171), 8, color=(1, 0, 0), fill=(1, 0, 0))
        with pymupdf.open(src) as upright:  # stored sideways, shown upright through the page rotation
            p = doc.new_page(width=405, height=720)
            p.show_pdf_page(p.rect, upright, 0, rotate=90)
            p.set_rotation(90)
        doc.save(tmp/"odd.pdf")
    res = cli("pdf_tables.py", tmp/"odd.pdf", "--pages", "1", "--out", tmp/"none.pptx")
    ok("A page without a table exits 1 and writes nothing", res.returncode == 1 and not (tmp/"none.pptx").exists(), res.stdout)
    res = cli("pdf_tables.py", tmp/"odd.pdf", "--pages", "2", "--out", tmp/"icon.pptx")
    ok("A cell that shows a drawing instead of text is reported", "row 2 column 3" in res.stdout, res.stdout)
    style = tmp/"font.json"
    style.write_text(json.dumps({"fonts": {"latin": "Georgia"}}), "utf-8")
    res = cli("pdf_tables.py", tmp/"odd.pdf", "--pages", "3", "--out", tmp/"turned.pptx", "--style", style, "--map", tmp/"turned.json")
    t = tables(tmp/"turned.pptx")[0][0]
    ok("A rotated page is read upright", content(t) == sample.RULED, content(t))
    ok("The text check reads a rotated page the same way",
       cli("deck_check.py", "text", "--source", tmp/"odd.pdf", "--deck", tmp/"turned.pptx", "--map", tmp/"turned.json").returncode == 0)
    ok("The font comes from the style file", t.cell(0, 0).text_frame.paragraphs[0].runs[0].font.name == "Georgia")
    return src, out, where


# ---------- missing text ----------
def text_cases(tmp, src, out, where):
    run = lambda deck, *more: cli("deck_check.py", "text", "--source", src, "--deck", deck, *more)  # noqa: E731
    ok("Complete tables have no missing characters", run(out, "--map", where).returncode == 0)
    res = run(out)
    ok("Without the map the page titles are reported as missing", res.returncode == 1 and "missing characters" in res.stdout, res.stdout)

    def broken(name, edit):
        prs = Presentation(out)
        cell = [s.table for s in prs.slides[1].shapes if s.has_table][0].cell(3, 2)
        run_ = cell.text_frame.paragraphs[0].runs[0]
        run_.text = edit(run_.text)
        prs.save(tmp/name)
        return run(tmp/name, "--map", where)
    res = broken("lost.pptx", lambda t: t[:-1])
    ok("One lost digit is caught on its slide", res.returncode == 1 and res.stdout.count("defect:") == 1 and "slide 2" in res.stdout, res.stdout)
    res = broken("box.pptx", lambda t: t+"\ufffd")
    ok("An unreadable character is caught", res.returncode == 1 and "U+FFFD" in res.stdout, res.stdout)
    res = broken("swap.pptx", lambda t: t[::-1])
    ok("Reordered characters give a note, not a defect", res.returncode == 0 and "split or changed" in res.stdout, res.stdout)
    prs = Presentation(out)
    tree = prs.slides[0].shapes._spTree
    tree.append(copy.deepcopy(tree[-1]))
    prs.save(tmp/"twice.pptx")
    res = run(tmp/"twice.pptx", "--map", where)
    ok("A table placed twice is caught", res.returncode == 1 and "slide 1 extra characters" in res.stdout, res.stdout)
    ok("A PPTX source works too", cli("deck_check.py", "text", "--source", out, "--deck", out).returncode == 0)
    ok("A PPTX source catches a lost digit", cli("deck_check.py", "text", "--source", out, "--deck", tmp/"lost.pptx").returncode == 1)
    with pymupdf.open() as doc:
        doc.new_page().draw_rect((10, 10, 90, 90))
        doc.save(tmp/"scan.pdf")
    ok("A source without text is an error, not a pass", cli("deck_check.py", "text", "--source", tmp/"scan.pdf", "--deck", out, "--slides", "1").returncode == 2)


# ---------- layout ----------
def layout_cases(tmp):
    def deck(name, build):
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
        build(prs.slides.add_slide(prs.slide_layouts[6]))
        prs.save(tmp/name)
        res = cli("deck_check.py", "layout", tmp/name)
        return res.returncode, res.stdout

    def text(s, x, y, words="Plain words here", fill=False, size=20):
        o = s.shapes.add_textbox(Inches(x), Inches(y), Inches(3), Inches(.6))
        o.text_frame.word_wrap = True
        o.text_frame.text = words
        if size:
            o.text_frame.paragraphs[0].runs[0].font.size = Pt(size)
        if fill:
            o.fill.solid()
            o.fill.fore_color.rgb = RGBColor(255, 255, 255)
        return o

    def rule(s, y):
        s.shapes.add_connector(1, Inches(.5), Inches(y), Inches(6), Inches(y))

    def group(s, at=14, wide=3):
        o, g = text(s, 1, 1), s.shapes.add_group_shape()
        o.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT if wide > 3 else PP_ALIGN.LEFT
        g.shapes._spTree.append(o._element)
        x = g._element.grpSpPr.get_or_add_xfrm()
        for tag, a, b, u, v in (("a:off", "x", "y", at, 1), ("a:chOff", "x", "y", 1, 1), ("a:ext", "cx", "cy", wide, 1), ("a:chExt", "cx", "cy", 3, 1)):
            e = x.find(qn(tag))
            if e is None:
                e = x.makeelement(qn(tag), {})
                x.append(e)
            e.set(a, str(Inches(u)))
            e.set(b, str(Inches(v)))
        order = {qn("a:"+t): i for i, t in enumerate(("off", "ext", "chOff", "chExt"))}
        x[:] = sorted(x, key=lambda e: order[e.tag])

    cases = [("Separate texts pass", 0, "", lambda s: (text(s, 1, 1), text(s, 1, 3))),
             ("Overlapping texts are caught", 1, "text overlap", lambda s: (text(s, 1, 1), text(s, 1.2, 1.1))),
             ("Text outside the slide is caught", 1, "outside slide", lambda s: text(s, 14, 1)),
             ("Text outside the slide inside a group is caught", 1, "outside slide", group),
             ("Text pushed outside by an enlarged group is caught", 1, "outside slide", lambda s: group(s, 8, 12)),
             ("A line through text is caught", 1, "line crosses text", lambda s: (text(s, 1, 1), rule(s, 1.25))),
             ("A line behind a filled box passes", 0, "", lambda s: (rule(s, 1.25), text(s, 1, 1, fill=True))),
             ("Text without its own size is reported as not measured", 0, "1 texts were not measured", lambda s: text(s, 1, 1, size=None))]
    for i, (name, code, words, build) in enumerate(cases):
        rc, out = deck(f"l{i}.pptx", build)
        ok(name, rc == code and words in out and (code or "defect:" not in out), out)
    ok("A missing file is an error", cli("deck_check.py", "layout", tmp/"none.pptx").returncode == 2)


# ---------- parts ----------
def parts_cases(tmp):
    lib, style = tmp/"lib.pptx", ROOT/"examples"/"parts"/"style.json"
    parts = ROOT/"examples"/"parts"/"sample_parts.py"
    res = cli("deck_parts.py", "build", parts, lib, "--style", style)
    ok("Example library builds", res.returncode == 0, res.stderr)
    ok("Example library passes the check command", cli("deck_parts.py", "check", lib, "--style", style).returncode == 0)
    look = deck_style.load(style)
    n, kinds, bad = deck_parts.check(lib, look)
    ok("It has tables, charts, lines and total formulas", n == 7 and all(kinds.get(k) for k in ("tables", "charts", "lines", "formulas")), kinds)
    ok("An existing library is not overwritten", cli("deck_parts.py", "build", parts, lib).returncode == 2)

    def part(s):
        return next(o for o in s.shapes if o.name != deck_parts.LABEL)

    def groups(p):
        return [part(s) for s in list(p.slides)[1:] if part(s).shape_type == 6]

    def find(p, test):
        return next(o for g in groups(p) for o in deck_parts.walk([g]) if test(o))

    def values(p, series):
        space = find(p, lambda o: getattr(o, "has_chart", False) and len(list(o.chart._chartSpace.iter(qn("c:ser")))) >= series).chart._chartSpace
        return [v.find(".//"+qn("c:v")) for v in space.iter(qn("c:val"))]

    def texts(g):
        return [o for o in g.shapes if o._element.tag == qn("p:sp") and len(o.text_frame.text) > 3]

    def host(p):
        return next(g for g in groups(p) if len(texts(g)) > 1)

    def picture(p):
        f = io.BytesIO()
        Image.new("RGB", (4, 4), "gray").save(f, "PNG")
        groups(p)[0].shapes.add_picture(f, 0, 0)

    def wrap(p):
        find(p, lambda o: o.has_text_frame and o.text_frame.text).text_frame.word_wrap = False

    def extra(p):
        p.slides[1].shapes.add_group_shape().name = "Extra-01 group"

    def same_name(p):
        groups(p)[0].name = groups(p)[1].name

    def bad_name(p):
        groups(p)[0].name = "nameless"

    def loose(p):
        s = next(s for s in list(p.slides)[1:] if part(s).shape_type == 6)
        g, name = part(s)._element, part(s).name
        g.getparent().remove(g)
        s.shapes.add_shape(1, 0, 0, 9, 9).name = name

    def sheet(p):
        values(p, 1)[0].text = "999"

    def total(p):
        values(p, 4)[-1].text = "999"

    def link(p):
        next(e for s in p.slides for e in s._element.iter(qn("a:stCxn"))).set("id", "99999")

    def overlap(p):
        a = texts(host(p))[0]._element
        b = copy.deepcopy(a)
        b.nvSpPr.cNvPr.set("id", "9001")
        a.addnext(b)

    def away(p):
        texts(host(p))[0].left = -9000000

    def strike(p):
        g = host(p)
        a = texts(g)[0]
        y = a.top+a.height//2
        g.shapes.add_connector(1, a.left, y, a.left+a.width, y).name = "Rule"

    for want, edit in (("picture", picture), ("word wrap off", wrap), ("part count", extra), ("duplicate name", same_name), ("name format", bad_name),
                       ("not a group or table", loose), ("sheet differs from chart", sheet), ("total differs from chart", total),
                       ("disconnected line", link), ("text overlap", overlap), ("outside slide", away), ("line crosses text", strike)):
        p = Presentation(lib)
        edit(p)
        p.save(tmp/"m.pptx")
        got = {b[1] for b in deck_parts.check(tmp/"m.pptx", look)[2]}
        ok(f"Defect \"{want}\" is caught, and only that", got == {want}, got)
    p = Presentation(lib)
    edit(p)
    p.save(tmp/"m.pptx")
    ok("The check command exits 1 on a defect", cli("deck_parts.py", "check", tmp/"m.pptx").returncode == 1)

    other = tmp/"other.json"
    other.write_text(json.dumps({"colors": {"primary": "AA3300"}, "fonts": {"latin": "Georgia", "east_asian": "Georgia"}}), "utf-8")
    res = cli("deck_parts.py", "build", parts, tmp/"other.pptx", "--style", other)
    xml = "".join(s._element.xml for s in Presentation(tmp/"other.pptx").slides)
    ok("Colors and fonts follow the style file", res.returncode == 0 and "AA3300" in xml and "1F6F78" not in xml and "Georgia" in xml and "Arial" not in xml.replace('buFont typeface="Arial"', ""))
    for name, data in (("Unknown style key", {"colours": {}}), ("Bad color value", {"colors": {"primary": "teal"}}), ("Missing font file", {"font_files": {"regular": "none.ttf"}})):
        other.write_text(json.dumps(data), "utf-8")
        res = cli("deck_parts.py", "build", parts, tmp/"bad.pptx", "--style", other)
        ok(f"{name} is rejected", res.returncode == 2 and "style:" in res.stderr and not (tmp/"bad.pptx").exists(), res.stderr)
    look = deck_style.Style()
    ok("East Asian characters are measured wider than Latin ones", look.width("\u4e2d\u6587", 10) == 20 > look.width("ab", 10) > 0)


def main():
    with tempfile.TemporaryDirectory() as td:
        tmp = pathlib.Path(td)
        dirs = [tmp/n for n in "abc"]
        for d in dirs:
            d.mkdir()

        def first():
            text_cases(dirs[0], *table_cases(dirs[0]))
        with ThreadPoolExecutor(3) as pool:
            jobs = [pool.submit(first), pool.submit(layout_cases, dirs[1]), pool.submit(parts_cases, dirs[2])]
            for j in jobs:
                j.result()
    print(f"SELFTEST cases={len(RESULTS)} failed={RESULTS.count(False)}")
    return 0 if RESULTS and all(RESULTS) else 1


if __name__ == "__main__":
    sys.exit(main())
