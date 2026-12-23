"""Drawing kit for a parts library: every part becomes native, editable PowerPoint objects.

A part function receives a Part and draws with inches on a 13.333 x 7.5 in slide. All shapes of one part
end up in one named group; a part made with table() is a single table object instead, because PowerPoint
cannot group tables.

Text markup, per line:
    *words*   bold in the emphasis color        "- " / "v " at the start   bullet / check mark
    "^12 "    this line in 12 pt
Colors are role names of the style (primary, muted, ...) or six hex digits.
"""
import copy
import io
import re

import openpyxl
from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_MARK
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Emu, Inches, Pt

SHAPES = dict(rect=MSO_SHAPE.RECTANGLE, round=MSO_SHAPE.ROUNDED_RECTANGLE, oval=MSO_SHAPE.OVAL, chevron=MSO_SHAPE.CHEVRON,
              pentagon=MSO_SHAPE.PENTAGON, right=MSO_SHAPE.RIGHT_ARROW, down=MSO_SHAPE.DOWN_ARROW, up=MSO_SHAPE.UP_ARROW,
              triangle=MSO_SHAPE.ISOSCELES_TRIANGLE, hexagon=MSO_SHAPE.HEXAGON)
ALIGN = dict(left=PP_ALIGN.LEFT, center=PP_ALIGN.CENTER, right=PP_ALIGN.RIGHT)
ANCHOR = dict(top=MSO_ANCHOR.TOP, middle=MSO_ANCHOR.MIDDLE, bottom=MSO_ANCHOR.BOTTOM)
BULLETS = {"- ": ("Arial", "\u2022"), "v ": ("Wingdings", "\u00fc")}
CHARTS = dict(column=XL_CHART_TYPE.COLUMN_CLUSTERED, stacked=XL_CHART_TYPE.COLUMN_STACKED, bar=XL_CHART_TYPE.BAR_CLUSTERED,
              line=XL_CHART_TYPE.LINE_MARKERS)
NO_STYLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # PowerPoint "No Style, No Grid"


def element(tag, **attributes):
    x = OxmlElement(tag)
    for k, v in attributes.items():
        x.set(k, str(v))
    return x


def solid(hex_color):
    fill = element("a:solidFill")
    fill.append(element("a:srgbClr", val=hex_color))
    return fill


class Part:
    def __init__(self, slide, name, style):
        self.slide, self.name, self.style = slide, name, style
        self._group, self._count = None, 0

    @property
    def group(self):
        if self._group is None:
            self._group = self.slide.shapes.add_group_shape()
            self._group.name = self.name
        return self._group

    def _named(self, shape, kind):
        self._count += 1
        shape.name = f"{kind} {self._count}"
        return shape

    def rgb(self, color):
        return RGBColor.from_string(self.style.color(color))

    def write(self, frame, text, size=14, color="text", bold=False, align="left", gap=0, emphasis="primary"):
        for i, line in enumerate(text.split("\n")):
            p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
            points = size
            if m := re.match(r"\^([\d.]+) ", line):
                points, line = float(m[1]), line[m.end():]
            p.alignment = ALIGN[align]
            if gap and i:
                p.space_before = Pt(gap)
            pr = p._p.get_or_add_pPr()
            if line[:2] in BULLETS:
                face, mark = BULLETS[line[:2]]
                line, indent = line[2:], int(points*12700*1.15)
                pr.set("marL", str(indent))
                pr.set("indent", str(-indent))
                mark_color = element("a:buClr")
                mark_color.append(element("a:srgbClr", val=self.style.color(emphasis)))
                pr.append(mark_color)
                pr.append(element("a:buFont", typeface=face))
                pr.append(element("a:buChar", char=mark))
            else:
                pr.append(element("a:buNone"))
            for j, piece in enumerate(line.split("*")):
                if not piece:
                    continue
                r = p.add_run()
                r.text = piece
                r.font.size, r.font.bold = Pt(points), bool(bold or j % 2)
                r.font.name, r.font.color.rgb = self.style.fonts["latin"], self.rgb(emphasis if j % 2 else color)
                rp = r._r.get_or_add_rPr()
                rp.set("lang", self.style.language)
                rp.append(element("a:ea", typeface=self.style.fonts["east_asian"]))

    def _on(self, fill, color, emphasis):
        """Readable default text colors for a fill."""
        dark = bool(fill) and self.style.dark(fill)
        return color or ("white" if dark else "text"), emphasis or ("highlight_on_dark" if dark else "primary")

    def box(self, x, y, w, h, fill=None, text="", shape="rect", line=None, line_width=1, size=14, color=None, bold=False,
            align="center", anchor="middle", inset=.08, gap=0, emphasis=None):
        o = self._named(self.group.shapes.add_shape(SHAPES[shape], *map(Inches, (x, y, w, h))), "Shape" if fill or line else "Text")
        ref = o._element.find(qn("p:style"))
        if ref is not None:  # theme effects would add a shadow
            o._element.remove(ref)
        if fill:
            o.fill.solid()
            o.fill.fore_color.rgb = self.rgb(fill)
        else:
            o.fill.background()
        if line:
            o.line.color.rgb, o.line.width = self.rgb(line), Pt(line_width)
        else:
            o.line.fill.background()
        tf = o.text_frame
        tf.word_wrap, tf.vertical_anchor = True, ANCHOR[anchor]
        tf.margin_left = tf.margin_right = Inches(inset)
        tf.margin_top = tf.margin_bottom = Inches(.04)
        if text:
            color, emphasis = self._on(fill, color, emphasis)
            self.write(tf, text, size, color, bold, align, gap, emphasis)
        return o

    def text(self, x, y, w, h, text, size=14, align="left", anchor="top", **more):
        return self.box(x, y, w, h, None, text, size=size, align=align, anchor=anchor, inset=more.pop("inset", .02), **more)

    def line(self, x1=0, y1=0, x2=0, y2=0, color="line", width=1.25, arrow=False, dash=False, start=None, end=None):
        """A straight line. start and end are (shape, connection point); rectangles count top, left, bottom, right from 0."""
        o = self._named(self.group.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(Inches, (x1, y1, x2, y2))), "Line")
        if start:
            o.begin_connect(*start)
        if end:
            o.end_connect(*end)
        ref = o._element.find(qn("p:style"))
        if ref is not None:
            o._element.remove(ref)
        o.line.color.rgb, o.line.width = self.rgb(color), Pt(width)
        ln = o.line._get_or_add_ln()
        if dash:
            ln.append(element("a:prstDash", val="sysDash"))
        if arrow:
            ln.append(element("a:tailEnd", type="triangle"))
        return o

    def chart(self, kind, x, y, w, h, categories, series, colors, labels=False, label_colors=None, size=12, legend=False,
              gap=60, number_format="#,##0", axis=False, maximum=None):
        """series is [(name, values), ...]. The data sheet stays editable in PowerPoint."""
        data = CategoryChartData(number_format=number_format)
        data.categories = categories
        for name, values in series:
            data.add_series(name, values)
        frame = self._named(self.group.shapes.add_chart(CHARTS[kind], *map(Inches, (x, y, w, h)), data), "Chart")
        ch = frame.chart
        ch.font.size, ch.font.name, ch.font.color.rgb = Pt(size), self.style.fonts["latin"], self.rgb("text")
        ch.has_title, ch.has_legend = False, legend
        if legend:
            ch.legend.position, ch.legend.include_in_layout = XL_LEGEND_POSITION.TOP, False
        cat, val = ch.category_axis, ch.value_axis
        cat.format.line.color.rgb, cat.has_major_gridlines = self.rgb("line"), False
        cat.major_tick_mark = val.major_tick_mark = XL_TICK_MARK.NONE
        val.visible = val.has_major_gridlines = axis
        val.minimum_scale = 0
        val.format.line.fill.background()
        if axis:
            val.major_gridlines.format.line.color.rgb = self.rgb("surface")
        if maximum:
            val.maximum_scale = maximum
        plot = ch.plots[0]
        if kind != "line":
            plot.gap_width = gap
            if kind == "stacked":
                plot.overlap = 100
        for i, (s, c) in enumerate(zip(plot.series, colors, strict=True)):
            if kind == "line":
                self._line_series(s, c)
            else:
                s.format.fill.solid()
                s.format.fill.fore_color.rgb = self.rgb(c)
                s.invert_if_negative = False
            if labels:
                inside = kind == "stacked"
                default = ("white" if self.style.dark(c) else "text") if inside else "text"
                self._labels(s, (label_colors or {}).get(i, default), size, number_format,
                             XL_LABEL_POSITION.CENTER if inside else XL_LABEL_POSITION.ABOVE if kind == "line" else XL_LABEL_POSITION.OUTSIDE_END)
        return ch

    def _line_series(self, s, color, visible=True):
        s.smooth = False
        s.format.line.color.rgb, s.format.line.width = self.rgb(color), Pt(2.25)
        s.marker.style, s.marker.size = XL_MARKER_STYLE.CIRCLE, 7
        s.marker.format.fill.solid()
        s.marker.format.fill.fore_color.rgb = s.marker.format.line.color.rgb = self.rgb(color)
        if not visible:
            s.format.line.fill.background()
            s.marker.style = XL_MARKER_STYLE.NONE

    def _labels(self, s, color, size, number_format, position):
        d = s.data_labels
        d.show_value, d.position = True, position
        d.number_format, d.number_format_is_linked = number_format, False
        d.font.size, d.font.bold, d.font.name, d.font.color.rgb = Pt(size), True, self.style.fonts["latin"], self.rgb(color)

    def last_series_to_line(self, chart, color="primary_dark", second_axis_max=None, visible=True, size=12, number_format="#,##0"):
        """Draw the last column series as a line in the same chart, on a second axis when a maximum is given."""
        area = chart._chartSpace.chart.plotArea
        bar = area.find(qn("c:barChart"))
        ser = bar.findall(qn("c:ser"))[-1]
        bar.remove(ser)
        for tag in ("c:invertIfNegative", "c:spPr"):
            for e in ser.findall(qn(tag)):
                ser.remove(e)
        line = element("c:lineChart")
        for e in (element("c:grouping", val="standard"), element("c:varyColors", val=0), ser, element("c:marker", val=1)):
            line.append(e)
        ids = ["90001", "90002"] if second_axis_max else [a.get("val") for a in bar.findall(qn("c:axId"))]
        for v in ids:
            line.append(element("c:axId", val=v))
        bar.addnext(line)
        if second_axis_max:
            val, cat = area.find(qn("c:valAx")), area.find(qn("c:catAx"))
            v2, c2 = copy.deepcopy(val), copy.deepcopy(cat)
            for axis, own, cross in ((c2, *ids), (v2, *reversed(ids))):
                axis.find(qn("c:axId")).set("val", own)
                axis.find(qn("c:crossAx")).set("val", cross)
            c2.find(qn("c:delete")).set("val", "1")
            v2.find(qn("c:delete")).set("val", "0")
            v2.find(qn("c:axPos")).set("val", "r")
            for e in v2.findall(qn("c:majorGridlines")):
                v2.remove(e)
            v2.find(qn("c:crosses")).set("val", "max")
            v2.find(qn("c:scaling")).find(qn("c:max")).set("val", str(second_axis_max))
            val.addnext(v2)
            v2.addnext(c2)
        s = next(p for p in chart.plots if p._element.tag == qn("c:lineChart")).series[0]
        self._line_series(s, color, visible)
        self._labels(s, color, size, number_format, XL_LABEL_POSITION.ABOVE)

    def last_series_is_sum(self, chart):
        """Put SUM formulas behind the last series, so totals follow when a value is edited."""
        part = chart.part.chart_workbook.xlsx_part
        book = openpyxl.load_workbook(io.BytesIO(part.blob))
        sheet = book.active
        last = sheet.max_column
        for r in range(2, sheet.max_row+1):
            sheet.cell(r, last).value = f"=SUM(B{r}:{openpyxl.utils.get_column_letter(last-1)}{r})"
        out = io.BytesIO()
        book.save(out)
        part._blob = out.getvalue()

    def table(self, x, y, widths, heights, rows, size=13, merges=(), cell=lambda r, c: {}):
        """cell(row, column) returns overrides: fill, color, bold, align, size, line. merges are (row, col, row, col)."""
        if any(len(r) != len(widths) for r in rows) or len(rows) != len(heights):
            raise ValueError(f"{self.name}: rows do not match widths and heights")
        frame = self.slide.shapes.add_table(len(rows), len(widths), *map(Inches, (x, y, sum(widths), sum(heights))))
        frame.name, t = self.name, frame.table
        pr = t._tbl.tblPr
        for k in list(pr.attrib):
            del pr.attrib[k]
        for e in list(pr):
            pr.remove(e)
        sid = element("a:tableStyleId")
        sid.text = NO_STYLE
        pr.append(sid)
        for col, w in zip(t.columns, widths):
            col.width = Inches(w)
        for row, h in zip(t.rows, heights):
            row.height = Inches(h)
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                k = dict(fill="white", color=None, bold=False, align="center", size=size, line="line") | cell(r, c)
                q = t.cell(r, c)
                q.vertical_anchor = MSO_ANCHOR.MIDDLE
                q.margin_left = q.margin_right = Inches(.08)
                q.margin_top = q.margin_bottom = Inches(.03)
                color, emphasis = self._on(k["fill"], k["color"], None)
                self.write(q.text_frame, value, k["size"], color, k["bold"], k["align"], emphasis=emphasis)
                cp = q._tc.get_or_add_tcPr()
                for side in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                    ln = element(side, w=9525, cap="flat", cmpd="sng")
                    ln.append(solid(self.style.color(k["line"])))
                    cp.append(ln)
                cp.append(solid(self.style.color(k["fill"])))
        for a, b, c, d in merges:
            t.cell(a, b).merge(t.cell(c, d))
        return frame


# ---------- presentation level ----------
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
THEME = dict(dk1="text", lt1="white", dk2="primary_dark", lt2="surface", accent1="primary", accent2="primary_dark",
             accent3="secondary", accent4="muted", accent5="line", accent6="highlight_on_dark", hlink="secondary", folHlink="muted")


def set_theme(prs, style):
    """Offer the style's colors and fonts in PowerPoint's own pickers."""
    for master in prs.slide_masters:
        for rel in master.part.rels.values():
            if not rel.reltype.endswith("/theme"):
                continue
            root = etree.fromstring(rel.target_part.blob)
            for slot, role in THEME.items():
                e = root.find(f".//{A}clrScheme/{A}{slot}")
                for old in list(e):
                    e.remove(old)
                etree.SubElement(e, A+"srgbClr", val=style.color(role))
            for font in ("majorFont", "minorFont"):
                f = root.find(f".//{A}{font}")
                f.find(A+"latin").set("typeface", style.fonts["latin"])
                f.find(A+"ea").set("typeface", style.fonts["east_asian"])
            rel.target_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def set_sections(prs, sections):
    """sections is [(name, first slide index, end index), ...]."""
    import uuid
    ids = [s.get("id") for s in prs.slides._sldIdLst]
    root = prs.part._element
    ext = root.find(P+"extLst")
    if ext is None:
        ext = etree.SubElement(root, P+"extLst")
    holder = etree.SubElement(ext, P+"ext", uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}")
    every = etree.SubElement(holder, f"{{{P14}}}sectionLst", nsmap={"p14": P14})
    for name, first, end in sections:
        one = etree.SubElement(every, f"{{{P14}}}section", name=name, id="{%s}" % str(uuid.uuid4()).upper())
        slides = etree.SubElement(one, f"{{{P14}}}sldIdLst")
        for i in ids[first:end]:
            etree.SubElement(slides, f"{{{P14}}}sldId", id=i)


WIDE = Emu(12192000), Emu(6858000)
