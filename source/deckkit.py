"""Small helpers over python-pptx. Everything drawn is a native, editable PowerPoint object."""
import copy
import re

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

INK, MUTED, LINE, PANEL, WHITE = "1F2937", "5B6472", "D5DAE1", "F3F5F8", "FFFFFF"
NAVY, TEAL, ORANGE, GREY = "1E3A5F", "0F766E", "C2410C", "9AA3AF"
FONT = "Calibri"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def rgb(h):
    return RGBColor.from_string(h)


def place(shape, x, y, w, h):
    shape.left, shape.top, shape.width, shape.height = Inches(x), Inches(y), Inches(w), Inches(h)


class Deck:
    def __init__(self, title, footer):
        p = self.p = Presentation()
        p.slide_width, p.slide_height = Inches(13.333), Inches(7.5)
        p.core_properties.title, p.core_properties.author, p.core_properties.last_modified_by = title, "Robert Heinz", "Robert Heinz"
        self.footer = footer
        self._theme()

    def _theme(self):
        m = self.p.slide_master
        part = next(r.target_part for r in m.part.rels.values() if r.reltype.endswith("/theme"))
        t = etree.fromstring(part.blob)
        for tag, col in dict(dk2=NAVY, lt2=PANEL, accent1=NAVY, accent2=TEAL, accent3=ORANGE, accent4=GREY).items():
            el = t.find(f".//{{{A}}}{tag}")
            for c in list(el):
                el.remove(c)
            etree.SubElement(el, f"{{{A}}}srgbClr", val=col)
        for f in t.findall(f".//{{{A}}}latin"):
            if f.getparent().tag.endswith(("majorFont", "minorFont")):
                f.set("typeface", FONT)
        part._blob = etree.tostring(t, xml_declaration=True, encoding="UTF-8", standalone=True)
        # Keep three layouts and fit their placeholders to 16:9.
        keep = {"Title Slide", "Title Only", "Blank"}
        for lay in list(self.p.slide_layouts):
            if lay.name not in keep:
                self.p.slide_layouts.remove(lay)
        for holder in [m, *self.p.slide_layouts]:
            for ph in holder.placeholders:
                k = ph.placeholder_format.type
                n = str(k)
                if "CENTER_TITLE" in n:
                    place(ph, 0.9, 2.1, 11.2, 1.7)
                    self._style(ph, 40, WHITE, MSO_ANCHOR.BOTTOM)
                elif "SUBTITLE" in n:
                    place(ph, 0.9, 4.05, 11.2, 1.2)
                    self._style(ph, 20, "DCE5EF", MSO_ANCHOR.TOP)
                elif "TITLE" in n:
                    place(ph, 0.6, 0.4, 12.1, 1.0)
                    self._style(ph, 28, NAVY, MSO_ANCHOR.MIDDLE)
                elif "SLIDE_NUMBER" in n:
                    place(ph, 11.9, 6.98, 0.83, 0.3)
                elif "FOOTER" in n:
                    place(ph, 0.6, 6.98, 10.5, 0.3)
                elif "DATE" in n:
                    ph._element.getparent().remove(ph._element)
                elif "BODY" in n:
                    place(ph, 0.6, 1.6, 12.1, 5.0)
        # Title size lives in the master's title style so new slides inherit it.
        st = m._element.find(qn("p:txStyles")).find(qn("p:titleStyle")).find(qn("a:lvl1pPr"))
        st.set("algn", "l")
        d = st.find(qn("a:defRPr"))
        d.set("sz", "2800")
        d.set("b", "1")
        fill = d.find(qn("a:solidFill"))
        for c in list(fill):
            fill.remove(c)
        etree.SubElement(fill, qn("a:srgbClr"), val=NAVY)
        bg = self.layout("Title Slide").background.fill
        bg.solid()
        bg.fore_color.rgb = rgb(NAVY)

    @staticmethod
    def _style(ph, size, color, anchor):
        body = ph._element.txBody
        body.bodyPr.set("anchor", {MSO_ANCHOR.BOTTOM: "b", MSO_ANCHOR.TOP: "t", MSO_ANCHOR.MIDDLE: "ctr"}[anchor])
        for c in list(body.bodyPr):
            body.bodyPr.remove(c)
        etree.SubElement(body.bodyPr, qn("a:normAutofit"))
        body.bodyPr.set("lIns", "0")
        ls = body.find(qn("a:lstStyle"))
        for c in list(ls):
            ls.remove(c)
        lvl = etree.SubElement(ls, qn("a:lvl1pPr"), algn="l", marL="0", indent="0")
        etree.SubElement(lvl, qn("a:buNone"))
        r = etree.SubElement(lvl, qn("a:defRPr"), sz=str(size * 100), b="1" if size >= 28 else "0")
        etree.SubElement(etree.SubElement(r, qn("a:solidFill")), qn("a:srgbClr"), val=color)

    def layout(self, name):
        return next(x for x in self.p.slide_layouts if x.name == name)

    def cover(self, title, sub, notes):
        s = self.p.slides.add_slide(self.layout("Title Slide"))
        s.shapes.title.text = title
        s.placeholders[1].text = "\n".join(sub)
        s.notes_slide.notes_text_frame.text = notes
        return s

    def slide(self, title, notes, source=None):
        s = self.p.slides.add_slide(self.layout("Title Only"))
        s.shapes.title.text = title
        for ph in self.layout("Title Only").placeholders:  # copy the footer and number placeholders in
            if ph.placeholder_format.idx in (11, 12):
                el = copy.deepcopy(ph._element)
                s.shapes._spTree.append(el)
        for ph in s.placeholders:
            if ph.placeholder_format.idx == 11:
                ph.text_frame.text = self.footer + (f"  |  Source: {source}" if source else "")
                self.fmt(ph.text_frame.paragraphs[0], 10, MUTED, align=PP_ALIGN.LEFT)
                ph.text_frame.margin_left = 0
            elif ph.placeholder_format.idx == 12:
                for p in ph.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.RIGHT
        s.notes_slide.notes_text_frame.text = notes
        return s

    @staticmethod
    def fmt(par, size, color=INK, bold=None, align=None):
        for r in par.runs:
            r.font.size, r.font.color.rgb = Pt(size), rgb(color)
            if bold is not None:
                r.font.bold = bold
        if align is not None:
            par.alignment = align

    def write(self, tf, lines, size, color=INK, align=None, space=6):
        """Lines are strings; **bold** marks bold runs."""
        tf.word_wrap = True
        for i, line in enumerate([lines] if isinstance(lines, str) else lines):
            par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            for j, bit in enumerate(re.split(r"\*\*", line)):
                if bit:
                    r = par.add_run()
                    r.text, r.font.bold = bit, bool(j % 2)
            self.fmt(par, size, color, align=align)
            par.space_after = Pt(space)

    def text(self, s, x, y, w, h, lines, size=18, color=INK, align=None, anchor=MSO_ANCHOR.TOP, space=6):
        b = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        b.text_frame.vertical_anchor = anchor
        b.text_frame.margin_left = 0
        self.write(b.text_frame, lines, size, color, align, space)
        return b

    def bullets(self, s, x, y, w, h, lines, size=18, space=9):
        b = self.text(s, x, y, w, h, lines, size, space=space)
        for par in b.text_frame.paragraphs:
            pr = par._p.get_or_add_pPr()
            pr.set("marL", "228600")
            pr.set("indent", "-228600")
            pr.append(pr.makeelement(qn("a:buChar"), {"char": "•"}))
        return b

    def box(self, s, x, y, w, h, lines, size=16, fill=PANEL, color=INK, border=None, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, name=None):
        b = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        b.shadow.inherit = False
        b._element.find(qn("p:style")).find(qn("a:effectRef")).set("idx", "0")
        b.text_frame.margin_left = b.text_frame.margin_right = Inches(0.2 if align == PP_ALIGN.LEFT else 0.1)
        b.fill.solid()
        b.fill.fore_color.rgb = rgb(fill)
        if border:
            b.line.color.rgb, b.line.width = rgb(border), Pt(1.5)
        else:
            b.line.fill.background()
        b.text_frame.vertical_anchor = anchor
        if name:
            b.name = name
        self.write(b.text_frame, lines, size, color, align, space=3)
        return b

    def arrow(self, s, a, b, color=MUTED, down=False, dash=False):
        c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 0, 0)
        c.begin_connect(a, 2 if down else 3)
        c.end_connect(b, 0 if down else 1)
        c.line.color.rgb, c.line.width = rgb(color), Pt(2)
        ln = c.line._get_or_add_ln()
        if dash:
            etree.SubElement(ln, qn("a:prstDash"), val="dash")
        etree.SubElement(ln, qn("a:tailEnd"), type="triangle")
        return c

    def stat(self, s, x, y, w, value, label, color=NAVY):
        self.text(s, x, y, w, 0.9, value, 40, color).text_frame.paragraphs[0].runs[0].font.bold = True
        self.text(s, x, y + 0.85, w, 0.9, label, 16, MUTED)

    def table(self, s, x, y, widths, rows, size=14, row_h=0.45, hi=None, header=NAVY, bold_first=True):
        t = s.shapes.add_table(len(rows), len(widths), Inches(x), Inches(y), Inches(sum(widths)), Inches(row_h * len(rows))).table
        t._tbl.tblPr.set("bandRow", "0")
        for i, w in enumerate(widths):
            t.columns[i].width = Inches(w)
        for r, row in enumerate(rows):
            t.rows[r].height = Inches(row_h)
            for c, v in enumerate(row):
                cell = t.cell(r, c)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.margin_top = cell.margin_bottom = Inches(0.04)
                self.write(cell.text_frame, str(v), size, WHITE if r == 0 else INK, space=0)
                if r == 0 or (c == 0 and bold_first):
                    for p in cell.text_frame.paragraphs:
                        for run in p.runs:
                            run.font.bold = True
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(header if r == 0 else "DDF1EE" if hi and (r, c) in hi else WHITE if r % 2 else PANEL)
        return t

    def bars(self, s, x, y, w, h, cats, series, colors, fmt="General", log=False, axis_title=None, legend=True, horizontal=False,
             size=14, vmax=None, alt="", points=None, labels=None):
        cd = CategoryChartData()
        cd.categories = cats
        for n, v in series:
            cd.add_series(n, v)
        gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), cd)
        gf._element.nvGraphicFramePr.cNvPr.set("descr", alt)
        ch = gf.chart
        ch.font.size, ch.font.name, ch.font.color.rgb = Pt(size), FONT, rgb(INK)
        ch.has_title = False
        ch.has_legend = legend and len(series) > 1
        if ch.has_legend:
            ch.legend.position, ch.legend.include_in_layout = XL_LEGEND_POSITION.TOP, False
        va, ca = ch.value_axis, ch.category_axis
        va.has_major_gridlines = False
        va.visible = False
        va.minimum_scale = 1 if log else 0
        if vmax:
            va.maximum_scale = vmax
        if log:
            sc = va._element.find(qn("c:scaling"))
            sc.insert(0, sc.makeelement(qn("c:logBase"), {"val": "10"}))
            ca._element.find(qn("c:crosses")).set("val", "min")
            va._element.find(qn("c:crosses")).set("val", "min")
        ca.format.line.color.rgb = rgb(LINE)
        ca.has_major_gridlines = False
        if horizontal:
            ca.reverse_order = True
        pl = ch.plots[0]
        pl.gap_width, pl.overlap = 60, -5
        pl.has_data_labels = True
        pl.data_labels.number_format, pl.data_labels.number_format_is_linked = fmt, False
        pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
        pl.data_labels.font.size, pl.data_labels.font.bold = Pt(size), True
        for i, sr in enumerate(pl.series):
            sr.format.fill.solid()
            sr.format.fill.fore_color.rgb = rgb(colors[i])
            for k, col in (points or {}).items():
                f = sr.points[k].format.fill
                f.solid()
                f.fore_color.rgb = rgb(col)
        for sr, texts in zip(pl.series, labels or []):  # for values plotted in another unit
            for k, t in enumerate(texts):
                dl = sr.points[k].data_label
                dl.text_frame.text = t
                self.fmt(dl.text_frame.paragraphs[0], size, INK, True)
                dl.position = XL_LABEL_POSITION.OUTSIDE_END
        return ch

    def save(self, path):
        for s in self.p.slides:  # copied placeholders keep their old ids, and PowerPoint wants unique ones
            for i, el in enumerate(s.shapes._spTree.iter(qn("p:cNvPr")), 1):
                el.set("tmp", str(i))
            ids = {el.get("id"): el.get("tmp") for el in s.shapes._spTree.iter(qn("p:cNvPr"))}
            for c in s.shapes._spTree.iter(qn("a:stCxn"), qn("a:endCxn")):
                c.set("id", ids[c.get("id")])
            for el in s.shapes._spTree.iter(qn("p:cNvPr")):
                el.set("id", el.attrib.pop("tmp"))
        self.p.save(path)
