"""Slide kit, version 5: white consulting slides, key takeaways always on the right. Needs python-pptx. All sizes in inches.

    from slide_kit import Deck
    d = Deck(sections=["Delivery", "Stores", "Prices"])      # short names of X, Y, Z (2 words or fewer)
    d = Deck(sections=[...], kind="reasons")                  # for a yes/no question: X, Y, Z are reasons, and the labels change
    d.summary(...)                                            # slide 1
    d.finding(1, ...); d.finding(2, ...); d.finding(3, ...)   # slides 2-4: left = the proof, right = key takeaways
    d.plan(...)                                               # slide 5
    d.appendix(); d.backup(1, ...); d.backup(2, ...); d.backup(3, ...)
    d.save("slides.pptx")                                     # prints CHECK (fix all) and TIP (fix if easy)

THE LEFT SIDE OF A FINDING. Choose what proves the point best. A chart is not always needed.
  Numbers that show why:
    ("waterfall", [(label, value), ...], opts)     first and last are totals, the rest are changes
    ("bars", [(label, value), ...], opts)          compare; horizontal=True for long labels
    ("stacked" / "grouped" / "lines", (labels, [(series name, [values]), ...]), opts)
      opts: highlight=index of the strong blue bar or series, decimals=0,
            row=("Margin", ["+15%", "(9%)", ...]) one number above each bar: "(" or "−" is red, "+" is green, others are blue; add "low" as third value when low is good
            note=(first bar, last bar, "short text") dashed box above SHORT bars,
            line=("Demand", [values], [bars to label]) a line over the bars (stacked bars), its last value is labelled,
            benchmark=(value, "Average 0.95"), gap=(i, j, "+12 million") arrow from bar i to bar j
  Facts and options:
    ("table", [column names], [[cells], ...], opts)   cell = text, or ("green" / "amber" / "red", text) for a status light
      opts: highlight=row index, total=True (last row bold), heat="high" or "low" (colours numbers, best = high or low), widths=[...]
    ("compare", (today name, future name), [(measure, today, future), ...], highlight row index)   same value twice = no arrow
    ("matrix", (y name, x name), [(option, impact 1-3, ease 1-3), ...])
  Logic:
    ("tree", (name, value), [(name, value, [(name, value), ...]), ...], highlight name)   what drives a number
    ("process", [(step, key number or "", [2-3 bullets]), ...], highlight index)          3-5 steps
    ("columns", [(heading, icon, [2-4 bullets]), ...], arrows True/False)                 2-4 columns, for example problem > effect > answer

ICONS: alert bulb calendar chart check clock doc down factory flag gear info link money people phone right scale search shield store tag target truck up
Use **double stars** to make words bold. notes = footnotes: one text, or a list of maximum 2. source = the tables only: "Tables 2, 3".
WRITING: title = 12-20 words, maximum 2 lines: what we see, the problem, what it means. Takeaway = (label of 2 words that names the point, like "Main cause", about 20 words with from/to numbers and the reason).
"""
import re, sys
from pptx import Presentation
from pptx.util import Inches as I, Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE as X, XL_LABEL_POSITION as LP, XL_TICK_LABEL_POSITION as TL, XL_TICK_MARK as TM, XL_MARKER_STYLE as MK
from pptx.enum.shapes import MSO_SHAPE as SH, MSO_CONNECTOR as CN
from pptx.enum.text import PP_ALIGN as A, MSO_ANCHOR as M
from pptx.enum.dml import MSO_LINE as DASH
from pptx.oxml.ns import qn
from lxml import etree

FONT, LIGHT = "Calibri", "Calibri Light"
H = dict(navy="0B1B5E", hi="2438B0", deep="1428A0", bar="B4BDF8", total="525252", ink="1A1A1A", mid="6B6B6B", line="BFBFBF", edge="A6A6A6", soft="EEF0FA", pale="F3F3F3", white="FFFFFF", blue="3A66B7",
         red="C00000", green="2A9D5C", amber="F2B600", off="C9C9C9", h1="F3B0A8", h2="F9D3AE", h3="FBF0C0", h4="DCEBC2", h5="B5DDBB")
C = {k: RGBColor.from_string(v) for k, v in H.items()}
_W = ">DHNN[Y=BBNN?B?GNNNNNNNNNN@@NNNLfSQPUMLVU?COIcWXOXQLMVReOMLBGBNNAMPIPNBLP>>K>`PPPPEGDPK[JKHCLCN"; _B = ">DJNN\\Z>CCNN?B@JNNNNNNNNNNAANNNLfTRPVMLVV@DQIdXYPYRLNWSfQOMCJCNNBNPIPNCLP??M?aPPPPEHEPL]LLHEMEN"
_L = '>DGNNZX=BBNN?B?FNNNNNNNNNN@@NNNLeRPPTMLVU?CNIcVWNXPKMVQeNLLBFBNNALOJONBLO=>J=_OOOOEGDOJZIJHBKBN'
# icons: lines on a 24 x 24 grid. A list of points is a line, (x, y, r) is a circle
ICON = dict(
    chart=[[(3, 21), (21, 21)], [(6, 21), (6, 13)], [(12, 21), (12, 8)], [(18, 21), (18, 3)]], target=[(12, 12, 10), (12, 12, 5.5), (12, 12, 1)],
    money=[(12, 12, 10), [(15.5, 8), (10, 8), (8.5, 10), (10, 12), (14, 12), (15.5, 14), (14, 16), (8.5, 16)], [(12, 5.5), (12, 18.5)]],
    people=[(8, 8, 4), [(1, 21), (2, 16), (5, 14.5), (11, 14.5), (14, 16), (15, 21)], (17.5, 9, 3), [(17, 14.5), (20.5, 15), (22.5, 17), (23, 21)]],
    truck=[[(1, 5), (14, 5), (14, 17), (1, 17), (1, 5)], [(14, 9), (19, 9), (23, 13), (23, 17), (14, 17)], (6, 18, 2.4), (18, 18, 2.4)],
    store=[[(3, 10), (3, 21), (21, 21), (21, 10)], [(1.5, 9), (4, 3), (20, 3), (22.5, 9), (1.5, 9)], [(9, 21), (9, 14), (15, 14), (15, 21)]],
    tag=[[(2, 11), (2, 2), (11, 2), (22, 13), (13, 22), (2, 11)], (7, 7, 1.4)], clock=[(12, 12, 10), [(12, 6), (12, 12), (16, 14.5)]],
    shield=[[(12, 2), (21, 5), (21, 12), (18, 18), (12, 22), (6, 18), (3, 12), (3, 5), (12, 2)], [(8, 12), (11, 15), (16, 9)]],
    alert=[[(12, 2.5), (23, 21), (1, 21), (12, 2.5)], [(12, 9), (12, 14.5)], (12, 17.7, .5)], check=[(12, 12, 10), [(7, 12.5), (10.5, 16), (17, 8.5)]],
    bulb=[[(9, 17), (9, 15), (6, 12), (5.5, 8), (8, 4), (12, 2.5), (16, 4), (18.5, 8), (18, 12), (15, 15), (15, 17), (9, 17)], [(9.5, 20), (14.5, 20)], [(11, 22.5), (13, 22.5)]],
    gear=[(12, 12, 6.5), (12, 12, 2.5)] + [[(12 + 6.5 * a, 12 + 6.5 * b), (12 + 10.5 * a, 12 + 10.5 * b)] for a, b in ((1, 0), (-1, 0), (0, 1), (0, -1), (.7, .7), (-.7, .7), (.7, -.7), (-.7, -.7))],
    phone=[[(6, 1.5), (18, 1.5), (18, 22.5), (6, 22.5), (6, 1.5)], [(10.5, 19.5), (13.5, 19.5)]], factory=[[(2, 22), (2, 9), (8, 13), (8, 9), (14, 13), (14, 3), (18, 3), (19, 13), (22, 13), (22, 22), (2, 22)], [(6, 18), (8, 18)], [(12, 18), (14, 18)]],
    search=[(10, 10, 7.5), [(15.5, 15.5), (22, 22)]], calendar=[[(2.5, 4.5), (21.5, 4.5), (21.5, 21.5), (2.5, 21.5), (2.5, 4.5)], [(2.5, 10), (21.5, 10)], [(7.5, 2), (7.5, 6)], [(16.5, 2), (16.5, 6)]],
    doc=[[(4, 1.5), (14, 1.5), (20, 7.5), (20, 22.5), (4, 22.5), (4, 1.5)], [(8, 12), (16, 12)], [(8, 17), (16, 17)]])

ICON.update(info=[(12, 12, 10), [(12, 11), (12, 17)], (12, 7.3, .5)], right=[(12, 12, 10), [(10, 7), (15, 12), (10, 17)]], up=[[(2, 19), (9, 12), (13, 16), (22, 6)], [(16, 6), (22, 6), (22, 12)]],
    down=[[(2, 5), (9, 12), (13, 8), (22, 18)], [(16, 18), (22, 18), (22, 12)]], tick=[[(3, 13), (9, 19), (21, 5)]], wave=[[(2, 14), (5, 10), (8, 10), (12, 12), (16, 14), (19, 14), (22, 10)]], cross=[[(4, 4), (20, 20)], [(20, 4), (4, 20)]],
    flag=[[(5, 22), (5, 2), (20, 5), (16, 9.5), (20, 14), (5, 14)]], scale=[[(12, 2), (12, 22)], [(6, 22), (18, 22)], [(3, 6), (21, 6)], [(3, 6), (0.5, 14), (5.5, 14), (3, 6)], [(21, 6), (18.5, 14), (23.5, 14), (21, 6)]], link=[(6, 12, 4), (18, 12, 4), [(10, 12), (14, 12)]])


def _width(text, size, bold, t=None):
    t = t or (_B if bold else _W)
    return sum((ord(t[ord(c) - 32]) - 48) / 60 if 32 <= ord(c) < 127 else .6 for c in text) * size / 72

def _lines(text, size, w, bold=False, t=None):
    x, n = 0, 1
    for word in text.split(" "):
        ww = _width(word, size, bold, t)
        if x and x + ww > w: n, x = n + 1, 0
        x += ww + _width(" ", size, bold, t)
    return n

LX, LW, RX, RW, PT, PH = .85, 8.45, 9.45, 3.05, 1.72, 4.08      # left panel, right panel, top and height


class Deck:
    def __init__(self, sections, source="Case document", kind="actions"):
        if kind not in ("actions", "reasons"): raise ValueError('kind is "actions" or "reasons"')
        self.why = kind == "reasons"
        self.sec, self.src, self.warn, self.tips, self._band = list(sections), source, [], [], False
        p = self.p = Presentation(); p.slide_width, p.slide_height = I(13.333), I(7.5)
        for ly in list(p.slide_layouts):
            if ly.name != "Title Only": p.slide_layouts.remove(ly)
        self.ly = p.slide_layouts[0]; ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        part = [r.target_part for r in p.slide_master.part.rels.values() if r.reltype.endswith("/theme")][0]; x = etree.fromstring(part.blob)
        x.find(".//a:majorFont/a:latin", ns).set("typeface", LIGHT); x.find(".//a:minorFont/a:latin", ns).set("typeface", FONT)
        for i, k in enumerate(["hi", "bar", "total", "navy", "green", "red"], 1):
            a = x.find(f".//a:accent{i}", ns)
            for e in list(a): a.remove(e)
            etree.SubElement(a, qn("a:srgbClr")).set("val", H[k])
        part._blob = etree.tostring(x, xml_declaration=True, encoding="UTF-8", standalone=True)
        for o in (p.slide_master, self.ly):
            for s in list(o.placeholders):
                if str(s.placeholder_format.type).startswith("TITLE"):
                    s.left, s.top, s.width, s.height = I(.85), I(.55), I(11.65), I(.98)
                    f = s.text_frame; f.margin_left = f.margin_right = f.margin_top = f.margin_bottom = 0; f.vertical_anchor = M.MIDDLE
                elif not str(s.placeholder_format.type).startswith("BODY"): s._element.getparent().remove(s._element)
        l1 = p.slide_master._element.find(".//" + qn("p:titleStyle") + "/" + qn("a:lvl1pPr")); l1.set("algn", "l")
        sp = etree.Element(qn("a:lnSpc")); etree.SubElement(sp, qn("a:spcPct")).set("val", "90000")
        for e in l1.findall(qn("a:lnSpc")): l1.remove(e)
        l1.insert(0, sp); r = l1.find(qn("a:defRPr")); r.set("sz", "2800"); r.set("b", "0"); fl = r.find(qn("a:solidFill"))
        for e in list(fl): fl.remove(e)
        etree.SubElement(fl, qn("a:srgbClr")).set("val", H["navy"])

    # ---------- small helpers ----------
    def text(self, s, t, l, tp, w, h, size=14, color="ink", bold=False, al="l", an="t", accent="navy", gap=4, indent=0):
        b = s.shapes.add_textbox(I(l), I(tp), I(w), I(h)); f = b.text_frame; f.word_wrap = True
        f.margin_left = f.margin_right = f.margin_top = f.margin_bottom = 0; f.vertical_anchor = dict(t=M.TOP, m=M.MIDDLE, b=M.BOTTOM)[an]
        need = 0
        for i, line in enumerate(t if isinstance(t, (list, tuple)) else [t]):
            g = f.paragraphs[0] if i == 0 else f.add_paragraph(); g.alignment = dict(l=A.LEFT, r=A.RIGHT, c=A.CENTER)[al]
            if i: g.space_before = Pt(gap)
            x, n, lone = 0, 1, 0
            for k, part in enumerate(str(line).split("**")):
                if not part: continue
                u = g.add_run(); u.text = part; u.font.size = Pt(size); u.font.name = FONT; u.font.bold = bold or k % 2 == 1; u.font.color.rgb = C[accent if k % 2 else color]
                for word in part.split(" "):
                    ww = _width(word, size, u.font.bold)
                    if x and x + ww > w - indent: n, x, lone = n + 1, 0, 0
                    if ww > w * 1.02: self._bad(s, f"word too wide: '{word}'")
                    x += ww + _width(" ", size, False); lone += 1
            if n > 1 and lone == 1: self.tips.append(f"TIP slide {len(self.p.slides)}: one word alone on the last line: '{str(line)[:60]}'")
            need += n * size * 1.22 / 72 + (gap / 72 if i else 0)
        if need > h + .06: self._bad(s, f"text too long for its space: '{str(t)[:50]}'")
        return b

    def _bad(self, s, m): self.warn.append(f"slide {len(self.p.slides)}: {m}")

    def line(self, s, x1, y1, x2, y2, color="line", pt=1, arrow=False):
        c = s.shapes.add_connector(CN.STRAIGHT, I(x1), I(y1), I(x2), I(y2)); c.line.color.rgb = C[color]; c.line.width = Pt(pt)
        if arrow: etree.SubElement(c.line._get_or_add_ln(), qn("a:tailEnd")).set("type", "triangle")
        return c

    def shape(self, s, kind, l, t, w, h, fill):
        q = s.shapes.add_shape(kind, I(l), I(t), I(w), I(h)); q.fill.solid(); q.fill.fore_color.rgb = C[fill]; q.line.fill.background(); q.shadow.inherit = False
        return q

    def glyph(self, s, name, l, t, d, color="navy", pt=1.5):
        """A line icon without a circle."""
        if name not in ICON: self._bad(s, f"no icon called '{name}', used 'chart'"); name = "chart"
        g = s.shapes.add_group_shape(); g.name = f"Icon {name}"; k = d / 24
        for q in ICON[name]:
            if isinstance(q, tuple): x, y, rr = q; e = g.shapes.add_shape(SH.OVAL, I(l + (x - rr) * k), I(t + (y - rr) * k), I(2 * rr * k), I(2 * rr * k))
            else:
                pts = [(int(I(l + x * k)), int(I(t + y * k))) for x, y in q]; b = g.shapes.build_freeform(*pts[0], scale=1.0); b.add_line_segments(pts[1:], close=q[0] == q[-1]); e = b.convert_to_shape()
            e.fill.background(); e.line.color.rgb = C[color]; e.line.width = Pt(pt); e.shadow.inherit = False


    def num(self, s, n, l, t, d=.32): self.shape(s, SH.OVAL, l, t, d, d, "navy"); self.text(s, str(n), l, t, d, d, 12, "white", True, al="c", an="m")

    def light(self, s, color, l, t):
        """Status light with three dots."""
        b = self.shape(s, SH.ROUNDED_RECTANGLE, l, t, .5, .2, "pale"); b.adjustments[0] = .3
        for i, k in enumerate(("red", "amber", "green")): self.shape(s, SH.OVAL, l + .06 + i * .14, t + .05, .1, .1, k if k == color else "off")

    def bullets(self, s, items, l, t, w, h, size=12, gap=6):
        b = self.text(s, items, l, t, w, h, size, gap=gap, indent=.17)
        for g in b.text_frame.paragraphs:
            pp = g._p.get_or_add_pPr(); pp.set("marL", str(int(I(.17)))); pp.set("indent", str(-int(I(.17)))); e = etree.SubElement(pp, qn("a:buClr")); etree.SubElement(e, qn("a:srgbClr")).set("val", H["navy"])
            etree.SubElement(pp, qn("a:buFont")).set("typeface", "Arial"); etree.SubElement(pp, qn("a:buChar")).set("char", "•")

    def panel(self, s, l, w, title, t=PT, h=PH):
        b = self.shape(s, SH.RECTANGLE, l, t, w, h, "white"); b.line.color.rgb = C["edge"]; b.line.width = Pt(.75)
        if l == LX and self._fn: title += " ¹" if self._fn == 1 else " ¹⁻²"
        if _width(title, 14, True) > w - .3: self._bad(s, f"panel title too long: '{title}'")
        self.text(s, title, l + .1, t + .08, w - .2, .36, 14, "navy", True, al="c", an="m"); self.line(s, l + .1, t + .5, l + w - .1, t + .5, "navy", 1.5)

    def takeaways(self, s, items, title="Key takeaways"):
        self.panel(s, RX, RW, title); out = []
        for a, b in items:
            out.append(f"**{a}:** {b}"); k = len(b.split())
            if len(a.split()) > 3: self.tips.append(f"TIP slide {len(self.p.slides)}: label '{a}' should have 2 words")
            if k < 10: self.tips.append(f"TIP slide {len(self.p.slides)}: takeaway '{a}' is thin: say what, how much and why (about 20 words)")
            if k > 26: self.tips.append(f"TIP slide {len(self.p.slides)}: takeaway '{a}' is long ({k} words): about 20 is best")
        size = next((z for z in (14, 13) if sum(_lines(q.replace("**", ""), z, RW - .5) * z * 1.22 / 72 for q in out) + .13 * (len(out) - 1) <= PH - .74), 12); self.bullets(s, out, RX + .15, PT + .64, RW - .28, PH - .7, size, 11 if size > 12 else 8)

    def action(self, s, do, label="What to do", icon="target"):
        """Bottom bar: label | what | value."""
        b = self.shape(s, SH.ROUNDED_RECTANGLE, LX, 5.93, 11.65, .6, "white"); b.adjustments[0] = .18; b.line.color.rgb = C["navy"]; b.line.width = Pt(1.25)
        self.glyph(s, icon, LX + .18, 6.05, .36, "navy", 1.5); self.text(s, label, LX + .68, 5.93, 1.5, .6, 14, "navy", True, an="m"); self.line(s, LX + 2.2, 6.02, LX + 2.2, 6.44, "edge")
        v = do[1] if not isinstance(do, str) and len(do) > 1 else ""; w = _width(v.replace("**", ""), 14, True) + .2 if v else 0
        self.text(s, do if isinstance(do, str) else do[0], LX + 2.38, 5.93, 9.1 - w, .6, 14, an="m")
        if v: self.text(s, v, LX + 11.45 - w, 5.93, w, .6, 14, "navy", True, al="r", an="m")

    def _slide(self, title, tab, source=None, notes=None, extra=None):
        s = self.p.slides.add_slide(self.ly); s.shapes.title.text = title; k = len(title.split()); m = len(self.p.slides)
        if not self._band:      # thin colour band at the bottom, on the layout
            for x, w, c in ((0, 4.4, "blue"), (4.4, 8.933, "navy")): b = self.shape(s, SH.RECTANGLE, x, 7.28, w, .22, c); self.ly.shapes._spTree.append(b._element)
            self._band = True
        if _lines(title, 28, 11.5, False, _L) > 2: self._bad(s, f"title has more than 2 lines, cut words: '{title}'")
        tail = title.rsplit(" ", 1)
        if len(tail) > 1 and _lines(title, 28, 11.5, False, _L) == 2 and _lines(tail[0], 28, 11.5, False, _L) == 1: self.tips.append(f"TIP slide {m}: one word alone on the second line of the title")
        if k > 22: self.tips.append(f"TIP slide {m}: title has {k} words, 12-20 is best")
        if k < 9: self.tips.append(f"TIP slide {m}: title is thin ({k} words): say what we see, the problem and what it means")
        x = .2
        for i, q in enumerate(["Summary"] + self.sec + ["Plan"] + ([extra] if extra else [])):
            on = i == tab or (extra and i == len(self.sec) + 2); w = max(1.35, _width(q, 11, True) + .3); b = self.shape(s, SH.RECTANGLE, x, .06, w, .25, "navy" if on else "pale")
            if not on: b.line.color.rgb = C["line"]; b.line.width = Pt(.5)
            self.text(s, q, x, .06, w, .25, 11, "white" if on else "mid", on, al="c", an="m"); x += w + .05
        foot = []; self._fn = 1 if isinstance(notes, str) else len(notes or [])
        for i, q in enumerate([notes] if isinstance(notes, str) else notes or [], 1): foot.append(f"{i}. {q}")
        if source: foot.append(f"Source: {self.src}, {source}; team analysis")
        if len(foot) > 3: self._bad(s, "maximum 2 footnotes")
        if foot: self.text(s, foot[:3], LX, 6.6, 11.0, .6, 10, "mid", gap=0)
        b = self.text(s, "", 12.0, 6.6, .5, .2, 10, "mid", al="r"); g = b.text_frame.paragraphs[0]._p; e = etree.SubElement(g, qn("a:fld")); e.set("id", "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}"); e.set("type", "slidenum")
        rp = etree.SubElement(e, qn("a:rPr")); rp.set("lang", "en-US"); rp.set("sz", "1000"); etree.SubElement(etree.SubElement(rp, qn("a:solidFill")), qn("a:srgbClr")).set("val", H["mid"]); etree.SubElement(e, qn("a:t")).text = str(m); return s

    # ---------- slides ----------
    def summary(self, title, rows, total, takeaways, decision, source, notes=None, unit="SAR million a year"):
        """SLIDE 1. rows: X, Y, Z = 3 x (what we found, what to do, worth), about 12 words each; worth: '+6'. total: ('Profit', '18', '30').
        With kind="reasons": rows = 3 x (the reason, the proof, one number), and total = (the number that decides, its value today, its value if they follow our answer).
        takeaways: 3 x (label, text), for example problem, answer, effect in the first year. decision: what the client must decide today, one line. unit: unit of the worth column."""
        s = self._slide(title, 0, source, notes); self.panel(s, LX, LW, "Our answer: three reasons" if self.why else "Our recommendation in three parts"); y = PT + .56; cols = ((1.42, 3.35, "Reason"), (4.95, 2.6, "Proof"), (7.7, 1.5, ["Key number"] + ([unit] if unit != "SAR million a year" else []))) if self.why else ((1.42, 3.35, "What we found"), (4.95, 2.6, "What to do"), (7.7, 1.5, ["Worth", unit]))
        for x, w, t in cols: self.text(s, t, x, y, w, .42, 11, "mid", al="c" if x > 7 else "l", an="m", gap=0)
        for i, (a, b, v) in enumerate(rows):
            q = y + .44 + i * .78; self.line(s, LX + .1, q, LX + LW - .1, q, "line", .75); self.num(s, i + 1, LX + .12, q + .23)
            self.text(s, f"**{self.sec[i]}:** {a}", 1.42, q, 3.35, .78, 12, an="m"); self.text(s, b, 4.95, q, 2.65, .78, 12, "navy", True, an="m"); self.text(s, v, 7.7, q, 1.5, .78, 24, "hi", True, al="c", an="m")
        q = y + .44 + 3 * .78; b = self.shape(s, SH.RECTANGLE, LX + .1, q + .05, LW - .2, .6, "soft"); self.text(s, total[0], 1.1, q + .05, 4.5, .6, 14, "navy", True, an="m")
        self.text(s, total[1], 5.6, q + .05, 1.2, .6, 24, "mid", True, al="r", an="m"); self.line(s, 6.98, q + .35, 7.5, q + .35, "navy", 2.25, True); self.text(s, total[2], 7.7, q + .05, 1.5, .6, 28, "hi", True, al="c", an="m")
        self.takeaways(s, takeaways); self.action(s, decision, "Decision today", "check")

    def finding(self, n, title, left_title, left, takeaways, do, source, notes=None):
        """SLIDES 2-4. left_title: topic, years and unit, no opinion: 'One delivery order, 2025 (SAR)'. left: see the top of this file.
        takeaways: 3 x (label of 2 words, about 20 words), same order as the left side. do: (action, value), for example ('Add a SAR 3 fee in all stores', '+SAR 6 million a year').
        With kind="reasons", do = (what this reason means for the decision, key number), for example ('Customers do not want it: only 4 of 20 would buy', '20%')."""
        s = self._slide(title, n, source, notes); self.panel(s, LX, LW, left_title); self._left(s, left); self.takeaways(s, takeaways); self.action(s, do, *(("What it means", "bulb") if self.why else ()))

    def plan(self, title, periods, rows, takeaways, do, source, notes=None, milestones=()):
        """SLIDE 5. periods: 3-4 names. rows: 3-4 x (workstream, who, [(first period 0.., last period, text, 'now' or 'later'), ...]). milestones: 1-3 x (period 0.., text), at the end of that period.
        takeaways: biggest risk, how we manage it, when we pause. do: (the next step, 'when')."""
        s = self._slide(title, len(self.sec) + 1, source, notes); self.panel(s, LX, LW, "Plan: workstreams, owners and milestones"); x0 = LX + 1.95; w = (LW - 2.05) / len(periods); top = PT + .58; m = .34 if milestones else 0; y0 = top + m + .34; h = (PT + PH - .1 - y0) / len(rows)
        for i, q in enumerate(periods): self.text(s, q, x0 + i * w, top + m, w, .3, 12, "navy", True, al="c", an="m"); self.line(s, x0 + i * w, top + m, x0 + i * w, PT + PH - .1, "line", .75)
        spans = []
        for a, t in milestones:
            x = x0 + (a + 1) * w - (.1 if a == len(periods) - 1 else 0); self.line(s, x, top + .3, x, PT + PH - .1, "navy", 1).line.dash_style = DASH.DASH; ww = _width(t, 12, True) + .3; spans.append((x - ww, x + .12) if a == len(periods) - 1 else (x - .12, x + ww))
        spans.sort()
        if any(p[1] > q[0] for p, q in zip(spans, spans[1:])): self._bad(s, "milestone names overlap: use shorter names, or delete one milestone")
        for r, (name, who, bars) in enumerate(rows):
            y = y0 + r * h; self.line(s, LX + .1, y, LX + LW - .1, y, "line", .75); self.text(s, [f"**{name}**", who], LX + .15, y, 1.75, h, 12, "mid", an="m", gap=0)
            for a, b, t, k in bars: q = self.shape(s, SH.PENTAGON, x0 + a * w + .05, y + h * .16, (b - a + 1) * w - .1, h * .68, "hi" if k == "now" else "bar"); q.adjustments[0] = .22; self.text(s, t, x0 + a * w + .13, y + h * .16, (b - a + 1) * w - .36, h * .68, 12, "white" if k == "now" else "navy", k == "now", an="m")
        for a, t in milestones:
            x = x0 + (a + 1) * w - (.1 if a == len(periods) - 1 else 0); end = a == len(periods) - 1; self.shape(s, SH.DIAMOND, x - .1, top + .08, .2, .2, "navy"); self.text(s, t, x - 2.35 if end else x + .15, top + .02, 2.2, .3, 12, "navy", True, al="r" if end else "l", an="m")
        self.takeaways(s, takeaways, "Risk and control"); self.action(s, do, "Next step", "flag")

    def appendix(self, text="How we calculated each finding"):
        s = self.p.slides.add_slide(self.ly); t = s.shapes.title; t.left, t.top, t.width, t.height = I(.85), I(2.4), I(11), I(.9); t.text = "Appendix"; t.text_frame.paragraphs[0].runs[0].font.size = Pt(48); self.text(s, text, .85, 3.35, 11, .4, 18, "mid"); self.line(s, .85, 3.95, 12.5, 3.95, "navy", 1.5)
        for i, k in enumerate(self.sec): self.num(s, i + 1, .85, 4.2 + i * .5); self.text(s, k, 1.35, 4.2 + i * .5, 8, .32, 16, "navy", an="m")

    def backup(self, n, title, rows, assumptions, check, source, notes=None):
        """SLIDES 7-9. rows: 2-4 x (row name, [(number, what it is and its table), '×', (number, what it is), '=', (result, what it is)]). The last number is blue.
        assumptions: 2-3 x (label, text). check: what happens to the answer if the main assumption is wrong, one line."""
        s = self._slide(title, n, source, notes, "Backup"); self.panel(s, LX, LW, "Calculation, step by step"); h = min(1.12, (PH - .6) / len(rows))
        for r, (name, terms) in enumerate(rows):
            y = PT + .55 + r * h
            if r: self.line(s, LX + .1, y, LX + LW - .1, y, "line", .75)
            self.num(s, r + 1, LX + .13, y + h / 2 - .16); self.text(s, name, LX + .55, y, 1.5, h, 12, "navy", True, an="m"); k = [t for t in terms if not isinstance(t, str)]; w = (LW - 2.2 - .3 * (len(k) - 1)) / len(k); x = LX + 2.1; q = y + (h - .78) / 2
            for j, t in enumerate(terms):
                if isinstance(t, str): self.text(s, t, x, q, .3, .4, 18, "mid", al="c", an="m"); x += .3
                else: last = j == len(terms) - 1; self.text(s, t[0], x, q, w, .4, 20 if len(k) < 5 else 18, "hi" if last else "ink", last, al="c", an="m"); self.text(s, t[1], x + .04, q + .4, w - .08, .4, 11, "mid", al="c"); x += w
        self.takeaways(s, assumptions, "Key assumptions"); self.action(s, check, "If we are wrong", "alert")

    # ---------- left side ----------
    def _left(self, s, left):
        l, t, w, h = LX + .15, PT + .6, LW - .3, PH - .68; kind, *a = left
        if kind in ("waterfall", "bars", "stacked", "grouped", "lines"): return self._chart(s, kind, a[0], l, t, w, h, **(a[1] if len(a) > 1 else {}))
        f = getattr(self, "_" + kind, None)
        if kind not in ("table", "compare", "matrix", "tree", "process", "columns"): raise ValueError(f"unknown left side '{kind}', see the top of slide_kit.py")
        f(s, l, t, w, h, *a)

    def _table(self, s, l, t, w, h, cols, rows, opts=None):
        o = opts or {}; n, m = len(rows), len(cols); wd = o.get("widths") or [1.9] + [1] * (m - 1); wd = [w * q / sum(wd) for q in wd]; hh = .5 if any(_lines(c, 12, wd[j] - .15, True) > 1 for j, c in enumerate(cols)) else .34; rh = min(.9, (h - hh) / n)
        g = s.shapes.add_table(n + 1, m, I(l), I(t), I(w), I(hh + rh * n)); tb = g.table; pr = tb._tbl.tblPr; pr.set("bandRow", "0"); pr.set("firstRow", "1"); pr.find(qn("a:tableStyleId")).text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
        for j in range(m): tb.columns[j].width = I(wd[j])
        nums = [float(re.sub(r"[^0-9.]", "", str(c))) * (-1 if str(c)[:1] in "-−(" else 1) for r in rows for c in r[1:] if not isinstance(c, tuple) and re.search(r"\d", str(c))] if o.get("heat") else [0]; lo, hi = min(nums), max(nums); y = t + hh
        for i in range(n + 1):
            tb.rows[i].height = I(rh if i else hh)
            for j in range(m):
                raw = rows[i - 1][j] if i else cols[j]; st = raw[0] if isinstance(raw, tuple) else None; tx = str(raw[1] if st else raw); c = tb.cell(i, j); c.vertical_anchor = M.MIDDLE; c.margin_left = I(.62 if st else .07); c.margin_right = I(.07); c.margin_top = c.margin_bottom = 0; f = c.text_frame; f.word_wrap = True; p = f.paragraphs[0]; left = j == 0 or st or any(len(str(r[j][1] if isinstance(r[j], tuple) else r[j])) > 16 for r in rows); p.alignment = A.LEFT if left else A.CENTER
                bold = i == 0 or j == 0 or (o.get("total") and i == n) or i - 1 == o.get("highlight", -9)
                for k, part in enumerate(tx.split("**")):
                    if part: u = p.add_run(); u.text = part; u.font.size = Pt(12); u.font.name = FONT; u.font.bold = bool(bold or k % 2); u.font.color.rgb = C["navy" if bold or k % 2 else "ink"]
                if _lines(tx.replace("**", ""), 12, wd[j] - (.7 if st else .15), bool(bold)) * .203 > (rh if i else hh) + .02: self._bad(s, f"table cell too long: '{tx[:40]}'")
                if i and o.get("heat") and j and not st and re.search(r"\d", tx): v = float(re.sub(r"[^0-9.]", "", tx)) * (-1 if tx[:1] in "-−(" else 1); z = (v - lo) / ((hi - lo) or 1); z = 1 - z if o["heat"] == "low" else z; c.fill.solid(); c.fill.fore_color.rgb = C[("h1", "h2", "h3", "h4", "h5")[min(4, int(z * 5))]]
                elif i - 1 == o.get("highlight", -9) and i: c.fill.solid(); c.fill.fore_color.rgb = C["soft"]
                else: c.fill.background()
                tp = c._tc.get_or_add_tcPr(); ln = etree.Element(qn("a:lnB")); ln.set("w", str(int(Pt(1.25 if i == 0 or (o.get("total") and i == n - 1) else .5)))); etree.SubElement(etree.SubElement(ln, qn("a:solidFill")), qn("a:srgbClr")).set("val", H["navy" if i == 0 or (o.get("total") and i == n - 1) else "line"]); tp.insert(0, ln)
                if st: self.light(s, st, l + sum(wd[:j]) + .06, y + (i - 1) * rh + rh / 2 - .1)

    def _compare(self, s, l, t, w, h, names, rows, highlight=None):
        highlight = highlight.get("highlight") if isinstance(highlight, dict) else highlight
        a, b, c = l + .1, l + w * .46, l + w * .75; cw = w * .23; st = (h - .5) / len(rows)
        self.text(s, names[0], b, t, cw, .4, 14, "mid", True, al="c", an="m"); q = self.shape(s, SH.RECTANGLE, c, t, cw, h, "soft"); self.text(s, names[1], c, t, cw, .4, 14, "navy", True, al="c", an="m")
        for i, (m, x, y) in enumerate(rows): z = t + .45 + i * st; self.line(s, l, z, l + w, z, "line", .75); on = i == highlight; self.text(s, m, a, z, w * .43, st, 14, "navy" if on else "ink", on, an="m"); self.text(s, x, b, z, cw, st, 20, "mid", True, al="c", an="m"); self.line(s, b + cw + .06, z + st / 2, c - .08, z + st / 2, "navy", 1.75, True) if x != y else None; self.text(s, y, c, z, cw, st, 24 if on else 20, "hi" if x != y else "mid", True, al="c", an="m")

    def _matrix(self, s, l, t, w, h, names, options):
        x0, ch = l + 1.15, (h - .55) / 3; cw = (w - 1.2) / 3; tv = self.text(s, names[0], l - 1.3, t + h / 2 - .4, 2.9, .25, 12, "navy", True, al="c", an="m"); tv.rotation = -90
        for r in (3, 2, 1):
            y = t + (3 - r) * ch; self.text(s, ("Low", "Medium", "High")[r - 1], l + .32, y, .75, ch, 12, "mid", al="r", an="m")
            for c in (1, 2, 3):
                x = x0 + (c - 1) * cw; z = r + c; b = self.shape(s, SH.RECTANGLE, x, y, cw - .05, ch - .05, "bar" if z >= 5 else "soft" if z == 4 else "pale"); here = [o[0] for o in options if o[1] == r and o[2] == c]
                self.text(s, "Do now" if z >= 5 else "Plan later" if (r, c) == (3, 1) else "Test first" if z == 4 else "Not now", x + .08, y + .04, cw - .2, .22, 11, "navy" if z >= 5 else "mid")
                if len(here) > 2: self._bad(s, "more than 2 options in one cell of the matrix")
                if here: self.text(s, here, x + .08, y + .27, cw - .2, ch - .33, 12, "navy", True, gap=1)
        for c in (1, 2, 3): self.text(s, ("Low", "Medium", "High")[c - 1], x0 + (c - 1) * cw, t + h - .52, cw, .22, 12, "mid", al="c")
        self.text(s, names[1], x0, t + h - .29, 3 * cw, .25, 12, "navy", True, al="c")

    def _tree(self, s, l, t, w, h, root, branches, highlight=None):
        bw = 2.2; xs = (l, l + (w - bw) / 2, l + w - bw); hl = [highlight] if isinstance(highlight, str) else list(highlight or []); n = sum(max(1, len(b[2]) if len(b) > 2 else 1) for b in branches); st = h / n; bh = min(.72, st - .1); y = t
        def box(x, yc, name, val): on = name in hl; b = self.shape(s, SH.RECTANGLE, x, yc - bh / 2, bw, bh, "hi" if on else "soft"); self.text(s, name, x + .1, yc - bh / 2, bw - 1.05, bh, 12, "white" if on else "ink", on, an="m"); self.text(s, str(val), x + bw - .95, yc - bh / 2, .87, bh, 16 if _width(str(val), 16, True) < .85 else 12, "white" if on else "navy", True, al="r", an="m")
        def join(x1, y1, x2, y2): m = (x1 + x2) / 2; self.line(s, x1, y1, m, y1, "edge"); self.line(s, m, y1, m, y2, "edge"); self.line(s, m, y2, x2, y2, "edge")
        for q in branches:
            leaves = list(q[2]) if len(q) > 2 else []; k = max(1, len(leaves)); yc = y + k * st / 2; join(xs[0] + bw, t + h / 2, xs[1], yc)
            for i, z in enumerate(leaves): yy = y + (i + .5) * st; join(xs[1] + bw, yc, xs[2], yy); box(xs[2], yy, *z[:2])
            box(xs[1], yc, *q[:2]); y += k * st
        box(xs[0], t + h / 2, *root[:2])

    def _process(self, s, l, t, w, h, steps, highlight=None):
        n = len(steps); cw = w / n; big = any(q[1] for q in steps)
        for i, (name, val, it) in enumerate(steps):
            x = l + i * cw; on = i == highlight; b = self.shape(s, SH.PENTAGON if i == 0 else SH.CHEVRON, x, t, cw + .06, .62, "hi" if on else "bar"); b.adjustments[0] = .22; self.text(s, name, x + (.1 if i == 0 else .22), t, cw - (.28 if i == 0 else .38), .62, 12, "white" if on else "navy", True, al="c", an="m")
            if on: self.shape(s, SH.RECTANGLE, x + .03, t + .72, cw - .1, h - .72, "soft")
            if val: self.text(s, val, x + .05, t + .8, cw - .14, .42, 20, "hi" if on else "ink", True, al="c", an="m")
            self.bullets(s, it, x + .12, t + (1.32 if big else .9), cw - .26, h - (1.36 if big else .95), 12, 5)

    def _columns(self, s, l, t, w, h, cols, arrows=False):
        n = len(cols); gap = .34 if arrows else .18; cw = (w - gap * (n - 1)) / n
        for i, (name, ic, it) in enumerate(cols):
            x = l + i * (cw + gap); self.shape(s, SH.RECTANGLE, x, t, cw, .46, "soft"); q = .5 if ic else .1
            if ic: self.glyph(s, ic, x + .1, t + .08, .3, "navy", 1.5)
            self.text(s, name, x + q, t, cw - q - .05, .46, 14, "navy", True, an="m"); self.bullets(s, it, x + .08, t + .62, cw - .16, h - .64, 14 if n < 4 else 12, 12)
            if arrows and i < n - 1: self.line(s, x + cw + .05, t + .23, x + cw + gap - .05, t + .23, "navy", 2, True)

    # ---------- charts (real PowerPoint charts) ----------
    def _inner(self, ch, x, y, w, h):
        pa = ch._chartSpace.chart.plotArea; lay = pa.find(qn("c:layout"))
        if lay is None: lay = etree.Element(qn("c:layout")); pa.insert(0, lay)
        for e in list(lay): lay.remove(e)
        ml = etree.SubElement(lay, qn("c:manualLayout"))
        for k, v in (("layoutTarget", "inner"), ("xMode", "edge"), ("yMode", "edge"), ("x", x), ("y", y), ("w", w), ("h", h)): etree.SubElement(ml, qn("c:" + k)).set("val", str(v))

    def _chart(self, s, kind, data, l, t, w, h, highlight=None, decimals=0, horizontal=False, gap=None, benchmark=None, note=None, row=None, line=None, fs=12):
        l0, w0 = l, w; head = 0
        multi = kind in ("stacked", "grouped"); m = len(data[0]) if kind in ("stacked", "grouped", "lines") else len(data)
        if multi or line: head = .3
        rowy = t + head
        if row: t, h = t + head + .56, h - head - .56
        else: t, h = t + head, h - head
        fmt = "#,##0" + ("." + "0" * decimals if decimals else ""); cd = CategoryChartData(); n = len(data)
        if kind == "waterfall":
            cats = [a for a, _ in data]; run = 0; lo, hi = [], []
            for i, (_, v) in enumerate(data):
                a, b = (0, v) if i in (0, n - 1) else (run, run + v); lo.append(min(a, b)); hi.append(max(a, b))
                if i == n - 1 and abs(run - v) > .51 * 10 ** -decimals: self._bad(s, f"waterfall does not add up: {run:g} is not {v:g}")
                run = b if i else v
            series = [("Base", [a if a > 0 else b if b < 0 else 0 for a, b in zip(lo, hi)]), ("Up", [max(b, 0) - max(a, 0) for a, b in zip(lo, hi)]), ("Down", [min(a, 0) - min(b, 0) for a, b in zip(lo, hi)])]
            typ = X.COLUMN_STACKED; mx, mn = max(hi), min(lo)
        elif kind == "bars":
            cats = [a for a, _ in data]; v = [b for _, b in data]; series = [("Value", v)]; typ = X.BAR_CLUSTERED if horizontal else X.COLUMN_CLUSTERED; mx, mn = max(v + [0]), min(v + [0])
        else:
            cats, series = data; n = len(cats); typ = dict(stacked=X.COLUMN_STACKED, grouped=X.COLUMN_CLUSTERED, lines=X.LINE)[kind]
            tot = [sum(v[i] for _, v in series) for i in range(n)]; allv = [q for _, v in series for q in v]; mx, mn = (max(tot) if kind == "stacked" else max(allv)), min(0, min(allv))
        cd.categories = cats
        for name, v in series: cd.add_series(name, v)
        ch = s.shapes.add_chart(typ, I(l), I(t), I(w), I(h), cd).chart; ch.has_title = ch.has_legend = False; ch.font.size = Pt(12); ch.font.name = FONT; ch.font.color.rgb = C["ink"]
        va, ca = ch.value_axis, ch.category_axis; va.visible = va.has_major_gridlines = False; rng = mx - mn; mx += rng * ((.3 if kind == "stacked" else .22) if gap else .14)
        if line: mx = max(mx, max(line[1]) + rng * .16)
        if note and not horizontal:
            a, b = max(0, note[0] - (note[1] - note[0] < 2)), min(n, note[1] + 1 + (note[1] - note[0] < 2)); pk = [q for _, v in series for q in v[a:b]] if kind in ("grouped", "lines") else tot[a:b] if kind == "stacked" else [v for _, v in data[a:b]] if kind == "bars" else hi[a:b]
            pk = max(list(pk) + (list(line[1][a:b]) if line else []) + ([benchmark[0]] if benchmark else [])); room = .92 / (h - .55)
            if room < .9: mx = max(mx, mn + (pk - mn) / (1 - room))
        mx += 0; mn -= rng * (.14 if kind == "waterfall" else .12) if mn < 0 else 0
        va.maximum_scale, va.minimum_scale = mx, mn; ca.major_tick_mark = TM.NONE; ca.format.line.color.rgb = C["line"]; ca.tick_label_position = TL.LOW; ca.tick_labels.font.size = Pt(12); bp = ca._element.find(qn("c:txPr")).find(qn("a:bodyPr")); bp.set("rot", "0"); bp.set("vert", "horz")
        right = 1.7 if kind == "lines" else 0; two = not horizontal and any(_width(str(c), 12, False) > (w - right) / n * .9 for c in cats);
        if two and any(_width(q, 12, False) > (w - right) / n for c in cats for q in str(c).split()): self._bad(s, "labels under the bars are too long: use shorter words or horizontal=True")
        fx, fy, fw, fh = (.30 if horizontal else 0, .02, (.66 if horizontal else 1 - right / w), .96 if horizontal else 1 - (.52 if two else .31) / h - .02)
        self._inner(ch, fx, fy, fw, fh)
        Y = lambda v: t + h * (fy + fh * (1 - (v - mn) / (mx - mn))); slot = w * fw / n; XC = lambda i: l + w * fx + slot * (i + .5); pl = ch.plots[0]
        if two:
            ca.tick_label_position = TL.NONE
            for i, c in enumerate(cats): self.text(s, str(c), XC(i) - slot / 2 + .03, t + h * (fy + fh) + .07, slot - .06, .44, 12, al="c")
        def paint(o, k):
            o.format.fill.solid(); o.format.fill.fore_color.rgb = C[k]
            if hasattr(o, "_ser"):      # one bar: keep its colour when the value is negative
                for d in o._ser.findall(qn("c:dPt")):
                    if d.find(qn("c:idx")).get("val") == str(o._idx):
                        v = d.find(qn("c:invertIfNegative"))
                        if v is None: v = etree.Element(qn("c:invertIfNegative")); d.find(qn("c:idx")).addnext(v)
                        v.set("val", "0")
            elif hasattr(o, "invert_if_negative"): o.invert_if_negative = False
        def label(o, size, color, bold, pos, f, txt=None):
            dl = o.data_label if hasattr(o, "data_label") else o.data_labels
            if txt:
                tf = dl.text_frame; tf.text = txt; fo = tf.paragraphs[0].runs[0].font
            else: fo = dl.font
            fo.size = Pt(size); fo.bold = bold; fo.color.rgb = C[color]; fo.name = FONT; dl.position = pos
            if hasattr(dl, "_dLbl") and not txt:
                d = dl._dLbl; z = etree.Element(qn("c:numFmt")); z.set("formatCode", f); z.set("sourceLinked", "0"); [e for e in d if e.tag in (qn("c:spPr"), qn("c:txPr"))][0].addprevious(z)
        if kind == "waterfall":
            pl.gap_width = 45; pl.overlap = 100; pl.series[0].format.fill.background(); bw = slot / 1.45
            for i, (_, v) in enumerate(data):
                end = i in (0, n - 1); col = "hi" if i == highlight else "total" if end else "bar"; up, dn = series[1][1][i], series[2][1][i]
                for k in (1, 2): paint(pl.series[k].points[i], col)
                big = pl.series[1 if up >= abs(dn) else 2].points[i]; tall = max(up, abs(dn)) / (mx - mn) * h * fh > .3
                sign = "" if end else "+" if v > 0 else "−"; both = up > 1e-9 and abs(dn) > 1e-9; neg = end and v < 0
                if (i == highlight and not tall or not end and max(up, abs(dn)) / (mx - mn) * h * fh < .21) and not both:
                    low = v < 0 and lo[i] < 0; self.text(s, f"{sign or ('−' if neg else '')}{abs(v):,.{decimals}f}", XC(i) - slot / 2, Y(lo[i]) + .02 if low else Y(hi[i]) - .27, slot, .25, fs + 2 if i == highlight else fs, "hi" if i == highlight else "ink", True, al="c", an="m"); continue
                label(big, fs + 4 if i == highlight and tall else fs, "white" if col in ("total", "hi") and (tall or max(up, abs(dn)) / (mx - mn) * h * fh > .17) else "ink", True, LP.CENTER, f'"{sign}"{fmt};"{"−" if neg else sign}"{fmt}', f"{sign}{abs(v):,.{decimals}f}" if both else None)
            run = data[0][1]
            for i in range(n - 1):
                if i: run += data[i][1]
                self.line(s, XC(i) + bw / 2, Y(run), XC(i + 1) - bw / 2, Y(run), "total", .75)
        elif kind == "bars":
            pl.gap_width = 55; pl.has_data_labels = True; hit = lambda i: bool(benchmark) and not horizontal and data[i][1] >= 0 and -.05 < Y(data[i][1]) - Y(benchmark[0]) < .42
            if horizontal: ca.reverse_order = True
            for i in range(n): paint(pl.series[0].points[i], "hi" if i == highlight else "bar"); label(pl.series[0].points[i], fs + 4 if i == highlight else fs, ("white" if i == highlight else "ink") if hit(i) else "hi" if i == highlight else "ink", i == highlight, LP.INSIDE_END if hit(i) else LP.OUTSIDE_END, f'{fmt};"−"{fmt}')
            pl.series[0].invert_if_negative = False
        else:
            shades = ["total", "bar", "line", "mid"] if kind == "stacked" else ["bar", "total", "line", "mid"]; hl = (-1 if kind == "stacked" else len(series) - 1) if highlight is None else highlight; ends = []; acc = 0
            if kind != "lines": pl.gap_width = 50
            if kind == "stacked": pl.overlap = 100
            for k, (name, v) in enumerate(series):
                col = "hi" if k == hl else shades[(k if k < hl or hl < 0 else k - 1) % 4]; sr = pl.series[k]
                if kind == "lines":
                    sr.smooth = False; sr.format.line.color.rgb = C[col]; sr.format.line.width = Pt(3.5 if k == hl else 2); sr.marker.style = MK.NONE
                    if k == hl: label(sr.points[0], 12, "hi", True, LP.ABOVE, fmt)
                    ends.append([Y(v[-1]), f"{v[-1]:,.{decimals}f}  {name}", k == hl])
                else:
                    paint(sr, col); dl = sr.data_labels; dl.show_value = not line; few = .2 / (h * fh) * (mx - mn); sf = f'[<{few:.6g}]"";{fmt}' if kind == "stacked" else fmt; dl.number_format = sf; dl.number_format_is_linked = False; line or label(sr, fs, "white" if col in ("total", "mid", "hi") and kind == "stacked" else "ink", k == hl, LP.CENTER if kind == "stacked" else LP.OUTSIDE_END, fmt)
                    ends.append([Y(acc + v[-1] / 2) if kind == "stacked" else t + .3 + k * .35, name, k == hl]); acc += v[-1]
            if kind == "stacked":
                for i in range(n): self.text(s, f"{tot[i]:,.{decimals}f}", XC(i) - .6, Y(tot[i]) - .26, 1.2, .24, 12, "ink", True, al="c") if not line else None
            if kind == "lines":
                ends.sort(); last = -9
                for y, name, on in ends: y = max(y, last + .24); last = y; self.text(s, name, l + w * fw + .1, y - .12, right - .1, .24, 12, "hi" if on else "ink", on, an="m")
        if multi or line:
            x = l0; y = rowy - head
            for k, name in enumerate([q for q, _ in series] if multi else []):
                self.shape(s, SH.RECTANGLE, x, y + .07, .2, .13, "hi" if k == hl else shades[(k if k < hl or hl < 0 else k - 1) % 4]); ww = _width(name, 11, False) + .1; self.text(s, name, x + .26, y, ww, .27, 11, an="m"); x += ww + .45
            if line: self.line(s, x, y + .135, x + .3, y + .135, "deep", 2.5); self.text(s, line[0], x + .38, y, 3, .27, 11, an="m")
        if row:
            self.text(s, row[0], l0, rowy, w0, .24, 11, "mid", al="r", an="m")
            for i, q in enumerate(row[1]): self.text(s, str(q), XC(i) - slot / 2, rowy + .25, slot, .26, 12, ("red", "green")[(str(q)[:1] == "+") != (len(row) > 2)] if str(q)[:1] in "(−-+" else "navy", True, al="c", an="m")
            if len(row[1]) != n: self._bad(s, "row needs one value for each bar")
        if line:
            for i in range(n - 1): self.line(s, XC(i), Y(line[1][i]), XC(i + 1), Y(line[1][i + 1]), "deep", 2.75)
            tops = tot if kind == "stacked" else [b for _, b in data] if kind == "bars" else [max(v[k] for _, v in series) for k in range(n)]
            def tag(txt, i, y, c): ww = _width(txt, 12, True) + .06; b = self.text(s, txt, XC(i) - ww / 2, y, ww, .2, 12, c, True, al="c", an="m"); b.fill.solid(); b.fill.fore_color.rgb = C["white"]
            if kind == "stacked":
                for i in range(n): tag(f"{tot[i]:,.{decimals}f}", i, Y(tot[i]) - (.48 if 0 < Y(tot[i]) - Y(line[1][i]) < .16 else .26), "ink")
            for i in (line[2] if len(line) > 2 else (n - 1,)): y = Y(line[1][i]); tag(f"{line[1][i]:,.{decimals}f}", i, y + .07 if -.05 < y - Y(tops[i]) < .5 else y - .29, "deep")
        if benchmark:
            v, txt = benchmark; ww = _width(txt, 12, True) + .12
            if horizontal: x = l + w * (fx + fw * (v - mn) / (mx - mn)); q = self.line(s, x, t, x, t + h - .05, "mid", 1.5); self.text(s, txt, min(x + .08, l + w - ww), t + h - .33, ww, .28, 12, "mid", True, an="m")
            else: e = l + w * fw; y = Y(v); q = self.line(s, l, y, e, y, "mid", 1.5); left = kind != "bars"; self.text(s, txt, l + .05 if left else e - ww, y - .27, ww, .25, 12, "mid", True, al="l" if left else "r", an="m")
            q.line.dash_style = DASH.DASH
        if note and horizontal: self._bad(s, "note needs vertical bars, so it was left out"); note = None
        if note:
            i, j, txt = note; tops = tot if kind == "stacked" else [b if kind == "bars" else max(hi[k], 0) for k, (_, b) in enumerate(data)] if kind != "grouped" and kind != "lines" else [max(v[k] for _, v in series) for k in range(n)]
            x1, x2 = XC(i) - slot * .46, XC(j) + slot * .46
            if x2 - x1 < 2.0: mid = min(max((x1 + x2) / 2, l + 1.0), l + w * fw - 1.0); x1, x2 = mid - 1.0, mid + 1.0
            under = [k for k in range(n) if XC(k) + slot * .33 > x1 and XC(k) - slot * .33 < x2]; hh = .48; y = Y(max([max(tops[k], 0) for k in under] + ([max(line[1][k] for k in under)] if line else []))) - .34 - hh
            if benchmark and y + hh > Y(benchmark[0]) - .3 and y < Y(benchmark[0]) + .05: y = Y(benchmark[0]) - .34 - hh
            if y < t - .02: self._bad(s, "no space above the bars for the note: choose shorter bars or delete the note")
            b = self.shape(s, SH.RECTANGLE, x1, y, x2 - x1, hh, "white"); b.line.color.rgb = C["deep"]; b.line.width = Pt(1); b.line.dash_style = DASH.DASH; self.text(s, txt, x1 + .06, y, x2 - x1 - .12, hh, 12, "navy", al="c", an="m")
        if gap:
            i, j, txt = gap; top = Y(mx) + .12
            vals = [b for _, b in data] if kind in ("bars", "waterfall") else tot if kind == "stacked" else [max(v[q] for _, v in series) for q in range(n)]
            for q in (i, j): self.line(s, XC(q), top, XC(q), Y(max(vals[q], 0)) - (.1 if kind == "waterfall" else .42), "total", 1, q == j)
            self.line(s, XC(i), top, XC(j), top, "total", 1); ww = _width(txt, 14, True) + .25; b = self.text(s, txt, (XC(i) + XC(j) - ww) / 2, top - .14, ww, .28, 14, "hi", True, al="c", an="m"); b.fill.solid(); b.fill.fore_color.rgb = C["white"]

    def save(self, path, check_count=True):
        if check_count and len(self.p.slides) != 9: self.warn.append(f"{len(self.p.slides)} slides, expected 9 (5 main, Appendix, 3 backups)")
        c = self.p.core_properties; c.author = c.last_modified_by = ""; c.title = self.p.slides[0].shapes.title.text if len(self.p.slides) else ""; self.p.save(path)
        try: sys.stdout.reconfigure(encoding="utf-8")
        except Exception: pass
        print("\n".join(self.tips)) if self.tips else None; print("\n".join("CHECK " + w for w in self.warn) or "CHECK: all texts fit, all waterfalls add up"); print("saved", path)


if __name__ == "__main__":  # python slide_kit.py prints the guide and every function
    import inspect
    sys.stdout.reconfigure(encoding="utf-8"); print(__doc__)
    for n, f in vars(Deck).items():
        if callable(f) and f.__doc__ and not n.startswith("_"): print(n + str(inspect.signature(f)) + "\n    " + f.__doc__ + "\n")
