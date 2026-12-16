"""Slide kit, version 4: consulting frameworks in navy, teal and gold. Needs python-pptx. All sizes in inches.

    from slide_kit import Deck
    d = Deck(sections=["Delivery", "Stores", "Prices"], icons=["truck", "store", "tag"])   # short names of X, Y, Z
    d.summary(...)                                  # slide 1
    d.insight(1, ...); d.evidence(2, ...); ...      # slides 2-4: choose one framework for each finding
    d.roadmap(...)  or  d.timeline(...)             # slide 5
    d.appendix(); d.backup(1, ...); d.backup(2, ...); d.backup(3, ...)
    d.save("slides.pptx")                           # prints CHECK warnings (fix all) and TIPs (fix if easy), by cutting words

FRAMEWORK MENU (first argument n = which finding it belongs to, not for summary, roadmap, timeline and appendix; "sub" = one teal line under the title that says what the slide shows;
                source = only "Tables 1, 2", the kit adds the other words)
    insight        (chart) one number proves the finding: insight > evidence > implication > recommendation
    evidence       (chart) the chart is the story: big chart, benchmark line, callout, key points
    problem        explain cause and effect: problem > implication > response
    before_after   show the gain in numbers: before, what we change, after, impact
    today_future   change of business model or organisation
    matrix         choose between options: impact against ease, 3 x 3
    heatmap        compare many units on many criteria
    scorecard      follow KPIs against targets, with traffic lights
    decision       ask the board to decide
    flow           a process, and the step that must change
    layers         who does what: operating model
    curve          (chart) the path from today to the target, step by step
    roadmap        phases with activities, gates and owners
    timeline       work in parallel, with milestones

ICONS: alert bulb calendar chart check clock doc down factory flag gear info link money people phone right scale search shield store tag target truck up
CHARTS: ('waterfall', [(label, value), ...], opts) first and last are totals, the rest are changes
        ('bars', [(label, value), ...], opts)      horizontal=True for long labels, benchmark=(value, 'Average 0.95'), callout=(bar index, 'short text') on vertical bars only
        ('stacked' / 'grouped' / 'lines', (labels, [(series name, [values]), ...]), opts)
  opts: highlight=index of the bar or series in teal, decimals=0, gap=(i, j, '+12 million') arrow from bar i to bar j
Use **double stars** inside body text to make words bold and coloured. Short phrases only.
"""
import sys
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

FONT = "Calibri"
H = dict(navy="0A1D37", petrol="0B4F66", teal="00838A", aqua="7FD6D8", gold="B8891B", sun="F4CF65", ink="1C2B40", mid="5A6776", bar="BFD3DB", total="56677B", line="C5CED6",
         soft="F2F5F8", mint="E4F2F3", cream="FBF4E1", later="BFE0E3", pale="D5E3EA", white="FFFFFF", card="FAFBFD", edge="D3DCE5",
         red="B3261E", rose="FCEDEB", redline="EBC3BF", goldline="E6D196", goldtext="8A6A0F", green="11705A", leaf="EAF5F0", greenline="B5D9CB", amber="E09F1F", h1="F08A7A", h2="F7BE7E", h3="FBE08F", h4="CFE3A0", h5="93CFA0")
C = {k: RGBColor.from_string(v) for k, v in H.items()}
_W = ">DHNN[Y=BBNN?B?GNNNNNNNNNN@@NNNLfSQPUMLVU?COIcWXOXQLMVReOMLBGBNNAMPIPNBLP>>K>`PPPPEGDPK[JKHCLCN"; _B = ">DJNN\\Z>CCNN?B@JNNNNNNNNNNAANNNLfTRPVMLVV@DQIdXYPYRLNWSfQOMCJCNNBNPIPNCLP??M?aPPPPEHEPL]LLHEMEN"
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

def _width(text, size, bold):
    t = _B if bold else _W
    return sum((ord(t[ord(c) - 32]) - 48) / 60 if 32 <= ord(c) < 127 else .6 for c in text) * size / 72

class Deck:
    def __init__(self, sections, icons=("chart", "target", "money"), source="Case document"):
        self.sec, self.ico, self.src, self.warn, self.tips = list(sections), list(icons), source, [], []
        p = self.p = Presentation(); p.slide_width, p.slide_height = I(13.333), I(7.5)
        for ly in list(p.slide_layouts):
            if ly.name != "Title Only": p.slide_layouts.remove(ly)
        self.ly = p.slide_layouts[0]
        part = [r.target_part for r in p.slide_master.part.rels.values() if r.reltype.endswith("/theme")][0]
        x = etree.fromstring(part.blob); ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        for f in x.findall(".//a:latin", ns): f.set("typeface", FONT)
        for i, k in enumerate(["teal", "bar", "total", "navy", "gold", "petrol"], 1):
            a = x.find(f".//a:accent{i}", ns)
            for e in list(a): a.remove(e)
            etree.SubElement(a, qn("a:srgbClr")).set("val", H[k])
        part._blob = etree.tostring(x, xml_declaration=True, encoding="UTF-8", standalone=True)
        for o in (p.slide_master, self.ly):
            for s in list(o.placeholders):
                if str(s.placeholder_format.type).startswith("TITLE"):
                    s.left, s.top, s.width, s.height = I(.5), I(.16), I(9.95), I(.54)
                    f = s.text_frame; f.margin_left = f.margin_right = f.margin_top = f.margin_bottom = 0; f.vertical_anchor = M.MIDDLE
                elif not str(s.placeholder_format.type).startswith("BODY"): s._element.getparent().remove(s._element)
        l1 = p.slide_master._element.find(".//" + qn("p:titleStyle") + "/" + qn("a:lvl1pPr")); l1.set("algn", "l")
        r = l1.find(qn("a:defRPr")); r.set("sz", "2800"); r.set("b", "1"); fl = r.find(qn("a:solidFill"))
        for e in list(fl): fl.remove(e)
        etree.SubElement(fl, qn("a:srgbClr")).set("val", H["white"])

    # ---------- small helpers ----------
    def text(self, s, t, l, tp, w, h, size=14, color="ink", bold=False, al="l", an="t", accent="teal", gap=4, indent=0):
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

    # ---------- elements ----------
    def card(self, s, l, t, w, h, fill="card", edge="edge", dash=False):
        q = self.shape(s, SH.ROUNDED_RECTANGLE, l, t, w, h, fill); q.adjustments[0] = min(.06 / min(w, h), .5)
        if edge: q.line.color.rgb = C[edge]; q.line.width = Pt(1)
        if edge and dash: q.line.dash_style = DASH.DASH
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

    def icon(self, s, name, l, t, d, fill="navy", color="white"):
        """A line icon in a filled circle."""
        self.shape(s, SH.OVAL, l, t, d, d, fill); self.glyph(s, name, l + d * .23, t + d * .23, d * .54, color, 1.5 if d < .55 else 2)

    def num(self, s, n, l, t, d=.36, fill="navy"):
        self.shape(s, SH.OVAL, l, t, d, d, fill); self.text(s, str(n), l, t, d, d, 14 if d < .45 else 18, "white", True, al="c", an="m")

    def state(self, s, kind, l, t, d=.42):
        """kind: 'yes' (gold check), 'maybe' (teal wave), 'no' (grey cross)."""
        col, g = dict(yes=("gold", "tick"), maybe=("teal", "wave"), no=("mid", "cross"))[kind]
        q = self.shape(s, SH.OVAL, l, t, d, d, "white"); q.line.color.rgb = C[col]; q.line.width = Pt(1.75); self.glyph(s, g, l + d * .22, t + d * .22, d * .56, col, 2)

    def caps(self, s, t, l, tp, w, h=.3, size=14, color="navy", al="l"): self.text(s, t.upper(), l, tp, w, h, size, color, True, al=al, an="m")

    def bar(self, s, l, t, w, h, title):
        """Navy header bar of a panel."""
        self.shape(s, SH.RECTANGLE, l, t, w, h, "navy"); self.caps(s, title, l + .15, t, w - .3, h, 14, "white")

    def side(self, s, l, t, w, h, title, items):
        """Panel with a navy header. items: 1-5 x (icon, heading, short text)."""
        self.card(s, l, t, w, h); self.bar(s, l, t, w, .4, title); step = (h - .5) / len(items)
        for i, (ic, a, b) in enumerate(items):
            y = t + .5 + i * step
            if i: self.line(s, l + .15, y, l + w - .15, y, "edge")
            self.glyph(s, ic, l + .18, y + .14, .38, "teal"); self.text(s, a, l + .72, y + .08, w - .85, .27, 14, "navy", True); self.text(s, b, l + .72, y + .35, w - .85, step - .38, 14)

    def strip(self, s, t, h, tag, icon, items):
        """Bottom strip: navy tag on the left, then 2-4 x (icon, heading, short text)."""
        self.card(s, .5, t, 12.33, h); self.shape(s, SH.RECTANGLE, .5, t, 2.1, h, "navy"); self.glyph(s, icon, .66, t + h / 2 - .22, .44, "aqua"); self.text(s, tag.upper(), 1.24, t, 1.32, h, 14, "white", True, an="m")
        w = 10.1 / len(items)
        for i, (ic, a, b) in enumerate(items):
            x = 2.75 + i * w
            if i: self.line(s, x - .08, t + .15, x - .08, t + h - .15, "edge")
            self.glyph(s, ic, x + .04, t + h / 2 - .2, .4, "teal"); self.text(s, [f"**{a}**", b], x + .56, t + max(.04, (h - .74) / 2), w - .7, h - max(.08, (h - .74) / 2), 14, accent="navy", gap=0)

    def bullets(self, s, items, l, t, w, h, size=14, color="teal", gap=6):
        b = self.text(s, items, l, t, w, h, size, gap=gap, indent=.18)
        for g in b.text_frame.paragraphs:
            pp = g._p.get_or_add_pPr(); pp.set("marL", str(int(I(.18)))); pp.set("indent", str(-int(I(.18))))
            e = etree.SubElement(pp, qn("a:buClr")); etree.SubElement(e, qn("a:srgbClr")).set("val", H[color]); etree.SubElement(pp, qn("a:buFont")).set("typeface", "Arial"); etree.SubElement(pp, qn("a:buChar")).set("char", "•")

    def _arrow(self, s, x, y, w=.3, color="teal"): self.line(s, x, y, x + w, y, color, 2.25, True)

    def _slide(self, title, sub, n=None, tag=None, source=None, notes=None):
        s = self.p.slides.add_slide(self.ly); s.shapes.title.text = title
        b = self.shape(s, SH.RECTANGLE, 0, 0, 13.333, 1.2, "navy"); s.shapes._spTree.remove(b._element); s.shapes._spTree.insert(2, b._element)
        if _width(title, 28, True) > 9.9: self._bad(s, f"title does not fit on one line, cut words: '{title}'")
        self.text(s, sub, .5, .72, 9.9, .32, 16, "aqua"); self.line(s, 11.35, .2, 11.35, 1.0, "mid")
        self.glyph(s, self.ico[n - 1] if n else "shield", 10.62, .33, .54, "aqua", 1.75)
        for i, k in enumerate(self.sec):
            on = i + 1 == n; self.text(s, f"{i + 1}  {k}", 11.5, .17 + i * .29, 1.75, .28, 14, "aqua" if on else "pale", on, an="m")
        self.card(s, .5, 6.86, 12.33, .4)
        if tag or notes: self.glyph(s, "info", .62, 6.95, .22, "teal", 1.25)
        src = f"Source: {self.src}, {source}; team analysis" if source else ""; w = _width(src, 12, True) + .15
        if tag or notes: self.text(s, " | ".join(q for q in (tag, notes) if q), .95, 6.86, 11.2 - w, .4, 12, "ink", an="m")
        self.text(s, src, 12.25 - w, 6.86, w, .4, 12, "ink", al="r", an="m")
        b = self.text(s, "", 12.35, 6.86, .38, .4, 12, "navy", True, al="r", an="m"); g = b.text_frame.paragraphs[0]._p
        e = etree.SubElement(g, qn("a:fld")); e.set("id", "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}"); e.set("type", "slidenum")
        rp = etree.SubElement(e, qn("a:rPr")); rp.set("lang", "en-US"); rp.set("sz", "1200"); rp.set("b", "1"); etree.SubElement(etree.SubElement(rp, qn("a:solidFill")), qn("a:srgbClr")).set("val", H["navy"])
        etree.SubElement(e, qn("a:t")).text = str(len(self.p.slides)); return s

    # ---------- frameworks ----------
    def summary(self, title, sub, four, columns, start, end, measure, promise, source, notes=None):
        """EXECUTIVE SUMMARY. four: the problem, the answer, the impact, the decision (4 short phrases, 10 words or fewer).
        columns: 3 x (big number, unit, action, why). start/end: '18', '30'. measure: 'Profit, SAR million'. promise: one short line."""
        s = self._slide(title, sub, source=source, notes=notes); self.card(s, .5, 1.4, 12.33, 1.3)
        for i, (h, ic, t) in enumerate(zip(("The problem", "The answer", "The impact", "The decision"), ("alert", "bulb", "up", "check"), four)):
            x = .5 + i * 3.08
            if i: self.line(s, x, 1.55, x, 2.55, "edge")
            self.glyph(s, ic, x + .17, 1.6, .48, "teal" if i else "red", 2); self.caps(s, h, x + .82, 1.47, 2.2); self.text(s, t, x + .82, 1.78, 2.15, .85, 14)
        for i, (num, unit, do, why) in enumerate(columns):
            x = .5 + i * 4.165; self.card(s, x, 2.85, 4.0, 2.75); self.shape(s, SH.RECTANGLE, x + .01, 2.86, 3.98, .5, "soft"); self.num(s, i + 1, x + .15, 2.93); self.caps(s, self.sec[i], x + .62, 2.86, 2.6, .5, 16)
            self.glyph(s, self.ico[i], x + 3.4, 2.92, .38, "teal"); self.text(s, num, x + .2, 3.42, 2.4, .75, 44, "teal", True, an="m"); q = _width(num, 44, True) + .2; self.text(s, unit, x + .2 + q, 3.5, 3.6 - q, .75, 14, "mid", an="m")
            self.line(s, x + .2, 4.25, x + 3.8, 4.25, "edge"); self.text(s, do, x + .2, 4.36, 3.6, .37, 18, "navy", True); self.text(s, why, x + .2, 4.75, 3.6, .72, 16)
        self.card(s, .5, 5.75, 12.33, .95, "mint"); self.shape(s, SH.RECTANGLE, .5, 5.75, 2.1, .95, "navy"); self.glyph(s, "target", .66, 6.0, .44, "aqua"); self.text(s, "OUR TARGET", 1.24, 5.75, 1.3, .95, 14, "white", True, an="m")
        self.text(s, start, 2.7, 5.75, 1.45, .95, 40, "mid", al="r", an="m"); self._arrow(s, 4.3, 6.23, .5); self.text(s, end, 4.95, 5.75, 1.45, .95, 40, "teal", True, an="m")
        self.text(s, measure, 6.4, 5.75, 2.2, .95, 16, "navy", True, an="m"); self.line(s, 8.75, 5.9, 8.75, 6.55, "bar"); self.text(s, promise, 8.95, 5.75, 3.75, .95, 16, an="m")

    def insight(self, n, title, sub, insight, chart_title, unit, chart, facts, implication, do, source, notes=None):
        """INSIGHT > EVIDENCE > IMPLICATION > RECOMMENDATION. insight: the takeaway in one line. chart: see CHARTS. facts: 1-2 x (big number, short phrase).
        implication: why it matters, one line. do: (action, value phrase)."""
        s = self._slide(title, sub, n, source=source, notes=notes)
        for h, t, ic, f, y, hh in (("Insight", "What we see", "bulb", "petrol", 1.4, .7), ("Evidence", "What proves it", "chart", "petrol", 2.2, 2.9), ("Implication", "Why it matters", "alert", "gold", 5.2, .7), ("Recommendation", "What to do", "right", "green", 6.0, .7)):
            q = y + min(hh, .9) / 2 - .27; self.icon(s, ic, .5, q, .54, f); self.text(s, [f"**{h.upper()}**", t], 1.15, q - .03, 1.75, .6, 14, accent="navy", gap=0, an="m")
            if h != "Recommendation": self.line(s, .77, q + .6, .77, y + hh + .12, "bar", 1.5)
        self.card(s, 3.0, 1.4, 9.83, .7, "petrol", None); self.text(s, insight, 3.2, 1.4, 9.45, .7, 20, "white", True, an="m", accent="sun")
        self.card(s, 3.0, 2.2, 9.83, 2.9, "white"); self.text(s, f"**{chart_title}**", 3.2, 2.27, 4.6, .28, 14, accent="navy"); self.text(s, unit, 7.0, 2.27, 2.65, .28, 12, "mid", al="r")
        kind, data, opts = chart if len(chart) == 3 else (*chart, {}); self._chart(s, kind, data, 3.1, 2.57, 6.6, 2.48, **{"fs": 14, **opts}); self.line(s, 9.85, 2.4, 9.85, 4.9, "edge")
        for i, (a, b) in enumerate(facts): y = 2.3 + i * 1.38 + (0 if len(facts) > 1 else .6); self.text(s, a, 10.05, y, 2.7, .5, 28, "teal", True, an="m"); self.text(s, b, 10.05, y + .52, 2.65, .75, 14)
        self.card(s, 3.0, 5.2, 9.83, .7, "cream", "goldline"); self.text(s, implication, 3.2, 5.2, 8.7, .7, 18, "navy", True, an="m"); self.icon(s, "alert", 12.15, 5.31, .48, "gold")
        self.card(s, 3.0, 6.0, 9.83, .7, "leaf", "greenline"); self.text(s, f"**{do[0]}**", 3.2, 6.0, 5.6, .7, 18, accent="navy", an="m"); self.text(s, do[1], 8.85, 6.0, 3.15, .7, 16, al="r", an="m", accent="green"); self.icon(s, "right", 12.15, 6.11, .48, "green")

    def evidence(self, n, title, sub, chart_title, unit, chart, points, tag, strip, source, notes=None):
        """EXECUTIVE CHART with a side panel and a bottom strip. chart opts also take benchmark=(value, 'Average 0.95') and callout=(bar index, 'short text').
        points: 3 x (icon, heading, short text). tag: 'What to do'. strip: 2-3 x (icon, heading, short text)."""
        s = self._slide(title, sub, n, source=source, notes=notes); self.card(s, .5, 1.4, 8.5, 4.2, "white"); self.caps(s, chart_title, .7, 1.48, 8.1); self.text(s, unit, .7, 1.78, 8.1, .25, 12, "mid")
        kind, data, opts = chart if len(chart) == 3 else (*chart, {}); self._chart(s, kind, data, .65, 2.1, 8.2, 3.45, **opts)
        self.side(s, 9.17, 1.4, 3.66, 4.2, "Key points", points); self.strip(s, 5.75, .95, tag, "right", strip)

    def problem(self, n, title, sub, problem, implication, response, outcome, source, notes=None):
        """PROBLEM > IMPLICATION > RESPONSE. Each: 3-4 bullets of 8 words or fewer. outcome: one line."""
        s = self._slide(title, sub, n, source=source, notes=notes)
        for i, (h, q, ic, col, tint, edge, it) in enumerate((("Problem", "What is happening today?", "alert", "red", "rose", "redline", problem), ("Implication", "What does it cost?", "down", "gold", "cream", "goldline", implication), ("Response", "What should we do?", "shield", "green", "leaf", "greenline", response))):
            x = .5 + i * 4.215; self.card(s, x, 1.4, 3.9, 4.2, tint, edge); self.icon(s, ic, x + 1.65, 1.55, .6, col); self.caps(s, h, x + .2, 2.2, 3.5, .35, 18, col, "c"); self.text(s, q, x + .2, 2.55, 3.5, .3, 14, "navy", True, al="c"); self.bullets(s, it, x + .3, 3.05, 3.35, 2.45, 16, col, 9)
            if i < 2: self._arrow(s, x + 3.95, 3.5, .24)
        self._outcome(s, outcome)

    def _outcome(self, s, t, tag="Outcome"):
        self.card(s, .5, 5.75, 12.33, .95, "mint"); self.glyph(s, "target", .72, 5.97, .5, "teal", 2); self.caps(s, tag, 1.45, 5.75, 1.6, .95, 16); self.line(s, 3.05, 5.93, 3.05, 6.52, "bar"); self.text(s, t, 3.25, 5.75, 9.4, .95, 18, "navy", True, an="m")

    def before_after(self, n, title, sub, rows, steps, impact, source, notes=None):
        """BEFORE / AFTER IMPACT. rows: 3-5 x (metric, before, after). steps: 3-4 x (icon, what we change). impact: 3-4 x (icon, big number, short label)."""
        s = self._slide(title, sub, n, source=source, notes=notes); k = len(rows); step = 3.3 / k
        for x, h, q, col, tint, edge, j in ((.5, "Before", "Today", "red", "rose", "redline", 1), (8.73, "After", "When all changes are in place", "green", "leaf", "greenline", 2)):
            self.card(s, x, 1.4, 4.1, 4.2, "white", edge); self.shape(s, SH.RECTANGLE, x + .01, 1.41, 4.08, .74, tint); self.caps(s, h, x, 1.45, 4.1, .34, 18, col, "c"); self.text(s, q, x, 1.79, 4.1, .28, 14, "ink", al="c"); self.line(s, x + 2.35, 2.25, x + 2.35, 5.5, "edge")
            for i, r in enumerate(rows):
                y = 2.22 + i * step
                if i: self.line(s, x + .15, y, x + 3.95, y, "edge")
                self.text(s, r[0], x + .2, y, 2.1, step, 14, "navy", True, an="m"); self.text(s, r[j], x + 2.4, y, 1.65, step, 22, "green" if j == 2 and r[1] != r[2] else "navy", True, al="c", an="m")
        self.caps(s, "What we change", 5.0, 1.45, 3.33, .34, al="c"); self.card(s, 5.1, 1.85, 3.13, 3.75); q = 3.6 / len(steps)
        for i, (ic, t) in enumerate(steps): y = 1.92 + i * q; self.icon(s, ic, 5.27, y + q / 2 - .25, .5, "soft", "teal"); self.text(s, t, 5.92, y, 2.2, q, 14, "navy", True, an="m")
        self._arrow(s, 4.67, 3.6, .36, "mid"); self._arrow(s, 8.3, 3.6, .36)
        self.card(s, .5, 5.75, 12.33, .95); self.shape(s, SH.RECTANGLE, .5, 5.75, 2.1, .95, "navy"); self.glyph(s, "up", .66, 6.0, .44, "aqua"); self.text(s, "IMPACT", 1.24, 5.75, 1.3, .95, 14, "white", True, an="m"); w = 10.1 / len(impact)
        for i, (ic, a, b) in enumerate(impact):
            x = 2.75 + i * w
            if i: self.line(s, x - .08, 5.9, x - .08, 6.55, "edge")
            self.glyph(s, ic, x + .04, 6.02, .42, "teal"); self.text(s, a, x + .6, 5.8, w - .75, .48, 24, "teal", True, an="m"); self.text(s, b, x + .6, 6.27, w - .75, .35, 14, an="m")

    def today_future(self, n, title, sub, today, future, enablers, outcome, source, notes=None):
        """CURRENT STATE > FUTURE STATE. today / future: 3-4 x (icon, heading, short text). enablers: 3-4 x (icon, 2-3 words). outcome: one line."""
        s = self._slide(title, sub, n, source=source, notes=notes)
        for x, h, q, col, tint, edge, it in ((.5, "Today", "Where we are", "navy", "soft", "edge", today), (7.13, "Future", "Where we will be", "green", "leaf", "greenline", future)):
            self.card(s, x, 1.4, 5.7, 3.35, "white", edge); self.shape(s, SH.RECTANGLE, x + .01, 1.41, 5.68, .5, tint); self.text(s, f"**{h.upper()}**   {q}", x, 1.41, 5.7, .5, 16, al="c", an="m", accent=col); st = 2.75 / len(it)
            for i, (ic, a, b) in enumerate(it): y = 1.95 + i * st; self.glyph(s, ic, x + .22, y + st / 2 - .22, .44, "teal" if col == "green" else "navy"); self.text(s, [f"**{a}**", b], x + .9, y, 4.65, st, 14, an="m", accent="navy", gap=0)
        q = self.shape(s, SH.CHEVRON, 6.43, 2.65, .47, .95, "petrol"); self.card(s, .5, 4.87, 12.33, .76); self.caps(s, "Enablers", .7, 4.87, 1.3, .76); w = 10.5 / len(enablers)
        for i, (ic, t) in enumerate(enablers):
            x = 2.2 + i * w; self.line(s, x - .08, 4.99, x - .08, 5.51, "edge"); self.glyph(s, ic, x + .1, 5.06, .38, "teal"); self.text(s, t, x + .62, 4.87, w - .75, .76, 14, "navy", True, an="m")
        self._outcome(s, outcome)

    def decision(self, n, title, sub, answer, recommend, benefits, decisions, next_step, source, notes=None):
        """RECOMMENDATION AND DECISION. answer: 1 line. recommend / benefits / decisions: 3-4 short lines each. next_step: one line."""
        s = self._slide(title, sub, n, source=source, notes=notes); self.card(s, .5, 1.4, 12.33, .85, "petrol", None); self.glyph(s, "target", .72, 1.58, .5, "aqua", 2); self.text(s, answer, 1.45, 1.4, 11.2, .85, 20, "white", True, an="m", accent="sun")
        for i, (h, it) in enumerate((("What we recommend", recommend), ("What you gain", benefits), ("Decisions we need", decisions))):
            x = .5 + i * 4.165; self.card(s, x, 2.4, 4.0, 3.2, "white"); self.shape(s, SH.RECTANGLE, x + .01, 2.41, 3.98, .46, "soft"); self.caps(s, h, x, 2.41, 4.0, .46, 14, al="c"); st = 2.6 / len(it)
            for k, t in enumerate(it):
                y = 2.94 + k * st
                if i == 0: self.num(s, k + 1, x + .2, y + st / 2 - .18, .36, "teal")
                elif i == 1: self.glyph(s, "up", x + .2, y + st / 2 - .18, .36, "teal", 1.75)
                else: self.state(s, "yes", x + .2, y + st / 2 - .18, .36)
                self.text(s, t, x + .72, y, 3.15, st, 16, an="m")
        self._outcome(s, next_step, "Next step")

    def heatmap(self, n, title, sub, cols, rows, points, note, source, best="high", notes=None):
        """HEATMAP. cols: 3-6 names. rows: 3-6 x (name, [numbers]). points: 2-3 x (icon, heading, short text). best='low' when low numbers are good. All columns must use the same scale."""
        s = self._slide(title, sub, n, source=source, notes=notes); self.card(s, .5, 1.4, 8.5, 4.2, "white"); w = 6.0 / len(cols); h = min(.62, 3.4 / len(rows)); vals = [v for _, q in rows for v in q]; lo, hi = min(vals), max(vals); dec = 0 if all(float(v).is_integer() for v in vals) else 1
        self.text(s, "Green = best", .7, 1.45, 1.6, .58, 12, "mid", an="m")
        for j, c in enumerate(cols): self.text(s, c, 2.85 + j * w, 1.45, w - .05, .58, 14, "navy", True, al="c", an="m")
        for i, (name, v) in enumerate(rows):
            y = 2.08 + i * h; self.text(s, name, .7, y, 2.1, h, 14, "navy", True, an="m")
            for j, q in enumerate(v):
                z = (q - lo) / ((hi - lo) or 1); z = 1 - z if best == "low" else z; b = self.shape(s, SH.RECTANGLE, 2.85 + j * w, y + .02, w - .04, h - .04, ("h1", "h2", "h3", "h4", "h5")[min(4, int(z * 5))]); self.text(s, f"{q:,.{dec}f}", 2.85 + j * w, y, w - .04, h, 16, "ink", True, al="c", an="m")
        self.side(s, 9.17, 1.4, 3.66, 4.2, "Key points", points); self._outcome(s, note, "So what")

    def scorecard(self, n, title, sub, cols, rows, points, note, source, notes=None):
        """KPI SCORECARD. cols: 2-4 names. rows: 3-6 x (name, [texts], status, status text). status: 'green', 'amber' or 'red'. The Status column is added for you. points as in heatmap. note: one line."""
        s = self._slide(title, sub, n, source=source, notes=notes); self.card(s, .5, 1.4, 8.5, 4.2, "white"); w = 4.1 / len(cols); h = min(.66, 3.45 / len(rows)); self.shape(s, SH.RECTANGLE, .51, 1.41, 8.48, .6, "soft")
        for j, c in enumerate(list(cols) + ["Status"]): self.text(s, c, 3.15 + j * w if j < len(cols) else 7.3, 1.41, w - .05 if j < len(cols) else 1.6, .6, 14, "navy", True, al="c", an="m")
        for i, (name, v, st, tx) in enumerate(rows):
            y = 2.05 + i * h
            if i: self.line(s, .65, y, 8.85, y, "edge")
            self.text(s, name, .7, y, 2.4, h, 14, "navy", True, an="m"); self.shape(s, SH.OVAL, 7.35, y + h / 2 - .09, .18, .18, dict(green="green", amber="amber", red="red")[st]); self.text(s, tx, 7.62, y, 1.33, h, 14, an="m")
            for j, q in enumerate(v): self.text(s, str(q), 3.15 + j * w, y, w - .05, h, 16, al="c", an="m")
        self.side(s, 9.17, 1.4, 3.66, 4.2, "Key points", points); self._outcome(s, note, "So what")

    def matrix(self, n, title, sub, ylabel, xlabel, options, scores, recommendation, source, notes=None):
        """DECISION MATRIX, 3 x 3. options: 3-7 x (name, impact 1-3, ease 1-3), maximum 2 in one cell. scores: 3-5 x (option, 'total score') best first. recommendation: 1-2 lines. The kit writes DO NOW, TEST FIRST, PLAN LATER or NOT NOW by position."""
        s = self._slide(title, sub, n, source=source, notes=notes); x0, y0, w, h = 1.75, 1.4, 2.2, 1.45; tint = {(3, 3): "leaf", (3, 2): "leaf", (2, 3): "leaf", (3, 1): "mint", (2, 2): "mint", (1, 3): "mint"}
        tv = self.text(s, f"**{ylabel.upper()}**", -1.25, 3.4, 3.9, .3, 14, al="c", an="m", accent="navy"); tv.rotation = -90; self.line(s, .95, 5.75, .95, 1.4, "navy", 1.75, True)
        for r in (3, 2, 1):
            y = y0 + (3 - r) * h; self.text(s, ("Low", "Medium", "High")[r - 1], .98, y, .77, h, 12, "navy", True, al="c", an="m")
            for c in (1, 2, 3):
                x = x0 + (c - 1) * w; b = self.shape(s, SH.RECTANGLE, x, y, w, h, tint.get((r, c), "soft")); b.line.color.rgb = C["bar"]; b.line.width = Pt(.75); kind = "yes" if r + c >= 5 else "maybe" if r + c == 4 else "no"; self.state(s, kind, x + .1, y + .1, .34)
                self.text(s, "PLAN LATER" if (r, c) == (3, 1) else dict(yes="DO NOW", maybe="TEST FIRST", no="NOT NOW")[kind], x + .52, y + .1, 1.6, .34, 12, dict(yes="goldtext", maybe="teal", no="mid")[kind], True, an="m"); here = [o for o in options if o[1] == r and o[2] == c]
                if len(here) > 2: self._bad(s, "more than 2 options in one cell of the matrix")
                self.text(s, [o[0] for o in here] or "", x + .12, y + .5, w - .2, h - .55, 14, "navy", True, gap=3)
        for c in (1, 2, 3): self.text(s, ("Low", "Medium", "High")[c - 1], x0 + (c - 1) * w, 5.77, w, .25, 12, "navy", True, al="c")
        self.line(s, x0, 6.1, x0 + 3 * w, 6.1, "navy", 1.75, True); self.caps(s, xlabel, x0, 6.2, 3 * w, .3, al="c"); st = 2.6 / len(scores)
        self.card(s, 8.75, 1.4, 4.08, 3.1, "white"); self.bar(s, 8.75, 1.4, 4.08, .4, "Total score")
        for i, (a, b) in enumerate(scores):
            y = 1.85 + i * st
            if i: self.line(s, 8.9, y, 12.68, y, "edge")
            self.text(s, a, 8.95, y, 2.75, st, 16, "navy", i == 0, an="m"); self.text(s, str(b), 11.7, y, 1.0, st, 20, "teal" if i == 0 else "ink", i == 0, al="r", an="m")
        self.card(s, 8.75, 4.65, 4.08, 2.05, "mint"); self.bar(s, 8.75, 4.65, 4.08, .4, "Our recommendation"); self.state(s, "yes", 8.95, 5.25, .5); self.text(s, recommendation, 9.6, 5.13, 3.1, 1.5, 16, "navy", True)

    def roadmap(self, title, sub, phases, risks, owners, source, notes=None):
        """IMPLEMENTATION ROADMAP. phases: 3-4 x (name, when, icon, goal, [2-3 activities], gate, 'yes'/'maybe'). gate = what must be true before the next phase. 'yes' = agreed, start now. 'maybe' = only if the check before is passed.
        risks: 3 x (icon, heading, short text), for example biggest risk, how we manage it, when we pause. owners: 3 x (icon, who, what)."""
        s = self._slide(title, sub, source=source, notes=notes); k = len(phases); w = 7.35 / k; rowl = ((1.4, .95, "Phase"), (2.35, .62, "Goal"), (2.97, 1.5, "Key activities"), (4.47, .83, "Check"))
        self.card(s, 1.65, 1.4, 7.35, 3.9, "white", "petrol")
        for y, h, t in rowl:
            self.caps(s, t, .5, y, 1.1, h, 12)
            if y > 1.5: self.line(s, 1.65, y, 9.0, y, "edge")
        for i, (name, when, ic, goal, acts, gate, st) in enumerate(phases):
            x = 1.65 + i * w; c = "navy" if i % 2 == 0 else "petrol"
            if i: self.line(s, x, 1.4, x, 5.3, "bar"); q = self.shape(s, SH.CHEVRON, x - .08, 1.76, .16, .24, "navy")
            self.num(s, i + 1, x + .14, 1.5, .34, c); self.caps(s, name, x + .56, 1.5, w - 1.05, .34, 14); self.text(s, when, x + .56, 1.86, w - .65, .28, 14, "teal", True); self.glyph(s, ic, x + w - .5, 1.5, .36, c)
            self.text(s, goal, x + .12, 2.35, w - .2, .62, 14, "navy", True, an="m"); self.bullets(s, acts, x + .12, 3.05, w - .2, 1.4, 14, "teal", 3); self.state(s, st, x + .12, 4.69, .4); self.text(s, gate, x + .6, 4.47, w - .68, .83, 14, "navy", True, an="m")
        self.side(s, 9.17, 1.4, 3.66, 3.9, "Who does what", owners); self.strip(s, 5.45, 1.25, "Risks", "shield", risks)

    def timeline(self, title, sub, periods, rows, risks, source, notes=None, milestones=()):
        """TIMELINE WITH MILESTONES. periods: 3-4 names. rows: 3-4 x (short name, [(first period 0.., last period, text, 'now'/'later'), ...]). risks as in roadmap.
        milestones: 1-3 x (period 0.., 'Decision on prices') gold star at the end of that period."""
        s = self._slide(title, sub, source=source, notes=notes); x0 = 2.7; w = 10.13 / len(periods); h = 2.85 / len(rows)
        for i, q in enumerate(periods):
            self.caps(s, q, x0 + i * w, 1.85, w, .32, 14, al="c")
            if i: self.line(s, x0 + i * w, 1.9, x0 + i * w, 5.2, "edge")
        for a, t in milestones:
            x = x0 + (a + 1) * w - (.16 if a == len(periods) - 1 else 0); right = a == len(periods) - 1; self.shape(s, SH.STAR_5_POINT, x - .15, 1.42, .3, .3, "gold"); self.text(s, t, x - 3.2 if right else x + .22, 1.4, 3.0, .34, 14, "navy", True, al="r" if right else "l", an="m"); self.line(s, x, 1.75, x, 5.2, "gold", 1)
        self.line(s, x0, 2.22, 12.83, 2.22, "bar")
        for r, (name, bars) in enumerate(rows):
            y = 2.32 + r * h; self.shape(s, SH.RECTANGLE, .5, y, 2.15, h - .06, "navy"); self.text(s, name.upper(), .62, y, 1.95, h - .06, 14, "white", True, an="m"); self.line(s, x0, y + h - .03, 12.83, y + h - .03, "edge")
            for a, b, t, kind in bars:
                q = self.shape(s, SH.ROUNDED_RECTANGLE, x0 + a * w + .06, y + .1, (b - a + 1) * w - .12, h - .26, "teal" if kind == "now" else "later"); q.adjustments[0] = .12; self.text(s, t, x0 + a * w + .16, y + .1, (b - a + 1) * w - .32, h - .26, 14, "white" if kind == "now" else "navy", True, al="c", an="m")
        self.strip(s, 5.45, 1.25, "Risks", "shield", risks)

    def flow(self, n, title, sub, steps, highlight, loop, points, source, notes=None):
        """PROCESS FLOW. steps: 3-5 x (name, icon, [2-3 bullets]). highlight: index of the key step. loop: one line for the feedback arrow from the last step to the first. points: 3 x (icon, heading, short text)."""
        s = self._slide(title, sub, n, source=source, notes=notes); k = len(steps); gap = .34; w = (12.33 - gap * (k - 1)) / k
        for i, (name, ic, it) in enumerate(steps):
            x = .5 + i * (w + gap); on = i == highlight; self.card(s, x, 1.4, w, 3.25, "mint" if on else "white", "teal" if on else "navy"); self.num(s, i + 1, x + .12, 1.52, .38, "teal" if on else "navy"); self.glyph(s, ic, x + w / 2 - .3, 1.6, .6, "teal" if on else "navy", 2)
            self.caps(s, name, x + .08, 2.35, w - .16, .35, 14, "teal" if on else "navy", "c"); self.bullets(s, it, x + .18, 2.82, w - .3, 1.75, 14, "teal", 5)
            if i < k - 1: self._arrow(s, x + w + .03, 3.0, gap - .06)
        a, b = .5 + w / 2, .5 + (k - 1) * (w + gap) + w / 2
        for q in (self.line(s, b, 4.65, b, 5.12, "teal", 1.75), self.line(s, b, 5.12, a, 5.12, "teal", 1.75), self.line(s, a, 5.12, a, 4.69, "teal", 1.75, True)): q.line.dash_style = DASH.DASH
        ww = _width(loop, 14, True) + .4; b = self.text(s, loop, 6.667 - ww / 2, 4.95, ww, .34, 14, "teal", True, al="c", an="m"); b.fill.solid(); b.fill.fore_color.rgb = C["white"]; self.strip(s, 5.45, 1.25, "Key points", "bulb", points)

    def layers(self, n, title, sub, layers, side_title, points, source, notes=None):
        """OPERATING MODEL (who does what). With 4 layers, the short text is one line. layers: 3-4 x (name, short text, [2-3 x (icon, heading, short text)]). points: 3 x (icon, heading, short text)."""
        s = self._slide(title, sub, n, source=source, notes=notes); k = len(layers); h = 5.3 / k; cols = ("navy", "teal", "petrol", "gold")
        for i, (name, t, it) in enumerate(layers):
            y = 1.4 + i * h; hh = h - .22; self.card(s, .5, y, 2.2, hh, "soft"); self.num(s, i + 1, .6, y + .1, .34, cols[i]); self.caps(s, name, 1.02, y + .1, 1.65, .34, 14); self.text(s, t, .62, y + .5, 2.0, hh - .55, 14)
            self.card(s, 2.85, y, 6.15, hh, "white", cols[i] if i == 1 else "bar"); w = 6.05 / len(it)
            for j, (ic, a, b) in enumerate(it):
                x = 2.95 + j * w; self.card(s, x, y + .1, w - .1, hh - .2, "card"); self.glyph(s, ic, x + .1, y + .2, .36, "teal" if i % 2 else "navy"); self.text(s, a, x + .54, y + .18, w - .7, .4, 14, "navy", True, an="m"); self.text(s, b, x + .12, y + .62, w - .3, hh - .78, 14)
            if i < k - 1: q = self.line(s, 5.9, y + hh, 5.9, y + h, "navy", 1.75, True); etree.SubElement(q.line._get_or_add_ln(), qn("a:headEnd")).set("type", "triangle"); ln = q.line._get_or_add_ln(); ln.insert(list(ln).index(ln.find(qn("a:tailEnd"))), ln.find(qn("a:headEnd")))
        self.side(s, 9.17, 1.4, 3.66, 5.08, side_title, points)

    def curve(self, n, title, sub, unit, steps, points, note, source, notes=None):
        """PROGRESS CURVE from today to the target. steps: 3-5 x (phase name, value, short text). points: 3 x (icon, heading, short text). note: one line."""
        s = self._slide(title, sub, n, source=source, notes=notes); self.card(s, .5, 1.4, 8.5, 4.2, "white"); self.text(s, unit, .7, 1.48, 8, .28, 14, "mid"); k = len(steps); mx = max(v for _, v, _ in steps) * 1.25
        l, t, w, h = .6, 1.8, 8.3, 2.75; cd = CategoryChartData(); cd.categories = [a for a, _, _ in steps]; cd.add_series("Value", [v for _, v, _ in steps]); ch = s.shapes.add_chart(X.AREA, I(l + w / k / 2), I(t), I(w - w / k), I(h), cd).chart
        ch.has_legend = ch.has_title = False; va = ch.value_axis; va.visible = va.has_major_gridlines = False; va.maximum_scale, va.minimum_scale = mx, 0; ca = ch.category_axis; ca.visible = False; self._inner(ch, 0, 0, 1, 1); f = ch.plots[0].series[0].format.fill; f.solid(); f.fore_color.rgb = C["mint"]
        ax = ch._chartSpace.chart.plotArea.find(qn("c:valAx")).find(qn("c:crossBetween")); ax.set("val", "midCat"); P = [(l + w / k * (i + .5), t + h * (1 - v / mx)) for i, (_, v, _) in enumerate(steps)]
        for a, b in zip(P, P[1:]): self.line(s, *a, *b, "petrol", 3)
        self.line(s, l, t + h, l + w, t + h, "bar")
        for i, ((name, v, tx), (x, y)) in enumerate(zip(steps, P)):
            last = i == k - 1; self.shape(s, SH.OVAL, x - .1, y - .1, .2, .2, "teal" if last else "navy"); steep = i < k - 1 and (y - P[i + 1][1]) > .75 * (P[i + 1][0] - x); self.text(s, f"{v:,.10g}", x - (1.2 if steep else .85), y - .5, 1.7, .36, 22, "teal" if last else "navy", True, al="c", an="m"); self.text(s, tx, x - w / k / 2 + .05, t + h + .36, w / k - .1, .55, 14, al="c")
            self.text(s, name, x - w / k / 2 + .03, t + h + .06, w / k - .06, .29, 14, "navy", True, al="c", an="m")
        self.side(s, 9.17, 1.4, 3.66, 4.2, "Key points", points); self._outcome(s, note, "So what")

    def appendix(self, text="One calculation for each finding"):
        s = self.p.slides.add_slide(self.ly); b = self.shape(s, SH.RECTANGLE, 0, 0, 13.333, 7.5, "navy"); s.shapes._spTree.remove(b._element); s.shapes._spTree.insert(2, b._element)
        t = s.shapes.title; t.left, t.top, t.width, t.height = I(.6), I(1.6), I(12), I(.9); t.text = "Appendix"
        t.text_frame.paragraphs[0].runs[0].font.size = Pt(48); self.text(s, text, .6, 2.5, 12, .4, 20, "aqua")
        for i, k in enumerate(self.sec): self.icon(s, self.ico[i], .6, 3.6 + i * .85, .6, "teal"); self.text(s, k, 1.45, 3.6 + i * .85, 8, .6, 20, "white", an="m")

    def backup(self, n, title, rows, source, assumption=None, sub=None, notes=None):
        """BACKUP CALCULATION. rows: 1-4 x (row name, [(number, what it is), '×', (number, what it is), '=', (result, what it is)]). The last term is teal. assumption: one line."""
        s = self._slide(title, sub or f"Backup: how we calculated finding {n}", n, source=source, notes=notes); step = min(1.35, 4.42 / len(rows)); h = step - .12
        for r, (name, terms) in enumerate(rows):
            y = 1.4 + r * step; self.card(s, .5, y, 12.33, h); self.shape(s, SH.RECTANGLE, .5, y, 2.1, h, "navy"); self.num(s, r + 1, .62, y + h / 2 - .18, .36, "teal"); self.text(s, name, 1.1, y, 1.45, h, 14, "white", True, an="m")
            k = [t for t in terms if not isinstance(t, str)]; w = min(3.0, (9.9 - .4 * (len(k) - 1)) / len(k)); x = 2.75; y += (h - .85) / 2
            for j, t in enumerate(terms):
                if isinstance(t, str): self.text(s, t, x, y, .4, .5, 24, "mid", al="c", an="m"); x += .4
                else:
                    last = j == len(terms) - 1
                    self.text(s, t[0], x, y, w, .5, 28 if len(k) < 6 else 24, "teal" if last else "ink", last, al="c", an="m"); self.text(s, t[1], x + .05, y + .5, w - .1, .43, 12 if len(k) > 3 else 14, "mid", al="c"); x += w
        if assumption: self.card(s, .5, 5.95, 12.33, .75, "cream", "goldline"); self.icon(s, "alert", .68, 6.1, .45, "gold"); self.text(s, f"**Main assumption:** {assumption}", 1.3, 5.95, 11.4, .75, 16, an="m", accent="navy")

    # ---------- charts (real PowerPoint charts) ----------
    def _inner(self, ch, x, y, w, h):
        pa = ch._chartSpace.chart.plotArea; lay = pa.find(qn("c:layout"))
        if lay is None: lay = etree.Element(qn("c:layout")); pa.insert(0, lay)
        for e in list(lay): lay.remove(e)
        ml = etree.SubElement(lay, qn("c:manualLayout"))
        for k, v in (("layoutTarget", "inner"), ("xMode", "edge"), ("yMode", "edge"), ("x", x), ("y", y), ("w", w), ("h", h)): etree.SubElement(ml, qn("c:" + k)).set("val", str(v))

    def _chart(self, s, kind, data, l, t, w, h, highlight=None, decimals=0, horizontal=False, gap=None, benchmark=None, callout=None, fs=16):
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
        ch = s.shapes.add_chart(typ, I(l), I(t), I(w), I(h), cd).chart; ch.has_title = ch.has_legend = False; ch.font.size = Pt(14); ch.font.name = FONT; ch.font.color.rgb = C["ink"]
        va, ca = ch.value_axis, ch.category_axis; va.visible = va.has_major_gridlines = False; rng = mx - mn; mx += rng * ((.3 if kind == "stacked" else .2) if gap else .1); mn -= rng * (.14 if kind == "waterfall" else .12) if mn < 0 else 0
        va.maximum_scale, va.minimum_scale = mx, mn; ca.major_tick_mark = TM.NONE; ca.format.line.color.rgb = C["line"]; ca.tick_label_position = TL.LOW; ca.tick_labels.font.size = Pt((fs if n < 5 else 14) if n < 7 else 12)
        right = 1.7 if kind in ("stacked", "grouped", "lines") else 0; fx, fy, fw, fh = (.30 if horizontal else 0, .02, (.66 if horizontal else 1 - right / w), .96 if horizontal else 1 - fs * .0255 * 1.0 / h - .02)
        self._inner(ch, fx, fy, fw, fh)
        Y = lambda v: t + h * (fy + fh * (1 - (v - mn) / (mx - mn))); slot = w * fw / n; XC = lambda i: l + w * fx + slot * (i + .5); pl = ch.plots[0]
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
                end = i in (0, n - 1); col = "teal" if i == highlight else "total" if end else "bar"; up, dn = series[1][1][i], series[2][1][i]
                for k in (1, 2): paint(pl.series[k].points[i], col)
                big = pl.series[1 if up >= abs(dn) else 2].points[i]; tall = max(up, abs(dn)) / (mx - mn) * h * fh > .3
                sign = "" if end else "+" if v > 0 else "−"; both = up > 1e-9 and abs(dn) > 1e-9; neg = end and v < 0
                if i == highlight and not tall and not both:
                    low = v < 0 and lo[i] < 0; self.text(s, f"{sign or ('−' if neg else '')}{abs(v):,.{decimals}f}", XC(i) - slot / 2, Y(lo[i]) + .02 if low else Y(hi[i]) - .3, slot, .28, fs + 2, "teal", True, al="c", an="m"); continue
                label(big, fs + 4 if i == highlight and tall else fs if tall or col == "bar" else 14, "white" if col in ("total", "teal") and (tall or max(up, abs(dn)) / (mx - mn) * h * fh > .17) else "ink", True, LP.CENTER, f'"{sign}"{fmt};"{"−" if neg else sign}"{fmt}', f"{sign}{abs(v):,.{decimals}f}" if both else None)
            run = data[0][1]
            for i in range(n - 1):
                if i: run += data[i][1]
                self.line(s, XC(i) + bw / 2, Y(run), XC(i + 1) - bw / 2, Y(run), "total", .75)
        elif kind == "bars":
            pl.gap_width = 55; pl.has_data_labels = True; hit = lambda i: bool(benchmark) and not horizontal and data[i][1] >= 0 and -.05 < Y(data[i][1]) - Y(benchmark[0]) < .42
            if horizontal: ca.reverse_order = True
            for i in range(n): paint(pl.series[0].points[i], "teal" if i == highlight else "bar"); label(pl.series[0].points[i], fs + 4 if i == highlight else fs, ("white" if i == highlight else "ink") if hit(i) else "teal" if i == highlight else "ink", i == highlight, LP.INSIDE_END if hit(i) else LP.OUTSIDE_END, f'{fmt};"−"{fmt}')
            pl.series[0].invert_if_negative = False
        else:
            shades = ["bar", "total", "line", "mid"]; hl = len(series) - 1 if highlight is None else highlight; ends = []; acc = 0
            if kind != "lines": pl.gap_width = 50
            if kind == "stacked": pl.overlap = 100
            for k, (name, v) in enumerate(series):
                col = "teal" if k == hl else shades[(k if k < hl else k - 1) % 4]; sr = pl.series[k]
                if kind == "lines":
                    sr.smooth = False; sr.format.line.color.rgb = C[col]; sr.format.line.width = Pt(3.5 if k == hl else 2); sr.marker.style = MK.NONE
                    if k == hl: label(sr.points[0], 14, "teal", True, LP.ABOVE, fmt)
                    ends.append([Y(v[-1]), f"{v[-1]:,.{decimals}f}  {name}", k == hl])
                else:
                    paint(sr, col); dl = sr.data_labels; dl.show_value = True; few = .2 / (h * fh) * (mx - mn); sf = f'[<{few:.6g}]"";{fmt}' if kind == "stacked" else fmt; dl.number_format = sf; dl.number_format_is_linked = False; label(sr, fs, "white" if col in ("total", "mid", "teal") and kind == "stacked" else "ink", k == hl, LP.CENTER if kind == "stacked" else LP.OUTSIDE_END, fmt)
                    ends.append([Y(acc + v[-1] / 2) if kind == "stacked" else t + .3 + k * .35, name, k == hl]); acc += v[-1]
            if kind == "stacked":
                for i in range(n): self.text(s, f"{tot[i]:,.{decimals}f}", XC(i) - .6, Y(tot[i]) - .3, 1.2, .28, 16, "ink", True, al="c")
            ends.sort(); last = -9
            for y, name, on in ends:
                y = max(y, last + .3); last = y; sq = .24 if kind == "grouped" else 0
                if sq: self.shape(s, SH.RECTANGLE, l + w * fw + .12, y - .08, .16, .16, "teal" if on else "bar")
                self.text(s, name, l + w * fw + .12 + sq, y - .15, right - .15 - sq, .3, 16, "teal" if on else "ink", on, an="m")
        if benchmark:
            v, txt = benchmark; ww = _width(txt, 14, True) + .1
            if horizontal: x = l + w * (fx + fw * (v - mn) / (mx - mn)); q = self.line(s, x, t, x, t + h - .05, "mid", 1.5); self.text(s, txt, min(x + .08, l + w - ww), t + h - .33, ww, .28, 14, "mid", True, an="m")
            else: e = l + w * fw; y = Y(v); q = self.line(s, l, y, e, y, "mid", 1.5); left = kind != "bars"; self.text(s, txt, l + .05 if left else e - ww, y - .3, ww, .28, 14, "mid", True, al="l" if left else "r", an="m")
            q.line.dash_style = DASH.DASH
        if callout and (horizontal or kind != "bars"): self._bad(s, "callout needs vertical bars, so it was left out"); callout = None
        if callout:
            i, txt = callout; top = Y(max(data[i][1], 0)) - .42; cw = min(2.7, w - slot * i - .1); cx = min(XC(i) - cw / 2, l + w - cw); cy = t + .05
            if benchmark and Y(benchmark[0]) - .35 < cy + .78: cy = max(cy, Y(benchmark[0]) + .1)
            if top - cy < .95: self._bad(s, "no space for the callout: choose a shorter bar or fewer words")
            self.card(s, cx, cy, cw, .78, "white", "teal"); self.text(s, txt, cx + .12, cy + .04, cw - .24, .7, 14, "navy", an="m"); self.line(s, XC(i), cy + .78, XC(i), top if data[i][1] >= 0 else Y(0) - .05, "teal", 1.25, True)
        if gap:
            i, j, txt = gap; top = Y(mx) + .12
            vals = [b for _, b in data] if kind in ("bars", "waterfall") else tot if kind == "stacked" else [max(v[q] for _, v in series) for q in range(n)]
            for q in (i, j): self.line(s, XC(q), top, XC(q), Y(max(vals[q], 0)) - (.1 if kind == "waterfall" else .42), "total", 1, q == j)
            self.line(s, XC(i), top, XC(j), top, "total", 1); ww = _width(txt, 18, True) + .25; b = self.text(s, txt, (XC(i) + XC(j) - ww) / 2, top - .16, ww, .32, 18, "teal", True, al="c", an="m"); b.fill.solid(); b.fill.fore_color.rgb = C["white"]

    def save(self, path, check_count=True):
        if check_count and len(self.p.slides) != 9: self.warn.append(f"{len(self.p.slides)} slides, expected 9 (5 main, Appendix, 3 backups)")
        self.p.save(path)
        try: sys.stdout.reconfigure(encoding="utf-8")
        except Exception: pass
        print("\n".join(self.tips)) if self.tips else None; print("\n".join("CHECK " + w for w in self.warn) or "CHECK: all texts fit, all waterfalls add up"); print("saved", path)


if __name__ == "__main__":  # python slide_kit.py prints the guide and every function
    import inspect
    sys.stdout.reconfigure(encoding="utf-8"); print(__doc__)
    for n, f in vars(Deck).items():
        if callable(f) and f.__doc__ and not n.startswith("_"): print(n + str(inspect.signature(f)) + "\n    " + f.__doc__ + "\n")
