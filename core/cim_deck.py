"""CIM as a landscape PowerPoint deck (16:9, 13.33" x 7.5"), built with python-pptx.

Investment-banking layout: section tracker, one-sentence "action" titles, dense two- and
three-panel slides, native (editable) PowerPoint charts, sourced footnotes, and satellite
imagery of the site (see ``core.imagery``; Google with a key, else Esri, else Sentinel-2).

 1. Cover (full-bleed aerial)          9. Market and revenue
 2. Notice and contents               10. Sources and uses, debt sizing
 3. Executive summary                 11. Debt profile and coverage
 4. Key investment highlights         12. Financial summary (annual)
 5. Site overview (regional aerial)   13. Returns and sensitivities
 6. Site layout and land use          14. Key risks and mitigants
 7. Technical overview and capex      15. Assumptions, sources and disclaimer
 8. Energy production
"""
from __future__ import annotations

import copy
import math
import os
import tempfile

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from . import cim
from .cim import NA, _annual_records, _g, _money, _num, _summary

NAVY = RGBColor(0x0B, 0x1F, 0x3A)
NAVY2 = RGBColor(0x1E, 0x3A, 0x5F)
AMBER = RGBColor(0xF2, 0xA5, 0x1A)
TEAL = RGBColor(0x14, 0x9E, 0x8E)
SKY = RGBColor(0x6F, 0xA8, 0xDC)
SLATE = RGBColor(0x5B, 0x67, 0x7A)
MUTED = RGBColor(0x8A, 0x94, 0xA6)
LIGHT = RGBColor(0xF3, 0xF5, 0xF8)
GRID = RGBColor(0xDD, 0xE2, 0xEA)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x1A, 0x22, 0x33)
RED = RGBColor(0xC8, 0x4B, 0x31)
GREEN = RGBColor(0x2E, 0x8B, 0x57)
SERIES = [NAVY, AMBER, TEAL, SKY, SLATE, NAVY2]
FONT = "Calibri"
W, H = 13.333, 7.5
M = 0.45                       # side margin
TOP = 1.42                     # content top
BOT = 6.88                     # content bottom (footnote line below)
SECTIONS = ["Summary", "Site", "Energy", "Market", "Financing", "Returns", "Risks"]


# =============================================================================== primitives
def _rect(slide, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE, lw=0.75):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(lw)
    s.shadow.inherit = False
    st = s._element.find(qn("p:style"))
    if st is not None:
        s._element.remove(st)
    return s


def _line(slide, x1, y1, x2, y2, color=GRID, w=0.75):
    """Horizontal hairline drawn as a thin filled rectangle (renders identically everywhere)."""
    t = w / 72
    return _rect(slide, min(x1, x2), y1 - t / 2, abs(x2 - x1), t, color)


def _text(slide, x, y, w, h, text, size=10, bold=False, color=INK, align=PP_ALIGN.LEFT,
          anchor=MSO_ANCHOR.TOP, italic=False, spacing=None, caps=False):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    paras = text if isinstance(text, list) else [text]
    for i, t in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if spacing:
            p.space_after = Pt(spacing)
        runs = t if isinstance(t, tuple) else ((t, bold, color),)
        for rt in runs:
            r = p.add_run()
            r.text = str(rt[0])
            f = r.font
            f.size, f.bold, f.italic, f.name = Pt(size), rt[1], italic, FONT
            f.color.rgb = rt[2]
            if caps:
                r.font._rPr.set("cap", "all")
            if caps or (spacing and spacing < 0):
                r.font._rPr.set("spc", "60")
    return tb


def _bullets(slide, x, y, w, h, items, size=9.5, color=INK, space=3.5, bullet="■", bcolor="F2A51A"):
    """items: str or (bold_lead, rest)."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, t in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space)
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(Emu(Inches(0.16))))
        pPr.set("indent", str(-Emu(Inches(0.16))))
        bu_clr = pPr.makeelement(qn("a:buClr"), {})
        bu_clr.append(bu_clr.makeelement(qn("a:srgbClr"), {"val": bcolor}))
        pPr.append(bu_clr)
        bsz = pPr.makeelement(qn("a:buSzPct"), {"val": "70000"})
        pPr.append(bsz)
        pPr.append(pPr.makeelement(qn("a:buChar"), {"char": bullet}))
        parts = t if isinstance(t, tuple) else (None, t)
        if parts[0]:
            r = p.add_run()
            r.text = str(parts[0]) + " "
            r.font.size, r.font.name, r.font.bold = Pt(size), FONT, True
            r.font.color.rgb = NAVY
        r = p.add_run()
        r.text = str(parts[1])
        r.font.size, r.font.name = Pt(size), FONT
        r.font.color.rgb = color
    return tb


def _panel(slide, x, y, w, title, sub=None):
    """Banking panel header: navy small-caps label with a hairline under it. Returns body y."""
    _text(slide, x, y, w, 0.22, title, size=10, bold=True, color=NAVY, caps=True)
    if sub:
        _text(slide, x, y, w, 0.22, sub, size=8, color=MUTED, align=PP_ALIGN.RIGHT, italic=True)
    _line(slide, x, y + 0.25, x + w, y + 0.25, NAVY, 1.0)
    return y + 0.33


def _cell_border(cell, side, color="DDE2EA", w=6350):
    tcPr = cell._tc.get_or_add_tcPr()
    tag = {"top": "a:lnT", "bottom": "a:lnB", "left": "a:lnL", "right": "a:lnR"}[side]
    for el in tcPr.findall(qn(tag)):
        tcPr.remove(el)
    ln = tcPr.makeelement(qn(tag), {"w": str(w), "cap": "flat", "cmpd": "sng", "algn": "ctr"})
    if color is None:
        ln.append(ln.makeelement(qn("a:noFill"), {}))
    else:
        sf = ln.makeelement(qn("a:solidFill"), {})
        sf.append(sf.makeelement(qn("a:srgbClr"), {"val": color}))
        ln.append(sf)
    tcPr.append(ln)


def _table(slide, x, y, w, rows, header=None, col_w=None, size=9, row_h=0.235, bold_rows=(),
           total_rows=(), align=None, fills=None, header_fill=NAVY, first_bold=False, wrap=False,
           header_h=None, key_col=False):
    """Banking table: navy header, hairline row rules, bold/total rows with a navy top rule.

    ``align``: per-column 'l'/'r'/'c' (default: first column left, others right).
    ``fills``: optional {(r, c): RGBColor} for heat-map cells (r indexes body rows).
    """
    n_rows = len(rows) + (1 if header else 0)
    n_cols = len(header) if header else len(rows[0])
    shp = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(row_h * n_rows))
    tbl = shp.table
    tblPr = tbl._tbl.tblPr
    for el in tblPr.findall(qn("a:tableStyleId")):
        tblPr.remove(el)
    tbl.first_row = False
    tbl.horz_banding = False
    widths = col_w or [w / n_cols] * n_cols
    for j, cw in enumerate(widths):
        tbl.columns[j].width = Inches(cw)
    align = align or (["l"] + ["r"] * (n_cols - 1))
    al = {"l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER}
    all_rows = ([header] if header else []) + [list(r) for r in rows]
    for i, row in enumerate(all_rows):
        is_head = header is not None and i == 0
        tbl.rows[i].height = Inches(header_h if (is_head and header_h) else row_h)
        bi = i - (1 if header else 0)
        is_total = bi in total_rows
        is_bold = is_total or bi in bold_rows
        for j in range(n_cols):
            val = row[j] if j < len(row) else ""
            c = tbl.cell(i, j)
            c.margin_left = c.margin_right = Inches(0.06)
            c.margin_top = c.margin_bottom = Inches(0.01)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.fill.solid()
            if is_head:
                c.fill.fore_color.rgb = header_fill
            elif fills and (bi, j) in fills:
                c.fill.fore_color.rgb = fills[(bi, j)]
            elif is_total:
                c.fill.fore_color.rgb = LIGHT
            else:
                c.fill.fore_color.rgb = WHITE
            for side in ("left", "right"):
                _cell_border(c, side, None, 0)
            _cell_border(c, "top", "0B1F3A" if is_total else None, 9525 if is_total else 0)
            _cell_border(c, "bottom", "DDE2EA" if not is_head else None, 6350)
            tf = c.text_frame
            tf.word_wrap = wrap or j == 0
            p = tf.paragraphs[0]
            p.alignment = al[align[j] if not is_head or j > 0 else "l"] if not is_head else (
                PP_ALIGN.LEFT if align[j] == "l" else PP_ALIGN.RIGHT if align[j] == "r" else PP_ALIGN.CENTER)
            r = p.add_run()
            r.text = str(val)
            r.font.size, r.font.name = Pt(size if not is_head else size - 0.5), FONT
            r.font.bold = is_head or is_bold or (first_bold and j == 0)
            r.font.color.rgb = WHITE if is_head else (NAVY if is_bold else (SLATE if key_col and j == 0 else INK))
    return shp


def _kv(slide, x, y, w, rows, size=9, row_h=0.235, k_w=None, bold_rows=()):
    k_w = k_w or w * 0.48
    return _table(slide, x, y, w, rows, col_w=[k_w, w - k_w], size=size, row_h=row_h, first_bold=False,
                  bold_rows=bold_rows, align=["l", "l"], key_col=True)


def _chart(slide, kind, x, y, w, h, cats, series, legend=True, number_format=None, colors=None,
           labels=False, label_fmt=None, gap=60, overlap=None, font=8, axis_title=None, legend_pos="b",
           line_w=2.0, val_axis=True, max_v=None, min_v=None, smooth=False):
    cd = CategoryChartData()
    cd.categories = cats
    for name, vals in series:
        cd.add_series(name, vals)
    gf = slide.shapes.add_chart(kind, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    ch.has_title = False
    ch.font.size = Pt(font)
    ch.font.name = FONT
    ch.font.color.rgb = SLATE
    ch.has_legend = legend and len(series) > 1
    if ch.has_legend:
        ch.legend.position = {"b": XL_LEGEND_POSITION.BOTTOM, "t": XL_LEGEND_POSITION.TOP,
                              "r": XL_LEGEND_POSITION.RIGHT}[legend_pos]
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(font)
    colors = colors or SERIES
    plot = ch.plots[0]
    try:
        plot.gap_width = gap
        if overlap is not None:
            plot.overlap = overlap
    except Exception:  # noqa: BLE001
        pass
    is_line = kind in (XL_CHART_TYPE.LINE, XL_CHART_TYPE.LINE_MARKERS)
    for i, ser in enumerate(plot.series):
        col = colors[i % len(colors)]
        if is_line:
            ser.format.line.color.rgb = col
            ser.format.line.width = Pt(line_w)
            ser.smooth = smooth
            try:
                from pptx.enum.chart import XL_MARKER_STYLE
                ser.marker.style = XL_MARKER_STYLE.NONE
            except Exception:  # noqa: BLE001
                pass
        else:
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = col
            ser.format.line.fill.background()
            ser.invert_if_negative = False
    try:
        va = ch.value_axis
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = GRID
        va.major_gridlines.format.line.width = Pt(0.5)
        va.format.line.fill.background()
        va.tick_labels.font.size = Pt(font)
        if number_format:
            va.tick_labels.number_format = number_format
            va.tick_labels.number_format_is_linked = False
        if max_v is not None:
            va.maximum_scale = max_v
        if min_v is not None:
            va.minimum_scale = min_v
        va.visible = val_axis
        if axis_title:
            va.has_title = True
            va.axis_title.text_frame.text = axis_title
            r = va.axis_title.text_frame.paragraphs[0].runs[0]
            r.font.size, r.font.bold, r.font.color.rgb = Pt(font), False, SLATE
        ca = ch.category_axis
        ca.format.line.color.rgb = GRID
        ca.tick_labels.font.size = Pt(font)
        ca.has_major_gridlines = False
        ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    except Exception:  # noqa: BLE001
        pass
    if labels:
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.font.size = Pt(font - 0.5)
        dl.font.color.rgb = INK
        if label_fmt:
            dl.number_format = label_fmt
            dl.number_format_is_linked = False
        try:
            dl.position = XL_LABEL_POSITION.OUTSIDE_END if kind in (
                XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.BAR_CLUSTERED) else XL_LABEL_POSITION.CENTER
        except Exception:  # noqa: BLE001
            pass
    return ch


def _tile(slide, x, y, w, h, label, value, sub="", dark=False, accent=AMBER):
    _rect(slide, x, y, w, h, NAVY if dark else LIGHT)
    _rect(slide, x, y, 0.05, h, accent)
    _text(slide, x + 0.15, y + 0.09, w - 0.25, 0.2, label, size=7.5, bold=True,
          color=AMBER if dark else SLATE, caps=True)
    vs = 17 if h >= 0.85 else 15
    if len(str(value)) > 10:
        vs -= 3
    _text(slide, x + 0.15, y + 0.29, w - 0.25, 0.35, value, size=vs, bold=True, color=WHITE if dark else NAVY)
    if sub:
        _text(slide, x + 0.15, y + h - 0.25, w - 0.25, 0.2, sub, size=7.5, color=GRID if dark else SLATE)


def _picture_fit(slide, path, x, y, w, h):
    """Add a picture cropped to fill the box exactly (centre crop)."""
    from PIL import Image
    with Image.open(path) as im:
        iw, ih = im.size
    pic = slide.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
    box, img = w / h, iw / ih
    if img > box:     # too wide: crop left/right
        c = (1 - box / img) / 2
        pic.crop_left = pic.crop_right = c
    else:
        c = (1 - img / box) / 2
        pic.crop_top = pic.crop_bottom = c
    return pic


# =============================================================================== chrome
class _Deck:
    def __init__(self, name: str):
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(W), Inches(H)
        self.blank = self.prs.slide_layouts[6]
        self.name = name
        self.toc: list[tuple[str, int]] = []

    def slide(self, section: str | None, title: str, sub: str | None = None, source: str | None = None):
        sl = self.prs.slides.add_slide(self.blank)
        n = len(self.prs.slides)
        if section:
            if not self.toc or self.toc[-1][0] != section:
                self.toc.append((section, n))
            # section tracker
            x = M
            for s in SECTIONS:
                active = s == section
                tw = 0.13 + 0.068 * len(s)
                _text(sl, x, 0.2, tw, 0.18, s, size=7.5, bold=active, color=NAVY if active else MUTED, caps=True)
                if active:
                    _rect(sl, x, 0.4, tw - 0.08, 0.035, AMBER)
                x += tw + 0.12
            _text(sl, W - M - 3.5, 0.2, 3.5, 0.18, self.name, size=7.5, color=MUTED, align=PP_ALIGN.RIGHT, caps=True)
        _text(sl, M, 0.55, W - 2 * M, 0.45, title, size=19, bold=True, color=NAVY)
        if sub:
            _text(sl, M, 0.98, W - 2 * M, 0.25, sub, size=10, color=SLATE)
        _line(sl, M, 1.28, W - M, 1.28, GRID, 0.75)
        # footer
        _line(sl, M, 7.12, W - M, 7.12, GRID, 0.5)
        _text(sl, M, 7.17, 9, 0.18, f"Confidential  |  {self.name}  |  Screening-level draft prepared from public data "
              "and benchmark assumptions; not an offer to sell or a solicitation", size=7, color=MUTED)
        _text(sl, W - M - 0.6, 7.17, 0.6, 0.18, str(n), size=7.5, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
        if source:
            _text(sl, M, 6.93, W - 2 * M, 0.17, "Source: " + source, size=7, color=MUTED, italic=True)
        return sl


# =============================================================================== data helpers
def _f(x, nd=1):
    v = _num(x)
    return NA if v is None else f"{v:,.{nd}f}"


def _m(x, nd=1):
    v = _num(x)
    return NA if v is None else (f"({abs(v) / 1e6:,.{nd}f})" if v < 0 else f"{v / 1e6:,.{nd}f}")


def _pct(x, nd=1):
    return cim._pct(x, nd)


def _x(x):
    return cim._x(x)


def _ops(fin) -> list[dict]:
    return [r for r in _annual_records(fin) if (_num(r.get("op_year", r.get("year"))) or 0) > 0]


def _op_year(r):
    return int(_num(r.get("op_year")) or 0) or None


def _sensitivities(project: dict, case: str, base_irr: float | None) -> dict:
    """Tornado + PPA x capex grid of sponsor equity IRR. Empty dict if finance is unavailable."""
    try:
        from . import finance
    except Exception:  # noqa: BLE001
        return {}
    if base_irr is None:
        return {}
    fi0 = finance.finance_inputs(project)

    def run(mut=None, case_=case):
        p = copy.deepcopy(project)
        fi = p.setdefault("finance_inputs", {})
        if mut:
            mut(fi)
        try:
            s = finance.run_finance(p, case_)["summary"]
            return _num(s.get("sponsor_equity_irr", s.get("equity_irr")))
        except Exception:  # noqa: BLE001
            return None

    def scale(keys, k):
        def f(fi):
            for key in keys:
                if _num(fi0.get(key)) is not None:
                    fi[key] = fi0[key] * k
        return f

    capex = list(getattr(finance, "CAPEX_KEYS", ["pv_capex_per_wdc", "bess_capex_per_kwh"]))
    opex = ["pv_opex_per_kwdc_yr", "bess_opex_per_kwh_yr", "land_lease_per_acre_yr"]
    tornado = []
    specs = [("Capex ±10%", scale(capex, 0.9), scale(capex, 1.1)),
             ("PPA price ±10%", scale(["ppa_price_mwh"], 1.1), scale(["ppa_price_mwh"], 0.9)),
             ("Opex ±10%", scale(opex, 0.9), scale(opex, 1.1)),
             ("Merchant price ±25%", scale(["merchant_price_mwh"], 1.25), scale(["merchant_price_mwh"], 0.75)),
             ("Debt rate ±100 bp", lambda fi: fi.update(debt_rate_pct=fi0["debt_rate_pct"] - 1),
              lambda fi: fi.update(debt_rate_pct=fi0["debt_rate_pct"] + 1))]
    if _g(project, "storage", "enabled"):
        bk = "bess_toll_per_kw_month"
        if _num(fi0.get(bk)):
            specs.append(("BESS toll ±10%", scale([bk], 1.1), scale([bk], 0.9)))
    for lbl, up, dn in specs:
        hi, lo = run(up), run(dn)
        if hi is not None and lo is not None:
            tornado.append((lbl, lo, hi))
    p90 = run(None, "P90")
    if p90 is not None:
        tornado.append(("Energy P50 → P90", p90, base_irr))
    tornado.sort(key=lambda t: abs(t[2] - t[1]), reverse=True)
    steps = (-0.10, 0.0, 0.10)
    grid = [[run(lambda fi, dp=dp, dc=dc: (scale(["ppa_price_mwh"], 1 + dp)(fi), scale(capex, 1 + dc)(fi)))
             for dc in steps] for dp in steps]
    return {"tornado": tornado, "grid": grid, "steps": steps, "base": base_irr}


# =============================================================================== imagery
def _maps(project: dict, rows_lonlat, tmp: str, imagery) -> dict:
    """Fetch basemaps and render the cover, context and site maps. {} when imagery is off."""
    if imagery is False or os.environ.get("CIM_NO_IMAGERY"):
        return {}
    poly = _g(project, "site", "polygon_lonlat")
    if not poly:
        return {}
    try:
        from . import deck_maps, imagery as im
    except Exception:  # noqa: BLE001
        return {}
    providers = imagery if isinstance(imagery, (list, tuple)) else ("google", "esri", "sentinel2")
    out = {}
    lons, lats = [p[0] for p in poly], [p[1] for p in poly]
    clon, clat = (min(lons) + max(lons)) / 2, (min(lats) + max(lats)) / 2
    site_w_m = (max(lons) - min(lons)) * 111_320 * math.cos(math.radians(clat))
    site_h_m = (max(lats) - min(lats)) * 110_950
    try:
        b = im.bounds_for_polygon(poly, pad=0.10, aspect=5.6 / 5.2)
        bm = im.fetch_basemap(b, 1500, providers)
        if bm is None:
            return {}
        out["source"] = bm.attribution + (f" ({bm.note})" if bm.note else "")
        out["site_layout"] = deck_maps.site_map(bm, project, os.path.join(tmp, "site_layout.jpg"), rows_lonlat, 5.6)
        bw = im.fetch_basemap(im.bounds_for_polygon(poly, pad=0.18, aspect=1.5), 1300, providers)
        if bw:
            out["site_wide"] = deck_maps.site_map(bw, project, os.path.join(tmp, "site_wide.jpg"), None, 4.4,
                                                  layout=False)
        # regional context: fit site + POI candidates
        ic = _g(project, "interconnection", default={})
        pts = [(clon, clat)] + [(a["lon"], a["lat"]) for a in (_g(ic, "alternatives", default=[]) or [])
                                if a.get("lon") is not None]
        if _num(_g(ic, "lon")) is not None:
            pts.append((ic["lon"], ic["lat"]))
        half = max(6000.0, 2.2 * max(site_w_m, site_h_m))
        for lo, la in pts:
            dx = abs(lo - clon) * 111_320 * math.cos(math.radians(clat))
            dy = abs(la - clat) * 110_950 * 1.2
            half = max(half, 1.25 * max(dx, dy))
        bm2 = im.fetch_basemap(im.view_bounds(clon, clat, min(half, 40_000), 7.55 / 5.3), 1700, providers)
        if bm2:
            out["context"] = deck_maps.context_map(bm2, project, os.path.join(tmp, "context.jpg"), 7.55)
        cw = max(4500.0, 3.2 * max(site_w_m, site_h_m))
        bm3 = im.fetch_basemap(im.view_bounds(clon - cw / 111_320 / math.cos(math.radians(clat)) * 0.45, clat,
                                              cw, W / H), 2200, providers)
        if bm3:
            out["cover"] = deck_maps.cover_image(bm3, project, os.path.join(tmp, "cover.jpg"))
    except Exception:  # noqa: BLE001
        pass
    return out


# =============================================================================== deck
def build_cim_pptx(project: dict, fin: dict | None, path: str, site_png: str | None = None,
                   rows_lonlat: list | None = None, imagery=None, sensitivities: bool = True) -> str:
    """Build the CIM deck. ``imagery``: None/True = fetch satellite basemaps (Google key, Esri,
    Sentinel-2), False = vector site plan only, or a tuple of provider names."""
    project = project or {}
    c = cim._content(project, fin)
    s = _summary(fin)
    name = c["name"]
    D = _Deck(name)
    D.prs.core_properties.title = f"{name} — Confidential Information Memorandum"
    D.prs.core_properties.subject = "Solar + storage project CIM (screening draft)"
    tmp = tempfile.mkdtemp(prefix="cimdeck_")
    if site_png is None or not os.path.exists(site_png):
        try:
            site_png = cim.render_site_png(project, os.path.join(tmp, "site.png"), rows_lonlat=rows_lonlat)
        except Exception:  # noqa: BLE001
            site_png = None
    maps = _maps(project, rows_lonlat, tmp, imagery)
    img_src = maps.get("source", "")

    loc = _g(project, "location", default={})
    st_ = _g(project, "site", default={})
    d = _g(project, "design", default={})
    sto = _g(project, "storage", default={})
    prod = _g(project, "production", default={})
    ic = _g(project, "interconnection", default={})
    fi = _g(project, "finance_inputs", default={})
    st_on = bool(_g(sto, "enabled", default=False))
    mwdc, mwac = _num(_g(d, "mwdc")), _num(_g(d, "mwac"))
    p50 = _num(_g(prod, "p50_mwh"))
    eirr = _num(s.get("sponsor_equity_irr", s.get("equity_irr")))
    ops = _ops(fin)
    location = c["snapshot"][0][1]
    cod = int(_num(_g(fi, "cod_year")) or 0) or None
    merchant_only = "merchant only" in str(_g(fi, "revenue_mode", default="")).lower()
    tax_src = "Model outputs (core.finance); benchmark assumptions with ranges on Inputs"

    # ------------------------------------------------------------------ 1 cover
    sl = D.prs.slides.add_slide(D.blank)
    if maps.get("cover"):
        _picture_fit(sl, maps["cover"], 0, 0, W, H)
    else:
        _rect(sl, 0, 0, W, H, NAVY)
        if site_png:
            _picture_fit(sl, site_png, 7.2, 0.9, 5.6, 5.6)
    _rect(sl, 0.8, 1.55, 0.06, 2.35, AMBER)
    _text(sl, 1.05, 1.5, 6.5, 0.25, "Confidential information memorandum", size=11, bold=True, color=AMBER, caps=True)
    _text(sl, 1.05, 1.85, 6.8, 1.1, name, size=44, bold=True, color=WHITE)
    _text(sl, 1.05, 2.95, 6.8, 0.4, c["subtitle"].split("  |  ")[0], size=17, color=WHITE)
    _text(sl, 1.05, 3.38, 6.8, 0.35, location + (f"  ·  Target COD {cod}" if cod else ""), size=13, color=GRID)
    figs = [(f"{mwdc or 0:,.0f}", "MWdc solar"), (f"{mwac or 0:,.0f}", "MWac")]
    if st_on:
        figs.append((f"{_num(_g(sto, 'mwh')) or 0:,.0f}", "MWh storage"))
    if p50:
        figs.append((f"{p50 / 1000:,.0f}", "GWh / yr (P50)"))
    for i, (v, lbl) in enumerate(figs):
        x = 1.05 + i * 1.65
        _text(sl, x, 4.55, 1.6, 0.5, v, size=28, bold=True, color=WHITE)
        _text(sl, x, 5.08, 1.6, 0.25, lbl, size=9.5, color=AMBER, caps=True)
    _line(sl, 1.05, 5.55, 1.05 + 1.65 * len(figs) - 0.3, 5.55, RGBColor(0x5B, 0x6E, 0x96), 0.75)
    _text(sl, 1.05, 5.7, 6.0, 0.3, c["date"] + "  ·  Strictly private and confidential", size=10, color=GRID)

    # ------------------------------------------------------------------ 2 notice + contents
    sl = D.slide(None, "Notice to recipients and contents")
    y = _panel(sl, M, TOP, 5.6, "Contents")
    contents_y = y
    y = _panel(sl, 6.6, TOP, W - M - 6.6, "Important notice")
    notice = [
        c["disclaimer"],
        "Energy estimates, costs, revenues and returns are screening estimates produced by an automated "
        "model from public data (terrain, solar resource, grid and market data) and benchmark market "
        "assumptions. They are not engineering, legal, tax or accounting advice and have not been verified.",
        "Satellite imagery is shown for orientation only and may not reflect current conditions. "
        "Points of interconnection, capacity and costs are unverified and subject to utility studies.",
        "Recipients should rely solely on their own investigation and on definitive agreements, if any, "
        "and should not treat this document as a forecast of future results.",
    ]
    _text(sl, 6.6, y + 0.05, W - M - 6.6, 4.5, notice, size=9, color=SLATE, spacing=7)
    toc_slide = sl

    # ------------------------------------------------------------------ 3 executive summary
    ppa_term = _num(_g(fi, "ppa_term_yrs"))
    exec_title = (f"{name}: a {mwdc or 0:,.0f} MWdc solar" + (f" + {_num(_g(sto, 'mwh')) or 0:,.0f} MWh storage"
                  if st_on else "") + f" project in {location}" +
                  (f" targeting a {_pct(eirr)} sponsor IRR" if eirr is not None else ""))
    sl = D.slide("Summary", "Executive summary", exec_title,
                 source=f"{tax_src}. {img_src}".strip())
    y = _panel(sl, M, TOP, 6.0, "Transaction overview")
    tx = [("Project", f"{name}, {location}"),
          ("Technology", f"{_g(d, 'technology', default=NA)}, {_f(_g(d, 'module_w'), 0)} W modules"),
          ("Capacity", f"{_f(mwdc)} MWdc / {_f(mwac)} MWac (DC/AC {_f(_g(d, 'dc_ac_ratio'), 2)})"),
          ("Storage", f"{_f(_g(sto, 'mw'), 0)} MW / {_f(_g(sto, 'mwh'), 0)} MWh ({_f(_g(sto, 'duration_h'), 0)}-hr)"
           if st_on else "None"),
          ("P50 / P90 energy (yr 1)", f"{_f(p50 / 1000 if p50 else None)} / "
                                       f"{_f((_num(_g(prod, 'p90_mwh')) or 0) / 1000)} GWh"),
          ("PV revenue", cim._revenue_structure(fi))]
    if st_on:
        tx.append(("BESS revenue", cim._bess_revenue(project)))
    tx += [("Interconnection", f"{_g(ic, 'name', default=NA)}, {_f(_g(ic, 'distance_mi'))} mi gen-tie"),
           ("Tax credit", c["key_fin"][3][1]),
           ("Total project cost", f"{_money(s.get('total_project_cost') or s.get('total_capex'))}"
                                  + (f" (${(_num(s.get('total_capex')) or 0) / (mwdc * 1e6):.2f}/Wdc capex)"
                                     if mwdc and _num(s.get('total_capex')) else "")),
           ("Target COD", str(cod or NA))]
    _kv(sl, M, y, 6.0, tx, size=8.5, row_h=0.228, k_w=1.65)
    y2 = y + 0.228 * len(tx) + 0.2
    y2 = _panel(sl, M, y2, 6.0, "Investment highlights")
    hl = []
    for h_ in c["highlights"][:5]:
        lead, _, rest = h_.partition(": ")
        hl.append((lead + ":", rest) if rest and len(lead) < 40 else (None, h_))
    _bullets(sl, M, y2, 6.0, BOT - y2, hl, size=8.5, space=2.5)
    # right: KPI tiles + aerial + capital stack
    xr = M + 6.3
    wr = W - M - xr
    tiles = [("Sponsor equity IRR", _pct(eirr), "after-tax, levered", True),
             ("Project IRR", _pct(s.get("project_irr_after_tax")), "after-tax, unlevered", False),
             ("Min DSCR", _x(s.get("min_dscr")), f"P50; P99 {_x(s.get('min_dscr_p99'))}", False),
             ("Total capex", _money(s.get("total_capex")),
              f"${(_num(s.get('total_capex')) or 0) / (mwdc * 1e6):.2f}/Wdc" if mwdc and s.get("total_capex") else "",
              False),
             ("Year-1 EBITDA", _money(s.get("year1_ebitda")), f"revenue {_money(s.get('year1_revenue'))}", False),
             ("LCOE", f"${_f(s.get('lcoe_mwh'))}" if _num(s.get("lcoe_mwh")) else NA, "per MWh, nominal", False)]
    tw_ = (wr - 2 * 0.12) / 3
    for i, (lbl, v, sub, dark) in enumerate(tiles):
        _tile(sl, xr + (i % 3) * (tw_ + 0.12), TOP + (i // 3) * 0.92, tw_, 0.82, lbl, v, sub, dark=dark)
    yy = TOP + 1.92
    img = maps.get("site_layout") or site_png
    if img:
        _picture_fit(sl, img, xr, yy, 3.4, BOT - yy)
        _rect(sl, xr, BOT - 0.26, 3.4, 0.26, NAVY)
        _text(sl, xr + 0.08, BOT - 0.23, 3.3, 0.2, f"Site: {_f(_g(st_, 'gross_acres'), 0)} acres · "
              f"{_f(_g(d, 'num_rows'), 0)} rows" + (" · BESS yard" if st_on else ""), size=7.5, color=WHITE)
    xs = xr + 3.55
    ws = W - M - xs
    y3 = _panel(sl, xs, yy, ws, "Sources of funds")
    if c["sources"]:
        tot = sum(v for _, v in c["sources"]) or 1
        _chart(sl, XL_CHART_TYPE.DOUGHNUT, xs - 0.1, y3 - 0.05, ws + 0.2, 1.95,
               ["%s" % k for k, _ in c["sources"]], [("Sources", [round(v / 1e6, 1) for _, v in c["sources"]])],
               legend=False)
        ch = sl.shapes[-1].chart
        pts = ch.plots[0].series[0].points
        for i in range(len(c["sources"])):
            pts[i].format.fill.solid()
            pts[i].format.fill.fore_color.rgb = SERIES[i % len(SERIES)]
        rows = [(k, f"${v / 1e6:,.0f}M", f"{v / tot * 100:.0f}%") for k, v in c["sources"]]
        _table(sl, xs, y3 + 1.95, ws, rows, col_w=[ws - 1.15, 0.65, 0.5], size=7.5, row_h=0.2)
    else:
        _text(sl, xs, y3, ws, 0.3, "Finance model not run", size=9, color=SLATE)

    # ------------------------------------------------------------------ 4 investment highlights
    sl = D.slide("Summary", "Key investment highlights",
                 "Scale, resource quality, contracted cash flows and tax-credit value underpin the investment case",
                 source=tax_src)
    contracted_share = None
    if ops and not merchant_only:
        horizon = [r for r in ops if (_op_year(r) or 99) <= (ppa_term or 20)]
        tot = sum(_num(r.get("total_revenue")) or 0 for r in horizon)
        mer = sum(_num(r.get("merchant_revenue")) or 0 for r in horizon)
        contracted_share = 1 - mer / tot if tot else None
    gross_ = _num(_g(st_, "gross_acres"))
    ic_cost = sum(_num(_g(ic, k)) or 0 for k in ("est_gen_tie_cost", "est_poi_cost", "est_upgrade_risk_cost"))
    credit_val = _num(s.get("itc_proceeds")) or _num(s.get("ptc_proceeds_total_nominal")) or _num(s.get("itc_amount"))
    hls = [
        ("01", "Utility-scale platform", f"{mwdc or 0:,.0f} MWdc",
         f"{_f(mwac, 0)} MWac {str(_g(d, 'technology', default='')).lower()} on {_f(_g(st_, 'buildable_acres'), 0)} "
         f"buildable acres" + (f", with a co-located {_f(_g(sto, 'mw'), 0)} MW / {_f(_g(sto, 'mwh'), 0)} MWh BESS"
                               if st_on else "") + "."),
        ("02", "High-quality solar resource", f"{_f(_g(prod, 'specific_yield_kwh_kwp'), 0)} kWh/kWp",
         f"{_pct(_g(prod, 'capacity_factor_ac_pct'))} AC capacity factor; P99 within "
         f"{(1 - (_num(_g(prod, 'p99_mwh')) or 0) / p50) * 100:.0f}% of P50." if p50 else "Modelled resource."),
        ("03", "Contracted cash flows", _pct(contracted_share, 0) if contracted_share is not None else "Merchant",
         (f"of revenue contracted over the {ppa_term:.0f}-year PPA at ${_f(_g(fi, 'ppa_price_mwh'), 2)}/MWh"
          + (" and BESS toll" if st_on else "") + "." if contracted_share is not None and ppa_term else
          "Merchant revenue profile; hedge or offtake to be marketed.")),
        ("04", "Identified grid access", f"{_f(_g(ic, 'voltage_kv'), 0)} kV",
         f"{_f(_g(ic, 'distance_mi'))}-mile gen-tie to {_g(ic, 'name', default='the POI')}; "
         f"est. {_money(ic_cost) if ic_cost else _money(_num(_g(fi, 'interconnection_fixed')))} interconnection cost."),
        ("05", "Federal tax-credit support", _money(credit_val),
         f"{s.get('credit_type', 'ITC')} monetized via {str(s.get('tax_structure', 'transfer')).lower()}"
         + (f" ({_pct(s.get('itc_rate'), 0)} ITC)" if _num(s.get("itc_rate")) else "") + "."),
        ("06", "Attractive risk-adjusted returns", _pct(eirr),
         f"after-tax sponsor IRR with {_x(s.get('min_dscr'))} min DSCR, {_pct(s.get('gearing_pct'), 0)} gearing and "
         f"{_x(s.get('llcr'))} LLCR."),
    ]
    facts = [
        [("Gross / buildable acres", f"{_f(gross_, 0)} / {_f(_g(st_, 'buildable_acres'), 0)}"),
         ("Modules", f"{_f(_g(d, 'modules'), 0)} × {_f(_g(d, 'module_w'), 0)} W")],
        [("P50 / P99 (yr 1)", f"{_f(p50 / 1000 if p50 else None)} / {_f((_num(_g(prod, 'p99_mwh')) or 0) / 1000)} GWh"),
         ("Uncertainty (σ, 1-yr)", f"{_f(_g(prod, 'sigma_total_pct'), 2)}%")],
        [("PPA term / escalator", f"{_f(ppa_term, 0)} yrs / {_f(_g(fi, 'ppa_escalator_pct'))}%" if not merchant_only else "n/a"),
         ("Year-1 revenue", _money(s.get("year1_revenue")))],
        [("Gen-tie", f"{_f(_g(ic, 'distance_mi'))} mi"),
         ("POI candidates screened", str(len(_g(ic, "alternatives", default=[]) or []) or NA))],
        [("Credit amount (face)", _money(s.get("itc_amount") or s.get("ptc_total_nominal"))),
         ("Transfer price", f"${_f(_g(fi, 'itc_transfer_price'), 2)}" if s.get("credit_type") == "ITC"
          else f"${_f(_g(fi, 'ptc_transfer_price'), 2)}")],
        [("Equity NPV", _money(s.get("equity_npv"))),
         ("Project IRR (after-tax)", _pct(s.get("project_irr_after_tax")))],
    ]
    cw_, ch_ = (W - 2 * M - 2 * 0.25) / 3, 2.55
    for i, (num, head, stat, body) in enumerate(hls):
        x = M + (i % 3) * (cw_ + 0.25)
        y = TOP + 0.05 + (i // 3) * (ch_ + 0.22)
        _rect(sl, x, y, cw_, ch_, LIGHT)
        _rect(sl, x, y, cw_, 0.05, AMBER if i % 2 == 0 else TEAL)
        _text(sl, x + 0.22, y + 0.25, 0.6, 0.3, num, size=11, bold=True, color=AMBER)
        _text(sl, x + 0.75, y + 0.25, cw_ - 0.95, 0.3, head, size=12, bold=True, color=NAVY)
        _text(sl, x + 0.22, y + 0.78, cw_ - 0.44, 0.6, stat, size=28, bold=True, color=NAVY)
        _line(sl, x + 0.22, y + 1.47, x + cw_ - 0.22, y + 1.47, GRID, 0.75)
        _text(sl, x + 0.22, y + 1.58, cw_ - 0.44, 0.5, body, size=9, color=INK)
        for k, (fl, fv) in enumerate(facts[i]):
            fy = y + ch_ - 0.52 + k * 0.22
            _text(sl, x + 0.22, fy, 2.0, 0.2, fl, size=8, color=SLATE)
            _text(sl, x + cw_ - 2.22, fy, 2.0, 0.2, fv, size=8, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)

    # ------------------------------------------------------------------ 5 site overview
    gross = _num(_g(st_, "gross_acres"))
    sl = D.slide("Site", "Site overview",
                 f"{_f(gross, 0)}-acre site in {location}, {_f(_g(ic, 'distance_mi'))} miles from a "
                 f"{_f(_g(ic, 'voltage_kv'), 0)} kV point of interconnection",
                 source=(img_src + ". " if img_src else "") + "Site boundary as drawn; POI candidates from "
                 + str(_g(ic, "source", default="OpenStreetMap / HIFLD")))
    if maps.get("context"):
        _picture_fit(sl, maps["context"], M, TOP, 7.55, BOT - TOP)
        lx, ly = M + 0.12, TOP + 0.12
        _rect(sl, lx, ly, 2.05, 0.82, WHITE)
        legend = [("Site boundary", AMBER, MSO_SHAPE.RECTANGLE), ("Selected POI / gen-tie", TEAL, MSO_SHAPE.STAR_5_POINT),
                  ("Other POI candidates", WHITE, MSO_SHAPE.RECTANGLE)]
        for i, (lbl, col, shp) in enumerate(legend):
            _rect(sl, lx + 0.1, ly + 0.1 + i * 0.23, 0.14, 0.14, col, line=NAVY if col == WHITE else None, shape=shp)
            _text(sl, lx + 0.33, ly + 0.085 + i * 0.23, 1.7, 0.18, lbl, size=7.5, color=INK)
    else:
        _rect(sl, M, TOP, 7.55, BOT - TOP, LIGHT)
        if site_png:
            _picture_fit(sl, site_png, M + 0.2, TOP + 0.2, 7.15, BOT - TOP - 0.4)
    xr = M + 7.8
    wr = W - M - xr
    y = _panel(sl, xr, TOP, wr, "Location and land")
    lat, lon = _num(_g(loc, "lat")), _num(_g(loc, "lon"))
    ec = _g(project, "incentives", "energy_community")
    rows = [("Location", location),
            ("Coordinates", f"{lat:.4f}, {lon:.4f}" if lat is not None and lon is not None else NA),
            ("Gross / buildable area", f"{_f(gross, 0)} / {_f(_g(st_, 'buildable_acres'), 0)} acres"),
            ("Mean / P95 slope", f"{_f(_g(st_, 'mean_slope_pct'))}% / {_f(_g(st_, 'p95_slope_pct'))}%"),
            ("Mean elevation", f"{_f(_g(st_, 'elevation_m_mean'), 0)} m"),
            ("Energy community", (ec or {}).get("status", NA) if isinstance(ec, dict) else NA),
            ("Wetland / flood exclusions", f"{_f(_g(st_, 'excluded_wetland_acres'), 0) if _g(st_, 'excluded_wetland_acres') is not None else 'n/s'}"
                                           f" / {_f(_g(st_, 'excluded_flood_acres'), 0) if _g(st_, 'excluded_flood_acres') is not None else 'n/s'} acres")]
    _kv(sl, xr, y, wr, rows, size=8.5, k_w=1.85)
    y = y + 0.235 * len(rows) + 0.2
    if maps.get("site_wide"):
        y = _panel(sl, xr, y, wr, "Site aerial", "boundary as drawn")
        _picture_fit(sl, maps["site_wide"], xr, y, wr, BOT - y)
    else:
        y = _panel(sl, xr, y, wr, "Site description")
        _text(sl, xr, y, wr, BOT - y, c["site_text"], size=9, color=INK)

    # ------------------------------------------------------------------ 6 site layout & land use
    sl = D.slide("Site", "Site layout and land use",
                 (f"{_f(_g(d, 'quantities', 'units'), 0)} {_g(d, 'quantities', 'unit_label', default='trackers')}"
                  if _g(d, "quantities", "units") else
                  f"{_f(_g(d, 'num_rows'), 0)} {'tracker' if 'track' in str(_g(d, 'technology', default='')).lower() else 'fixed-tilt'} rows")
                 + f" at {_f(_g(d, 'gcr'), 2)} GCR deliver {_f(mwdc)} MWdc, "
                 f"{_f(_g(d, 'acres_per_mwdc'), 2)} acres per MWdc",
                 source=(img_src + ". " if img_src else "") + "Layout engine (core.site); slope from AWS Terrain Tiles "
                 "(USGS 3DEP in the US)")
    img = maps.get("site_layout") or site_png
    if img:
        _picture_fit(sl, img, M, TOP, 5.6, BOT - TOP)
    xr = M + 5.85
    wr2 = (W - M - xr - 0.3) / 2
    y = _panel(sl, xr, TOP, wr2, "Land-use bridge", "acres")
    sa, st_a = _num(_g(st_, "setback_acres")) or 0, _num(_g(st_, "excluded_steep_acres")) or 0
    wa, fa = _num(_g(st_, "excluded_wetland_acres")) or 0, _num(_g(st_, "excluded_flood_acres")) or 0
    ba = _num(_g(st_, "buildable_acres"))
    if gross and ba is not None:
        cats = ["Gross", "Setbacks", "Steep", "Wetland", "Flood", "Buildable"]
        vals = [gross, sa, st_a, wa, fa, ba]
        base, run_ = [], gross
        for i, v in enumerate(vals):
            if i == 0 or i == len(vals) - 1:
                base.append(0)
            else:
                run_ -= v
                base.append(max(run_, 0))
        ch = _chart(sl, XL_CHART_TYPE.COLUMN_STACKED, xr - 0.05, y, wr2 + 0.1, 2.55, cats,
                    [("base", base), ("Acres", [round(v, 0) for v in vals])], legend=False, gap=45,
                    colors=[WHITE, NAVY], number_format="#,##0", font=7.5)
        ser = ch.plots[0].series
        ser[0].format.fill.background()
        for i in (1, 2, 3, 4):
            pt = ser[1].points[i]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = AMBER
        pt = ser[1].points[5]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = TEAL
        dl = ser[1].data_labels
        dl.show_value = True
        dl.font.size = Pt(7.5)
        dl.font.bold = True
        dl.font.color.rgb = WHITE
        dl.number_format = "#,##0;;"
        dl.number_format_is_linked = False
        dl.position = XL_LABEL_POSITION.INSIDE_END
    y = y + 2.7
    y = _panel(sl, xr, y, wr2, "Terrain and constraints")
    _kv(sl, xr, y, wr2, [("Mean slope", f"{_f(_g(st_, 'mean_slope_pct'))}%"),
                          ("95th-pct slope", f"{_f(_g(st_, 'p95_slope_pct'))}%"),
                          ("Slope limit", f"{_f(_g(st_, 'slope_limit_pct'), 0)}%"),
                          ("Setback area", f"{_f(sa, 0)} acres"),
                          ("Steep exclusion", f"{_f(st_a, 0)} acres"),
                          ("Array area", f"{_f(_g(st_, 'array_acres'), 0)} acres"),
                          ("BESS yard", f"{_f(_g(sto, 'acres'))} acres" if st_on else "n/a")],
        size=8.5, k_w=1.3)
    xr2 = xr + wr2 + 0.3
    y = _panel(sl, xr2, TOP, wr2, "Array design")
    _kv(sl, xr2, y, wr2, c["design_rows"][:8], size=8.5, k_w=1.2)
    y = y + 0.235 * 8 + 0.2
    y = _panel(sl, xr2, y, wr2, "Layout commentary")
    qt = _g(d, "quantities", default={}) or {}
    _bullets(sl, xr2, y, wr2, BOT - y, [
        f"{_f(qt.get('units'), 0)} {qt.get('unit_label', 'trackers')} in {_f(qt.get('power_blocks'), 0)} power blocks "
        f"of {_f(qt.get('inverter_mwac'), 1)} MWac; {_f(qt.get('road_km'), 1)} km of roads, "
        f"{_f(qt.get('fence_km'), 1)} km of fence"
        + (f"; gen-tie routed {_f(qt.get('gentie_mi_routed'), 2)} mi" if qt.get("gentie_mi_routed") else "") + "."
        if qt else
        f"Rows run north-south with {_f(_g(d, 'row_pitch_m'))} m pitch; BESS yard sited toward the POI." if st_on else
        f"Rows laid out at {_f(_g(d, 'row_pitch_m'))} m pitch within setbacks.",
        f"Rule-of-thumb check: ~{_f(_g(d, 'rule_of_thumb_mwdc'), 0)} MWdc at 5 acres/MWac vs. "
        f"{_f(mwdc, 0)} MWdc from the detailed layout.",
        "Engineering layout, geotech and ALTA survey to confirm roads, drainage and inverter siting."],
        size=8.5, space=3)

    # ------------------------------------------------------------------ 7 technical overview & capex
    capex_total = _num(s.get("total_capex"))
    sl = D.slide("Site", "Technical overview and capital cost",
                 f"{_money(capex_total)} capex" + (f" (${capex_total / (mwdc * 1e6):.2f}/Wdc all-in)"
                                                    if capex_total and mwdc else ""),
                 source="Benchmark unit costs (Assumptions); core.finance capex build")
    y = _panel(sl, M, TOP, 4.0, "Solar PV")
    _kv(sl, M, y, 4.0, [("Technology", str(_g(d, "technology", default=NA))),
                         ("Modules", f"{_f(_g(d, 'modules'), 0)} × {_f(_g(d, 'module_w'), 0)} W"),
                         ("DC / AC", f"{_f(mwdc)} / {_f(mwac)} MW"),
                         ("DC/AC ratio · GCR", f"{_f(_g(d, 'dc_ac_ratio'), 2)} · {_f(_g(d, 'gcr'), 2)}"),
                         ("Specific yield", f"{_f(_g(prod, 'specific_yield_kwh_kwp'), 0)} kWh/kWp"),
                         ("Degradation", f"{_f(_g(fi, 'degradation_pct'), 2)}%/yr"),
                         ("Useful life", f"{_f(_g(fi, 'project_life_yrs'), 0)} years")], size=8.5, k_w=1.55)
    y = y + 0.235 * 7 + 0.2
    y = _panel(sl, M, y, 4.0, "Battery storage")
    _kv(sl, M, y, 4.0, [("Power / energy", f"{_f(_g(sto, 'mw'), 0)} MW / {_f(_g(sto, 'mwh'), 0)} MWh"),
                         ("Duration", f"{_f(_g(sto, 'duration_h'), 0)} hours"),
                         ("Revenue", cim._bess_revenue(project)),
                         ("Augmentation reserve", f"${_f(_g(fi, 'bess_augmentation_per_kwh_yr'), 2)}/kWh-yr")]
        if st_on else [("Storage", "Not included")], size=8.5, k_w=1.55)
    y = y + 0.235 * (4 if st_on else 1) + 0.2
    if ops:
        r1 = ops[0]
        ox = [("PV O&M", r1.get("pv_om")), ("BESS O&M", r1.get("bess_om")), ("BESS augmentation", r1.get("bess_augmentation")),
              ("Land lease", r1.get("land_lease")), ("Property tax", r1.get("property_tax"))]
        ox = [(k, _num(v)) for k, v in ox if _num(v)]
        tot_ox = _num(r1.get("opex")) or sum(v for _, v in ox)
        if ox and BOT - y > 1.0:
            y = _panel(sl, M, y, 4.0, "Operating costs, year 1", "$M · $/kWdc-yr")
            rows = [(k, _m(v, 2), f"{v / (mwdc * 1000):.1f}" if mwdc else NA) for k, v in ox]
            rows.append(("Total opex", _m(tot_ox, 2), f"{tot_ox / (mwdc * 1000):.1f}" if mwdc else NA))
            rows = rows[-max(2, int((BOT - y) / 0.21) - 1):] if len(rows) * 0.21 > BOT - y else rows
            _table(sl, M, y, 4.0, rows, col_w=[2.3, 0.85, 0.85], size=8, row_h=0.21, total_rows=(len(rows) - 1,))
    cb = s.get("capex_breakdown") or {}
    labels = {"pv_epc": "PV EPC", "tracker_adder": "Tracker adder", "bess": "BESS", "interconnection_fixed":
              "POI / upgrades", "gen_tie": "Gen-tie", "development": "Development", "contingency": "Contingency",
              "land_purchase": "Land"}
    items = [(labels[k], _num(cb.get(k))) for k in labels if (_num(cb.get(k)) or 0) > 0]
    xm = M + 4.3
    wm = 4.5
    y = _panel(sl, xm, TOP, wm, "Capex by component", "$M")
    if items:
        items_sorted = sorted(items, key=lambda t: t[1])
        _chart(sl, XL_CHART_TYPE.BAR_CLUSTERED, xm - 0.05, y, wm + 0.1, BOT - y - 0.05,
               [k for k, _ in items_sorted], [("$M", [round(v / 1e6, 1) for _, v in items_sorted])],
               legend=False, labels=True, label_fmt='#,##0.0', gap=45, colors=[NAVY], val_axis=False, font=8)
    xc = xm + wm + 0.3
    wc = W - M - xc
    y = _panel(sl, xc, TOP, wc, "Unit costs")
    rows = []
    for k, v in items:
        rows.append((k, f"{v / 1e6:,.1f}", f"{v / (mwdc * 1e6):.3f}" if mwdc else NA,
                     f"{v / capex_total * 100:.0f}%" if capex_total else NA))
    if rows:
        rows.append(("Total capex", f"{capex_total / 1e6:,.1f}", f"{capex_total / (mwdc * 1e6):.3f}" if mwdc else NA,
                     "100%"))
        _table(sl, xc, y, wc, rows, header=["Item", "$M", "$/Wdc", "%"], col_w=[wc - 1.65, 0.6, 0.6, 0.45],
               size=8, row_h=0.23, total_rows=(len(rows) - 1,))
    y = y + 0.23 * (len(rows) + 1) + 0.2
    y = _panel(sl, xc, y, wc, "Key unit-cost inputs")
    _kv(sl, xc, y, wc, [("PV EPC", f"${_f(_g(fi, 'pv_capex_per_wdc'), 2)}/Wdc"),
                        ("Tracker adder", f"${_f(_g(fi, 'tracker_adder_per_wdc'), 2)}/Wdc"),
                        ("BESS installed", f"${_f(_g(fi, 'bess_capex_per_kwh'), 0)}/kWh"),
                        ("Development · contingency", f"{_f(_g(fi, 'dev_cost_pct'), 0)}% · {_f(_g(fi, 'contingency_pct'), 0)}%")],
        size=8, k_w=1.6, row_h=0.22)

    # ------------------------------------------------------------------ 8 energy
    sl = D.slide("Energy", "Energy production",
                 f"{_f(p50 / 1000 if p50 else None)} GWh P50 year-1 net energy at a {_pct(_g(prod, 'capacity_factor_ac_pct'))} "
                 f"AC capacity factor; lenders size on P99 of {_f((_num(_g(prod, 'p99_mwh')) or 0) / 1000)} GWh",
                 source=str(_g(prod, "source", default="Energy model")) + "; P-values per core.resource")
    monthly = _g(prod, "monthly_mwh") or []
    y = _panel(sl, M, TOP, 7.2, "Monthly net energy, year 1", "GWh")
    if len(monthly) == 12:
        mo = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
        r90 = (_num(_g(prod, "p90_mwh")) or 0) / p50 if p50 else 0
        _chart(sl, XL_CHART_TYPE.COLUMN_CLUSTERED, M - 0.05, y, 7.3, 2.6, mo,
               [("P50", [round(v / 1000, 1) for v in monthly]), ("P90", [round(v * r90 / 1000, 1) for v in monthly])],
               legend=True, legend_pos="t", gap=55, overlap=-10, colors=[AMBER, NAVY], number_format="0", font=8)
    y = y + 2.75
    y = _panel(sl, M, y, 7.2, "Net energy over project life", "GWh, P50 / P90 / P99")
    if ops:
        yrs = [str(_op_year(r)) for r in ops]
        e = [(_num(r.get("energy_mwh")) or 0) / 1000 for r in ops]
        k90 = (_num(_g(prod, "p90_mwh")) or 0) / p50 if p50 else 1
        k99 = (_num(_g(prod, "p99_mwh")) or 0) / p50 if p50 else 1
        _chart(sl, XL_CHART_TYPE.LINE, M - 0.05, y, 7.3, BOT - y, yrs,
               [("P50", [round(v, 1) for v in e]), ("P90", [round(v * k90, 1) for v in e]),
                ("P99", [round(v * k99, 1) for v in e])], legend=True, legend_pos="t",
               colors=[AMBER, NAVY, SLATE], number_format="0", font=7.5, line_w=1.75,
               min_v=math.floor(min(e) * k99 * 0.85 / 25) * 25)
    xr = M + 7.5
    wr = W - M - xr
    y = _panel(sl, xr, TOP, wr, "Exceedance probabilities (year 1)")
    _table(sl, xr, y, wr, c["p_rows"], header=list(c["p_header"]), col_w=[0.6, 0.6, 1.25, 0.95, wr - 3.4],
           size=8.5, row_h=0.24, bold_rows=(0,))
    y = y + 0.24 * 5 + 0.2
    y = _panel(sl, xr, y, wr, "Resource and uncertainty")
    _kv(sl, xr, y, wr, [("Specific yield", f"{_f(_g(prod, 'specific_yield_kwh_kwp'), 0)} kWh/kWp"),
                        ("Inter-annual variability (σ)", f"{_f(_g(prod, 'sigma_iav_pct'))}%"),
                        ("Model uncertainty (σ)", f"{_f(_g(prod, 'sigma_model_pct'))}%"),
                        ("Total 1-yr uncertainty (σ)", f"{_f(_g(prod, 'sigma_total_pct'), 2)}%"),
                        ("Degradation", f"{_f(_g(fi, 'degradation_pct'), 2)}%/yr")], size=8.5, k_w=2.2)
    y = y + 0.235 * 5 + 0.2
    y = _panel(sl, xr, y, wr, "Commentary")
    _bullets(sl, xr, y, wr, BOT - y, [
        "Pxx = P50 × (1 − z·σ), with σ combining resource variability and model error in quadrature.",
        "Debt sized on the lesser of P50 and P99 DSCR targets; see Financing.",
        "An independent energy yield assessment with on-site data would replace these screening values."],
        size=8.5, space=3)

    # ------------------------------------------------------------------ 9 market & revenue
    sl = D.slide("Market", "Interconnection, market and revenue",
                 (f"{ppa_term:.0f}-year PPA at ${_f(_g(fi, 'ppa_price_mwh'), 2)}/MWh" if not merchant_only else "Merchant")
                 + (f" plus BESS tolling" if st_on else "") + f"; interconnection at {_g(ic, 'name', default=NA)}",
                 source="Model revenue build (core.finance); hub history from bundled data/merchant (EIA STEO, LBNL); "
                 "POI costs are voltage-class rules of thumb")
    y = _panel(sl, M, TOP, 6.1, "Revenue build by operating year", "$M")
    if ops:
        yrs = [str(_op_year(r)) for r in ops]
        ppa_pv = [((_num(r.get("pv_revenue")) or 0) - (_num(r.get("merchant_revenue")) or 0)) / 1e6 for r in ops]
        mer = [(_num(r.get("merchant_revenue")) or 0) / 1e6 for r in ops]
        bess = [(_num(r.get("bess_revenue")) or 0) / 1e6 for r in ops]
        rec = [(_num(r.get("rec_revenue")) or 0) / 1e6 for r in ops]
        ser = [("PV contracted", ppa_pv), ("PV merchant", mer)]
        if any(bess):
            ser.append(("BESS", bess))
        if any(rec):
            ser.append(("RECs", rec))
        _chart(sl, XL_CHART_TYPE.COLUMN_STACKED, M - 0.05, y, 6.2, 2.75, yrs,
               [(n, [round(max(v, 0), 2) for v in vals]) for n, vals in ser], legend=True, legend_pos="t", gap=35,
               colors=[NAVY, AMBER, TEAL, SKY], number_format='"$"0', font=7.5)
    y = y + 2.9
    y = _panel(sl, M, y, 6.1, "Realized PV price vs. merchant capture", "$/MWh")
    if ops:
        yrs = [str(_op_year(r)) for r in ops]
        pv_p = [round(_num(r.get("pv_price_mwh")) or 0, 1) for r in ops]
        mk_p = [round(_num(r.get("merchant_price_mwh")) or 0, 1) for r in ops]
        _chart(sl, XL_CHART_TYPE.LINE, M - 0.05, y, 6.2, BOT - y, yrs, [("PV realized price", pv_p),
                                                                       ("Merchant capture price", mk_p)],
               legend=True, legend_pos="t", colors=[NAVY, AMBER], number_format='"$"0', font=7.5, line_w=1.75)
    xr = M + 6.4
    wr = W - M - xr
    y = _panel(sl, xr, TOP, wr, "Point of interconnection candidates", "ranked by est. cost")
    alts = _g(ic, "alternatives", default=[]) or []
    if alts:
        rows = []
        for a in alts[:5]:
            rows.append((str(a.get("name", ""))[:34], f"{_f(a.get('voltage_kv'), 0)}", f"{_f(a.get('distance_mi'))}",
                         f"{_m(a.get('total_cost'))}", str(a.get("fits", ""))))
        _table(sl, xr, y, wr, rows, header=["Substation / line", "kV", "Miles", "Est. $M", "Fits"],
               col_w=[wr - 2.4, 0.5, 0.55, 0.75, 0.6], size=8, row_h=0.23, bold_rows=(0,))
        y = y + 0.23 * (len(rows) + 1) + 0.18
    else:
        _kv(sl, xr, y, wr, [("POI", str(_g(ic, "name", default=NA))),
                            ("Voltage", f"{_f(_g(ic, 'voltage_kv'), 0)} kV"),
                            ("Gen-tie", f"{_f(_g(ic, 'distance_mi'))} miles")], size=8.5, k_w=1.6)
        y = y + 0.235 * 3 + 0.18
    y = _panel(sl, xr, y, wr, "Interconnection cost estimate", "$M")
    _kv(sl, xr, y, wr, [("Gen-tie", _m(_g(ic, "est_gen_tie_cost")) if _g(ic, "est_gen_tie_cost") is not None
                         else _m(cb.get("gen_tie"))),
                        ("POI / switchyard", _m(_g(ic, "est_poi_cost")) if _g(ic, "est_poi_cost") is not None
                         else _m(cb.get("interconnection_fixed"))),
                        ("Network upgrade risk", _m(_g(ic, "est_upgrade_risk_cost")) if _g(ic, "est_upgrade_risk_cost")
                         is not None else NA)], size=8.5, k_w=2.4)
    y = y + 0.235 * 3 + 0.18
    y = _panel(sl, xr, y, wr, "Hub price history and outlook", "$/MWh, annual average")
    hist = None
    mk = _g(project, "market", default={}) or {}
    try:
        from . import merchant as _mk
        iso, hub = mk.get("iso"), mk.get("hub")
        if not iso and lat is not None and lon is not None:
            iso, hub = _mk.hub_for_location(lat, lon, _g(loc, "state"))
        if iso:
            hist = _mk.history(iso, hub, include_forecast=True)
    except Exception:  # noqa: BLE001
        hist = None
    if hist is not None and len(hist):
        ys = [str(int(v)) for v in hist["year"]]
        series = [(f"{iso} {hub} avg LMP", [round(float(v), 1) if v == v else 0 for v in hist["avg_lmp"]])]
        _chart(sl, XL_CHART_TYPE.COLUMN_CLUSTERED, xr - 0.05, y, wr * 0.55, BOT - y, ys, series, legend=False,
               labels=True, label_fmt='"$"0.0', colors=[SKY], gap=60, val_axis=False, font=7.5)
        _bullets(sl, xr + wr * 0.57, y + 0.05, wr * 0.43, BOT - y, [
            f"{iso} {hub} hub; bundled history is thin (recent actuals + forecast).",
            f"Merchant tail priced at ${_f(_g(fi, 'merchant_price_mwh'), 0)}/MWh yr-1 capture, "
            f"+{_f(_g(fi, 'merchant_escalator_pct'))}%/yr.",
            str(_g(ic, "queue_context", default=""))[:120]], size=7.5, space=2)
    else:
        _text(sl, xr, y, wr, BOT - y, c["ic_text"], size=8.5, color=INK)

    # ------------------------------------------------------------------ 10 sources & uses + sizing
    sl = D.slide("Financing", "Sources and uses and debt sizing",
                 f"{_money(s.get('term_debt'))} term debt sized by {s.get('debt_binding_constraint', 'DSCR')} "
                 f"({_pct(s.get('gearing_pct'), 0)} gearing); {_money(s.get('sponsor_equity'))} sponsor equity",
                 source=tax_src)
    if c["uses"]:
        y = _panel(sl, M, TOP, 4.1, "Uses of funds", "$M")
        rows = [(k, _m(v)) for k, v in c["uses"]] + [("Total uses", _m(c["uses_total"]))]
        _table(sl, M, y, 4.1, rows, col_w=[3.1, 1.0], size=8.5, row_h=0.232, total_rows=(len(rows) - 1,))
    if c["sources"]:
        xs = M + 4.35
        y = _panel(sl, xs, TOP, 4.1, "Sources of funds", "$M · %")
        tot = c["sources_total"] or 1
        rows = [(k, _m(v), f"{v / tot * 100:.1f}%") for k, v in c["sources"]] + [
            ("Total sources", _m(c["sources_total"]), "100.0%")]
        _table(sl, xs, y, 4.1, rows, col_w=[2.5, 0.85, 0.75], size=8.5, row_h=0.232, total_rows=(len(rows) - 1,))
        y = y + 0.232 * len(rows) + 0.25
        y = _panel(sl, xs, y, 4.1, "Capital structure at COD")
        cd = CategoryChartData()
        cd.categories = [""]
        for k, v in c["sources"]:
            cd.add_series(k, [round(v / 1e6, 1)])
        gf = sl.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100, Inches(xs - 0.05), Inches(y), Inches(4.2),
                                 Inches(min(1.6, BOT - y)), cd)
        ch = gf.chart
        ch.font.size, ch.font.name = Pt(7.5), FONT
        ch.has_legend = True
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
        ch.value_axis.visible = False
        ch.value_axis.has_major_gridlines = False
        ch.category_axis.visible = False
        ch.plots[0].gap_width = 20
        for i, ser in enumerate(ch.plots[0].series):
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = SERIES[i % len(SERIES)]
        ch.plots[0].has_data_labels = True
        ch.plots[0].data_labels.font.size = Pt(8)
        ch.plots[0].data_labels.font.color.rgb = WHITE
        ch.plots[0].data_labels.number_format = '"$"0"M"'
        ch.plots[0].data_labels.number_format_is_linked = False
    con = (fin or {}).get("construction") if isinstance(fin, dict) else None
    try:
        con_rows = con.to_dict("records") if con is not None and len(con) else []
    except Exception:  # noqa: BLE001
        con_rows = []
    yb = TOP + 0.33 + 0.232 * (len(c["uses"]) + 1) + 0.25 if c["uses"] else TOP
    if con_rows and BOT - yb > 1.2:
        yb = _panel(sl, M, yb, 4.1, "Construction funding profile", "$M per month")
        ser_ = [("Equity", [round((_num(r.get("equity_draw")) or 0) / 1e6, 2) for r in con_rows]),
                ("Construction loan", [round((_num(r.get("loan_draw")) or 0) / 1e6, 2) for r in con_rows])]
        if any((_num(r.get("bridge_draw")) or 0) for r in con_rows):
            ser_.append(("Bridge", [round((_num(r.get("bridge_draw")) or 0) / 1e6, 2) for r in con_rows]))
        _chart(sl, XL_CHART_TYPE.COLUMN_STACKED, M - 0.05, yb, 4.2, BOT - yb,
               [str(int(_num(r.get("month")) or 0)) for r in con_rows], ser_, legend=True, legend_pos="t",
               colors=[AMBER, NAVY, TEAL], gap=30, number_format='"$"0', font=7)
    xd = M + 8.7
    wd = W - M - xd
    y = _panel(sl, xd, TOP, wd, "Debt sizing constraints", "$M")
    cons = [("P50 DSCR", s.get("debt_by_p50")), ("P99 DSCR", s.get("debt_by_p99")),
            ("Max gearing", s.get("debt_by_gearing")), ("Funding need", s.get("debt_by_funding_need"))]
    cons = [(k, _num(v)) for k, v in cons if _num(v)]
    if cons:
        ch = _chart(sl, XL_CHART_TYPE.BAR_CLUSTERED, xd - 0.05, y, wd + 0.1, 2.1, [k for k, _ in cons][::-1],
                    [("Debt", [round(v / 1e6, 1) for _, v in cons][::-1])], legend=False, labels=True,
                    label_fmt='"$"0', gap=40, colors=[GRID], val_axis=False, font=8)
        binding = min(v for _, v in cons)
        for i, (_, v) in enumerate(cons[::-1]):
            pt = ch.plots[0].series[0].points[i]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = AMBER if v == binding else MUTED
        y = y + 2.25
    y = _panel(sl, xd, y, wd, "Key debt terms")
    _kv(sl, xd, y, wd, c["fin_terms"][:6] + [("LLCR / PLCR", f"{_x(s.get('llcr'))} / {_x(s.get('plcr'))}")],
        size=8, k_w=1.75, row_h=0.25)

    # ------------------------------------------------------------------ 11 debt profile
    sl = D.slide("Financing", "Debt service and coverage",
                 f"Sculpted to a {_x(_g(fi, 'dscr_target_p50'))} P50 DSCR over {_f(s.get('opco_tenor_yrs') or _g(fi, 'debt_tenor_yrs'), 0)} "
                 f"years; minimum P99 DSCR of {_x(s.get('min_dscr_p99'))}",
                 source=tax_src)
    tenor = int(_num(s.get("opco_tenor_yrs") or _g(fi, "debt_tenor_yrs")) or 0)
    dops = [r for r in ops if (_num(r.get("debt_service")) or 0) > 0] or ops[:tenor]
    y = _panel(sl, M, TOP, 6.2, "Debt service within CFADS", "$M; bar height = P50 CFADS")
    if dops:
        yrs = [str(_op_year(r)) for r in dops]
        cush = [max(0.0, ((_num(r.get("cfads")) or 0) - (_num(r.get("debt_service")) or 0)) / 1e6) for r in dops]
        _chart(sl, XL_CHART_TYPE.COLUMN_STACKED, M - 0.05, y, 6.3, 2.6, yrs,
               [("Interest", [round((_num(r.get("interest")) or 0) / 1e6, 2) for r in dops]),
                ("Principal", [round((_num(r.get("principal")) or 0) / 1e6, 2) for r in dops]),
                ("CFADS cushion (P50)", [round(v, 2) for v in cush])],
               legend=True, legend_pos="t", colors=[NAVY, SKY, AMBER], gap=40, number_format='"$"0', font=7.5)
    y = y + 2.75
    y = _panel(sl, M, y, 6.2, "Debt balance", "$M")
    if dops:
        yrs = [str(_op_year(r)) for r in dops]
        _chart(sl, XL_CHART_TYPE.AREA, M - 0.05, y, 6.3, BOT - y, yrs,
               [("Closing balance", [round((_num(r.get("debt_balance")) or 0) / 1e6, 1) for r in dops])],
               legend=False, colors=[NAVY2], number_format='"$"0', font=7.5)
    xr = M + 6.5
    wr = W - M - xr
    y = _panel(sl, xr, TOP, wr, "DSCR by energy case", "x")
    if dops:
        yrs = [str(_op_year(r)) for r in dops]
        sers = []
        for key, lbl in (("dscr_p50", "P50"), ("dscr_p90", "P90"), ("dscr_p99", "P99")):
            vals = [_num(r.get(key)) for r in dops]
            if any(v is not None for v in vals):
                sers.append((lbl, [round(v, 2) if v is not None else None for v in vals]))
        if sers:
            _chart(sl, XL_CHART_TYPE.LINE, xr - 0.05, y, wr + 0.1, 2.6, yrs, sers, legend=True, legend_pos="t",
                   colors=[AMBER, NAVY, SLATE], number_format="0.00x", font=7.5, line_w=1.75, min_v=0.8)
    y = y + 2.75
    y = _panel(sl, xr, y, wr, "Coverage summary")
    rows = [("Min / avg DSCR (P50)", f"{_x(s.get('min_dscr_p50') or s.get('min_dscr'))} / {_x(s.get('avg_dscr_p50') or s.get('avg_dscr'))}"),
            ("Min DSCR (P90)", _x(s.get("min_dscr_p90"))),
            ("Min / avg DSCR (P99)", f"{_x(s.get('min_dscr_p99'))} / {_x(s.get('avg_dscr_p99'))}"),
            ("LLCR / PLCR", f"{_x(s.get('llcr'))} / {_x(s.get('plcr'))}"),
            ("DSRA at COD", _money(s.get("dsra_amount"))),
            ("Cash sweep / lock-up years", f"{_money(s.get('cash_sweep_total'))} / {_f(s.get('lockup_years'), 0)}"),
            ("Debt structure", str(s.get("debt_structure", NA)))]
    _kv(sl, xr, y, wr, rows, size=8.5, k_w=2.4)

    # ------------------------------------------------------------------ 12 financial summary
    sl = D.slide("Returns", "Financial summary",
                 f"Year-1 revenue of {_money(s.get('year1_revenue'))} and EBITDA of {_money(s.get('year1_ebitda'))} "
                 f"({(_num(s.get('year1_ebitda')) or 0) / (_num(s.get('year1_revenue')) or 1) * 100:.0f}% margin)",
                 source=tax_src + ". $M unless noted; selected energy case " + str(s.get("case", "P50")))
    if ops:
        sel = [r for r in ops if (_op_year(r) or 0) <= 10]
        sel += [r for r in ops if (_op_year(r) or 0) in (15, 20, 25, 30, 35, 40)]
        hdr = ["$M"] + [f"Yr {_op_year(r)}" for r in sel]
        cal = [""] + [str(int(_num(r.get("year")) or 0)) for r in sel]

        def row(lbl, key, fn=lambda v: _m(v), src=sel):
            return [lbl] + [fn(r.get(key)) for r in src]

        def ratio(r, a, b):
            va, vb = _num(r.get(a)), _num(r.get(b))
            return f"{va / vb * 100:.0f}%" if va is not None and vb else NA

        body = [
            cal,
            row("Net energy (GWh)", "energy_mwh", lambda v: _f((_num(v) or 0) / 1000)),
            row("PV price ($/MWh)", "pv_price_mwh", lambda v: _f(v)),
            row("PV revenue", "pv_revenue"),
            row("BESS revenue", "bess_revenue"),
            row("Total revenue", "total_revenue"),
            row("Operating expenses", "opex", lambda v: _m(-(_num(v) or 0))),
            row("EBITDA", "ebitda"),
            ["EBITDA margin"] + [ratio(r, "ebitda", "total_revenue") for r in sel],
            row("Interest", "interest", lambda v: _m(-(_num(v) or 0))),
            row("Principal", "principal", lambda v: _m(-(_num(v) or 0))),
            row("DSCR (P50)", "dscr", lambda v: _x(v) if _num(v) else "–"),
            row("Debt balance", "debt_balance"),
            row("Tax (paid) / benefit", "tax", lambda v: _m(-(_num(v) or 0))),
            row("Sponsor equity cash flow", "equity_cf"),
        ]
        if not st_on:
            body = [b for b in body if b[0] != "BESS revenue"]
        n = len(hdr)
        fw = 1.75
        cw = (W - 2 * M - fw) / (n - 1)
        bold = tuple(i for i, b in enumerate(body) if b[0] in ("Total revenue", "EBITDA", "Sponsor equity cash flow"))
        _table(sl, M, TOP, W - 2 * M, body, header=hdr, col_w=[fw] + [cw] * (n - 1), size=8, row_h=0.232,
               bold_rows=bold, total_rows=(len(body) - 1,))
        y = TOP + 0.232 * (len(body) + 1) + 0.15
        if BOT - y > 1.0:
            y = _panel(sl, M, y, W - 2 * M, "Revenue, EBITDA and sponsor cash flow by year", "$M")
            yrs = [str(_op_year(r)) for r in ops]
            _chart(sl, XL_CHART_TYPE.COLUMN_CLUSTERED, M - 0.05, y, W - 2 * M + 0.1, BOT - y, yrs,
                   [("Revenue", [round((_num(r.get("total_revenue")) or 0) / 1e6, 1) for r in ops]),
                    ("EBITDA", [round((_num(r.get("ebitda")) or 0) / 1e6, 1) for r in ops]),
                    ("Sponsor equity CF", [round((_num(r.get("equity_cf")) or 0) / 1e6, 1) for r in ops])],
                   legend=True, legend_pos="r", colors=[SKY, NAVY, AMBER], gap=50, overlap=-5,
                   number_format='"$"0', font=7.5)
    else:
        _text(sl, M, TOP, 8, 0.4, "n/a (finance model not run)", size=12, color=SLATE)

    # ------------------------------------------------------------------ 13 returns & sensitivities
    sens = _sensitivities(project, str(s.get("case", "P50")), eirr) if (sensitivities and fin and eirr is not None) else {}
    sl = D.slide("Returns", "Returns and sensitivities",
                 f"{_pct(eirr)} after-tax sponsor IRR; capex and PPA price are the largest value drivers"
                 if sens.get("tornado") else f"{_pct(eirr)} after-tax sponsor IRR",
                 source=tax_src + ". Sensitivities re-run the full model, one input at a time")
    tiles = [("Sponsor equity IRR", _pct(eirr), "after-tax, levered", True),
             ("Project IRR", _pct(s.get("project_irr_after_tax")), f"pre-tax {_pct(s.get('project_irr_pre_tax'))}", False),
             ("Equity NPV", _money(s.get("equity_npv")), f"@ {_f(_g(fi, 'discount_rate_pct'))}%", False),
             ("Project value", _money(s.get("project_value")),
              f"blended {_pct(s.get('blended_discount_rate'))} discount", False),
             ("LCOE", f"${_f(s.get('lcoe_mwh'))}/MWh" if _num(s.get("lcoe_mwh")) else NA, "nominal", False)]
    tw_ = (W - 2 * M - 4 * 0.15) / 5
    for i, (lbl, v, sub, dark) in enumerate(tiles):
        _tile(sl, M + i * (tw_ + 0.15), TOP, tw_, 0.85, lbl, v, sub, dark=dark)
    y0 = TOP + 1.05
    y = _panel(sl, M, y0, 7.0, "Sponsor IRR sensitivity (tornado)", "change vs. base, pp")
    if sens.get("tornado"):
        tor = sens["tornado"][::-1]
        base = sens["base"]
        cats = [t[0] for t in tor]
        lows = [round((min(t[1], t[2]) - base) * 100, 2) for t in tor]
        highs = [round((max(t[1], t[2]) - base) * 100, 2) for t in tor]
        ch = _chart(sl, XL_CHART_TYPE.BAR_CLUSTERED, M - 0.05, y, 7.1, BOT - y, cats,
                    [("Downside", lows), ("Upside", highs)], legend=True, legend_pos="t", gap=35, overlap=100,
                    colors=[RED, TEAL], number_format='+0.0;-0.0;0', labels=True, label_fmt='+0.0;-0.0;0', font=8)
    else:
        _text(sl, M, y, 7, 0.4, "Sensitivities unavailable (finance model not run).", size=10, color=SLATE)
    xr = M + 7.3
    wr = W - M - xr
    y = _panel(sl, xr, y0, wr, "Sponsor IRR: PPA price × capex")
    if sens.get("grid"):
        stp = sens["steps"]
        grid = sens["grid"]
        rows, fills = [], {}
        vals = [v for r in grid for v in r if v is not None]
        lo_, hi_ = (min(vals), max(vals)) if vals else (0, 1)
        for i, dp in enumerate(stp):
            row_ = [f"PPA {dp:+.0%}"]
            for j, v in enumerate(grid[i]):
                row_.append(_pct(v))
                if v is not None and hi_ > lo_:
                    t = (v - lo_) / (hi_ - lo_)
                    r_ = int(0xF3 + (0xC8 - 0xF3) * (1 - t) * 0.5 if t < 0.5 else 0xF3 - (0xF3 - 0xD3) * (t - 0.5) * 2)
                    g_ = int(0xF5 - (0xF5 - 0xE2) * (1 - t) if t < 0.5 else 0xF5 - (0xF5 - 0xEF) * (t - 0.5) * 2)
                    b_ = int(0xF8 - (0xF8 - 0xD8) * (1 - t) if t < 0.5 else 0xF8 - (0xF8 - 0xEA) * (t - 0.5) * 2)
                    fills[(i, j + 1)] = RGBColor(max(0, min(255, r_)), max(0, min(255, g_)), max(0, min(255, b_)))
            rows.append(row_)
        _table(sl, xr, y, wr, rows, header=["Sponsor IRR"] + [f"Capex {c_:+.0%}" for c_ in stp],
               col_w=[wr - 3 * 1.0] + [1.0] * 3, size=9, row_h=0.32, fills=fills,
               align=["l", "c", "c", "c"], bold_rows=())
        y = y + 0.32 * 4 + 0.25
    te_on = bool(_num(s.get("te_investment")))
    y = _panel(sl, xr, y, wr, "Tax equity terms" if te_on else "Returns by structure")
    kv = [("Tax structure", str(s.get("tax_structure", NA))),
          ("Credit", f"{s.get('credit_type', NA)} · {_money(s.get('itc_amount') or s.get('ptc_total_nominal'))}")]
    if te_on:
        tpc = _num(s.get("total_project_cost")) or 0
        inv = _num(s.get("te_investment")) or 0
        flip = s.get("te_flip_year")
        kv += [("TE investment", f"{_money(inv)} · {inv / tpc:.0%} of cost" if tpc else _money(inv)),
               ("Flip: target / actual", f"yr {s.get('te_flip_target_year', NA)} / "
                                         f"{'yr ' + str(flip) if flip else 'no flip'} · {s.get('te_binding_constraint', '')}"),
               ("TE IRR: at flip / life", f"{_pct(s.get('te_flip_irr'))} / {_pct(s.get('te_irr'))} "
                                          f"(target {_f(_g(fi, 'te_target_irr_pct'))}%)"),
               ("DRO: limit / peak used", f"{_money(s.get('te_dro_limit'))} / {_money(s.get('te_dro_peak_used'))}"
                + (f" · {_money(s.get('te_losses_reallocated'))} to sponsor"
                   if (_num(s.get('te_losses_reallocated')) or 0) > 1 else "")),
               ("Buyout at flip", _money(s.get("te_buyout_price")) if (_num(s.get("te_buyout_price")) or 0) > 0
                else "None (5% residual)" if _num(_g(fi, "te_post_flip_pct")) == 5 else "None")]
    else:
        kv += [("Back-leverage", _money(s.get("bl_amount")) if _num(s.get("bl_amount")) else "—"),
               ("Contracted / merchant NPV", f"{_money(s.get('npv_contracted'))} / {_money(s.get('npv_merchant'))}")]
    _kv(sl, xr, y, wr, kv, size=8.5 if not te_on else 8, k_w=1.9)

    # ------------------------------------------------------------------ 14 risks
    sl = D.slide("Risks", "Key risks and mitigants",
                 "Screening-stage risks centre on interconnection, merchant exposure and site diligence",
                 source="Automated screening; to be confirmed through diligence")
    risks = c["risks"][:8]
    rows = [(f"{i + 1}", r, m_) for i, (r, m_) in enumerate(risks)]
    _table(sl, M, TOP, W - 2 * M, rows, header=["#", "Risk", "Mitigant / next step"],
           col_w=[0.4, 4.9, W - 2 * M - 5.3], size=9.5, row_h=0.62, align=["c", "l", "l"], wrap=True,
           first_bold=False, header_h=0.3)

    # ------------------------------------------------------------------ 15 assumptions
    sl = D.slide("Risks", "Assumptions, data sources and disclaimer", source=None)
    items = list(c["assumptions"])
    half = (len(items) + 1) // 2
    cw2 = (W - 2 * M - 0.35) / 2
    y = _panel(sl, M, TOP, W - 2 * M, "Key assumptions")
    _bullets(sl, M, y, cw2, 4.0, items[:half], size=9.5, space=5)
    _bullets(sl, M + cw2 + 0.35, y, cw2, 4.0, items[half:], size=9.5, space=5)
    ds = ["Terrain: AWS Terrain Tiles (USGS 3DEP in the US).",
          f"Solar resource: {_g(prod, 'source', default=NA)}.",
          f"Grid: {_g(ic, 'source', default=NA)}; queue context from ISO queue files.",
          "Markets: EIA STEO hub prices; LBNL Utility-Scale Solar value factors.",
          "Energy community: DOE/NETL 2024 data layers (IRS Notice 2024-48 lists)."]
    if img_src:
        ds.append(f"Imagery: {img_src}.")
    _rect(sl, M, 5.25, W - 2 * M, 1.6, LIGHT)
    _text(sl, M + 0.15, 5.35, 3, 0.2, "Data sources", size=8.5, bold=True, color=NAVY, caps=True)
    _text(sl, M + 0.15, 5.6, 6.0, 1.2, ds, size=8, color=SLATE)
    _text(sl, M + 6.4, 5.35, 3, 0.2, "Disclaimer", size=8.5, bold=True, color=NAVY, caps=True)
    _text(sl, M + 6.4, 5.6, W - 2 * M - 6.55, 1.2, c["disclaimer"], size=8, color=SLATE, italic=True)

    # ------------------------------------------------------------------ contents (filled last)
    y = contents_y + 0.05
    for i, (sec, pg) in enumerate(D.toc):
        _text(toc_slide, M, y, 0.5, 0.4, f"{i + 1:02d}", size=20, bold=True, color=AMBER)
        _text(toc_slide, M + 0.75, y + 0.06, 3.8, 0.3, {"Summary": "Executive summary", "Site": "Site and technology",
                                                       "Energy": "Energy production", "Market": "Interconnection and market",
                                                       "Financing": "Financing structure", "Returns": "Financial summary and returns",
                                                       "Risks": "Risks, assumptions and disclaimer"}.get(sec, sec),
              size=13, bold=True, color=NAVY)
        _text(toc_slide, M + 4.9, y + 0.08, 0.7, 0.3, str(pg), size=11, color=SLATE, align=PP_ALIGN.RIGHT)
        _line(toc_slide, M, y + 0.58, M + 5.6, y + 0.58, GRID, 0.5)
        y += 0.7

    D.prs.save(path)
    return path
