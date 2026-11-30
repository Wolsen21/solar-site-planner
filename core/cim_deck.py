"""CIM as a landscape PowerPoint deck (16:9, 13.33" x 7.5"), built with python-pptx.

Same content as the PDF/Word CIM (see ``cim._content``), laid out as slides with native,
editable PowerPoint charts and tables:

 1. Cover                      6. Financing structure (sources & uses, capital stack, terms)
 2. Investment teaser          7. Cash flows & returns
 3. Site & layout              8. Risks & mitigants
 4. Energy production          9. Assumptions & disclaimer
 5. Interconnection & market
"""
from __future__ import annotations

import os
import tempfile

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

from . import cim
from .cim import NA, _annual_records, _g, _money, _num, _summary

NAVY = RGBColor(0x14, 0x21, 0x3D)
AMBER = RGBColor(0xF2, 0xA5, 0x1A)
TEAL = RGBColor(0x2A, 0x9D, 0x8F)
SLATE = RGBColor(0x5B, 0x67, 0x7A)
LIGHT = RGBColor(0xF1, 0xF4, 0xF8)
GRID = RGBColor(0xD9, 0xDE, 0xE6)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x1F, 0x29, 0x37)
HEAD, BODY = "Cambria", "Calibri"
W, H = 13.333, 7.5
M = 0.5  # margin, inches


# ------------------------------------------------------------------------------- primitives
def _rect(slide, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE, name=None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(0.75)
    s.shadow.inherit = False
    if name:
        s.name = name
    return s


def _text(slide, x, y, w, h, text, size=14, bold=False, color=INK, font=BODY, align=PP_ALIGN.LEFT,
          anchor=MSO_ANCHOR.TOP, italic=False, name=None):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    runs = text if isinstance(text, list) else [text]
    for i, t in enumerate(runs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = str(t)
        f = r.font
        f.size, f.bold, f.italic, f.name = Pt(size), bold, italic, font
        f.color.rgb = color
    if name:
        tb.name = name
    return tb


def _bullets(slide, x, y, w, h, items, size=14, color=INK, space=6):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, t in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space)
        # native bullet via XML
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(Emu(Inches(0.22))))
        pPr.set("indent", str(-Emu(Inches(0.22))))
        from pptx.oxml.ns import qn
        for tag in ("a:buNone", "a:buChar", "a:buAutoNum"):
            for el in pPr.findall(qn(tag)):
                pPr.remove(el)
        bu_clr = pPr.makeelement(qn("a:buClr"), {})
        srgb = bu_clr.makeelement(qn("a:srgbClr"), {"val": "F2A51A"})
        bu_clr.append(srgb)
        pPr.append(bu_clr)
        bu = pPr.makeelement(qn("a:buChar"), {"char": "■"})
        pPr.append(bu)
        r = p.add_run()
        r.text = str(t)
        r.font.size, r.font.name = Pt(size), BODY
        r.font.color.rgb = color
    return tb


def _title(slide, title, kicker=None):
    _text(slide, M, 0.38, W - 2 * M, 0.7, title, size=30, bold=True, color=NAVY, font=HEAD, name="Title")
    if kicker:
        _text(slide, M, 1.05, W - 2 * M, 0.4, kicker, size=14, color=SLATE, italic=True, name="Kicker")


def _footer(slide, n, name):
    _text(slide, M, H - 0.42, 9, 0.25, f"CONFIDENTIAL  ·  {name}  ·  Screening-level draft, not an offer to sell "
          "or a solicitation", size=9, color=SLATE)
    _text(slide, W - M - 1, H - 0.42, 1, 0.25, str(n), size=9, color=SLATE, align=PP_ALIGN.RIGHT)


def _table(slide, x, y, w, rows, header=None, col_w=None, size=12, total_last=False, zebra=True,
           row_h=0.3, align_right_from=1):
    n_rows = len(rows) + (1 if header else 0)
    n_cols = len(rows[0]) if rows else len(header)
    shp = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(row_h * n_rows))
    tbl = shp.table
    tbl.first_row = bool(header)
    tbl.horz_banding = False
    widths = col_w or [w / n_cols] * n_cols
    for j, cw in enumerate(widths):
        tbl.columns[j].width = Inches(cw)
    all_rows = ([header] if header else []) + list(rows)
    for i, row in enumerate(all_rows):
        tbl.rows[i].height = Inches(row_h)
        is_head = header is not None and i == 0
        is_total = total_last and i == len(all_rows) - 1
        for j, val in enumerate(row):
            c = tbl.cell(i, j)
            c.margin_left = c.margin_right = Inches(0.08)
            c.margin_top = c.margin_bottom = Inches(0.03)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.fill.solid()
            if is_head:
                c.fill.fore_color.rgb = NAVY
            elif is_total:
                c.fill.fore_color.rgb = GRID
            else:
                body_i = i - (1 if header else 0)
                c.fill.fore_color.rgb = LIGHT if (zebra and body_i % 2 == 0) else WHITE
            tf = c.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if (j >= align_right_from and j > 0 and not is_head) else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = str(val)
            r.font.size, r.font.name = Pt(size), BODY
            r.font.bold = is_head or is_total or (j == 0 and not header)
            r.font.color.rgb = WHITE if is_head else INK
    return shp


def _style_chart(chart, legend=True):
    chart.font.size = Pt(11)
    chart.font.name = BODY
    chart.font.color.rgb = SLATE
    chart.has_legend = legend
    if legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(11)
    try:
        va = chart.value_axis
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = GRID
        va.format.line.fill.background()
        va.tick_labels.font.size = Pt(10)
        ca = chart.category_axis
        ca.format.line.color.rgb = GRID
        ca.tick_labels.font.size = Pt(10)
        ca.has_major_gridlines = False
    except Exception:  # noqa: BLE001
        pass


def _stat_card(slide, x, y, w, h, label, value, sub, dark=False):
    _rect(slide, x, y, w, h, NAVY if dark else LIGHT, shape=MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.08
    _text(slide, x + 0.2, y + 0.15, w - 0.4, 0.3, label.upper(), size=10, bold=True,
          color=AMBER if dark else SLATE)
    vs = 26 if h >= 1.4 else 22
    if len(str(value)) > 9:
        vs -= 4
    _text(slide, x + 0.2, y + 0.4, w - 0.4, 0.5, value, size=vs, bold=True,
          color=WHITE if dark else NAVY, font=HEAD)
    _text(slide, x + 0.2, y + h - 0.32, w - 0.4, 0.25, sub, size=10 if h < 1.4 else 11,
          color=GRID if dark else SLATE)


# ------------------------------------------------------------------------------- deck
def _cover_art(project: dict, rows_lonlat, path: str) -> str | None:
    """Minimal site outline for the cover: amber boundary, faint rows, on the navy background."""
    poly = _g(project, "site", "polygon_lonlat")
    if not poly:
        return None
    import math

    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    lat0 = sum(p[1] for p in poly) / len(poly)
    k = math.cos(math.radians(lat0))
    fig, ax = plt.subplots(figsize=(6, 6.3), dpi=200)
    fig.patch.set_facecolor("#14213D")
    ax.set_facecolor("#14213D")
    for r in (rows_lonlat or [])[::1]:
        ax.plot([p[0] * k for p in r], [p[1] for p in r], color="#5B6E96", lw=0.35, solid_capstyle="butt")
    ax.plot([p[0] * k for p in poly], [p[1] for p in poly], color="#F2A51A", lw=2.2)
    bc = _g(project, "storage", "location_lonlat")
    if bc and _g(project, "storage", "enabled"):
        ax.scatter([bc[0] * k], [bc[1]], s=40, color="#2A9D8F", zorder=5)
    ax.set_aspect("equal")
    ax.axis("off")
    fig.savefig(path, facecolor=fig.get_facecolor(), bbox_inches="tight", pad_inches=0.05)
    plt.close(fig)
    return path


def build_cim_pptx(project: dict, fin: dict | None, path: str, site_png: str | None = None,
                   rows_lonlat: list | None = None) -> str:
    c = cim._content(project, fin)
    s = _summary(fin)
    name = c["name"]
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    blank = prs.slide_layouts[6]
    prs.core_properties.title = f"{name} — Confidential Information Memorandum"
    prs.core_properties.subject = "Solar + storage project CIM (screening draft)"

    tmp = tempfile.mkdtemp(prefix="cimdeck_")
    if site_png is None or not os.path.exists(site_png):
        try:
            site_png = cim.render_site_png(project, os.path.join(tmp, "site.png"))
        except Exception:  # noqa: BLE001
            site_png = None
    n = 0

    # ---------------------------------------------------------------- 1 cover
    sl = prs.slides.add_slide(blank)
    n += 1
    _rect(sl, 0, 0, W, H, NAVY, name="Background")
    cover_png = _cover_art(project, rows_lonlat, os.path.join(tmp, "cover.png"))
    if cover_png:
        pic = sl.shapes.add_picture(cover_png, Inches(6.9), Inches(0.6), height=Inches(6.3))
        if pic.width > Inches(6.0):
            r = Inches(6.0) / pic.width
            pic.width, pic.height = Inches(6.0), int(pic.height * r)
        pic.left = Inches(W - 0.5) - pic.width
        pic.top = int((Inches(H) - pic.height) / 2)
        pic.name = "Site outline"
    _text(sl, 0.8, 1.55, 6.0, 0.3, "CONFIDENTIAL INFORMATION MEMORANDUM", size=12, bold=True, color=AMBER)
    _text(sl, 0.8, 2.0, 6.0, 1.6, name, size=46, bold=True, color=WHITE, font=HEAD, anchor=MSO_ANCHOR.TOP)
    loc_txt = c["subtitle"].split("  |  ")[-1]
    _text(sl, 0.8, 3.65, 6.0, 0.4, loc_txt, size=18, color=GRID)
    st_on = bool(_g(project, "storage", "enabled", default=False))
    figs = [(f"{_num(_g(project, 'design', 'mwac')) or 0:,.0f}", "MWac solar"),
            (f"{_num(_g(project, 'design', 'mwdc')) or 0:,.0f}", "MWdc")]
    if st_on:
        figs.append((f"{_num(_g(project, 'storage', 'mwh')) or 0:,.0f}", "MWh storage"))
    for i, (v, lbl) in enumerate(figs):
        x = 0.8 + i * 1.9
        _text(sl, x, 4.55, 1.8, 0.6, v, size=30, bold=True, color=WHITE, font=HEAD)
        _text(sl, x, 5.15, 1.8, 0.3, lbl, size=12, color=AMBER)
    _text(sl, 0.8, 6.55, 6.0, 0.3, c["date"], size=12, color=GRID)

    # ---------------------------------------------------------------- 2 teaser
    sl = prs.slides.add_slide(blank)
    n += 1
    _title(sl, "Investment teaser", c["subtitle"])
    cw = (W - 2 * M - 4 * 0.25) / 5
    for i, (lbl, val, sub) in enumerate(c["kpis"]):
        _stat_card(sl, M + i * (cw + 0.25), 1.6, cw, 1.45, lbl, val, sub, dark=(i == 4))
    _text(sl, M, 3.35, 7.2, 0.35, "Investment highlights", size=18, bold=True, color=NAVY, font=HEAD)
    _bullets(sl, M, 3.8, 7.3, 3.1, c["highlights"][:6], size=13, space=5)
    _text(sl, 8.25, 3.35, 4.6, 0.35, "Key financials", size=18, bold=True, color=NAVY, font=HEAD)
    kf = [(k, v) for k, v in c["key_fin"] if v not in ("—",)][:9]
    _table(sl, 8.25, 3.8, 4.6, kf, col_w=[2.5, 2.1], size=11, row_h=0.31)

    # ---------------------------------------------------------------- 3 site & layout
    sl = prs.slides.add_slide(blank)
    n += 1
    st_ = _g(project, "site", default={})
    _title(sl, "Site and layout", f"{c['snapshot'][0][1]} · {_g(st_, 'gross_acres') and round(_g(st_, 'gross_acres')):,} "
                                  f"acres, {_g(project, 'design', 'technology', default='')}")
    if site_png:
        _rect(sl, M, 1.6, 5.6, 5.3, LIGHT, shape=MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.04
        pic = sl.shapes.add_picture(site_png, Inches(M + 0.15), Inches(1.75), height=Inches(5.0))
        if pic.width > Inches(5.3):
            r = Inches(5.3) / pic.width
            pic.width, pic.height = Inches(5.3), int(pic.height * r)
    x2 = M + 5.9
    _text(sl, x2, 1.6, 3.2, 0.35, "Site", size=16, bold=True, color=NAVY, font=HEAD)
    site_rows = list(c["site_rows"])
    wa, fa = _num(_g(st_, "excluded_wetland_acres")), _num(_g(st_, "excluded_flood_acres"))
    if wa:
        site_rows.insert(3, ("Wetland exclusion", f"{wa:,.0f} acres"))
    if fa:
        site_rows.insert(3, ("Flood-zone exclusion", f"{fa:,.0f} acres"))
    _table(sl, x2, 2.0, 3.25, site_rows[:9], col_w=[1.65, 1.6], size=11, row_h=0.3)
    x3 = x2 + 3.45
    _text(sl, x3, 1.6, 3.4, 0.35, "Design", size=16, bold=True, color=NAVY, font=HEAD)
    _table(sl, x3, 2.0, 3.4, c["design_rows"][:11], col_w=[1.5, 1.9], size=11, row_h=0.3)
    _text(sl, x2, 5.75, W - M - x2, 1.1, c["site_text"], size=11, color=SLATE)

    # ---------------------------------------------------------------- 4 energy
    sl = prs.slides.add_slide(blank)
    n += 1
    p = _g(project, "production", default={})
    _title(sl, "Energy production", c["energy_text"].split(". ")[0] + ".")
    monthly = _g(p, "monthly_mwh") or []
    if len(monthly) == 12:
        cd = CategoryChartData()
        cd.categories = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
        cd.add_series("P50 net energy (GWh)", [round(v / 1000, 2) for v in monthly])
        gf = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(M), Inches(1.6), Inches(7.4), Inches(5.2), cd)
        ch = gf.chart
        _style_chart(ch, legend=False)
        ch.has_title = True
        ch.chart_title.text_frame.text = "Monthly P50 net energy (GWh)"
        ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(13)
        ch.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = NAVY
        plot = ch.plots[0]
        plot.gap_width = 60
        plot.series[0].format.fill.solid()
        plot.series[0].format.fill.fore_color.rgb = AMBER
        plot.has_data_labels = True
        plot.data_labels.font.size = Pt(9)
        plot.data_labels.number_format = "0.0"
        plot.data_labels.number_format_is_linked = False
        plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    x2 = M + 7.8
    _text(sl, x2, 1.6, 4.5, 0.35, "Exceedance probabilities", size=16, bold=True, color=NAVY, font=HEAD)
    _table(sl, x2, 2.0, W - M - x2, c["p_rows"], header=list(c["p_header"]),
           col_w=[0.75, 0.75, 1.15, 0.9, 0.98], size=11, row_h=0.32)
    _text(sl, x2, 3.85, W - M - x2, 3.0, c["sigma_text"], size=11, color=SLATE)

    # ---------------------------------------------------------------- 5 interconnection & market
    sl = prs.slides.add_slide(blank)
    n += 1
    ic = _g(project, "interconnection", default={})
    fi = _g(project, "finance_inputs", default={})
    _title(sl, "Interconnection and market", f"POI: {_g(ic, 'name', default=NA)}")
    kv = _num(_g(ic, "voltage_kv"))
    cards = [("POI voltage", f"{kv:.0f} kV" if kv else "n/a", _g(ic, "kind", default="") or ""),
             ("Gen-tie", f"{_num(_g(ic, 'distance_mi')) or 0:.1f} mi", "straight-line to site"),
             ("Est. interconnection", _money((_num(_g(ic, "est_gen_tie_cost")) or 0) + (_num(_g(ic, "est_poi_cost")) or 0)
                                             + (_num(_g(ic, "est_upgrade_risk_cost")) or 0))
              if _num(_g(ic, "est_poi_cost")) else _money(_num(_g(fi, "interconnection_fixed"))),
              "gen-tie + POI + upgrade risk"),
             ("PV revenue", f"${_num(_g(fi, 'ppa_price_mwh')) or 0:.0f}/MWh" if _g(fi, "revenue_mode") != "Merchant only"
              else f"${_num(_g(fi, 'merchant_price_mwh')) or 0:.0f}/MWh",
              f"{_g(fi, 'ppa_term_yrs')}-yr PPA" if _g(fi, "revenue_mode") != "Merchant only" else "merchant")]
    cw = (W - 2 * M - 3 * 0.25) / 4
    for i, (lbl, val, sub) in enumerate(cards):
        _stat_card(sl, M + i * (cw + 0.25), 1.6, cw, 1.45, lbl, val, sub)
    _text(sl, M, 3.35, 6.0, 0.35, "Interconnection", size=16, bold=True, color=NAVY, font=HEAD)
    _text(sl, M, 3.8, 6.0, 3.0, c["ic_text"], size=12, color=INK)
    _text(sl, M + 6.4, 3.35, 5.9, 0.35, "Revenue structure", size=16, bold=True, color=NAVY, font=HEAD)
    rev = [r for r in c["snapshot"] if r[0] in ("PV revenue", "BESS revenue", "Target COD")]
    ec = _g(project, "incentives", "energy_community")
    if isinstance(ec, dict) and ec.get("status"):
        rev.append(("Energy community", ec["status"]))
    _table(sl, M + 6.4, 3.8, W - 2 * M - 6.4, rev, col_w=[1.9, W - 2 * M - 6.4 - 1.9], size=12, row_h=0.42)

    # ---------------------------------------------------------------- 6 financing
    sl = prs.slides.add_slide(blank)
    n += 1
    _title(sl, "Financing structure", "Sources and uses at COD, capital stack and key terms")
    if c["uses"]:
        rows = [(k, _money(v)) for k, v in c["uses"]] + [("Total uses", _money(c["uses_total"]))]
        _text(sl, M, 1.6, 4.0, 0.35, "Uses", size=16, bold=True, color=NAVY, font=HEAD)
        _table(sl, M, 2.0, 4.0, rows, col_w=[2.7, 1.3], size=11, row_h=0.29, total_last=True)
    if c["sources"]:
        rows = [(k, _money(v)) for k, v in c["sources"]] + [("Total sources", _money(c["sources_total"]))]
        _text(sl, M + 4.3, 1.6, 3.9, 0.35, "Sources", size=16, bold=True, color=NAVY, font=HEAD)
        _table(sl, M + 4.3, 2.0, 3.9, rows, col_w=[2.6, 1.3], size=11, row_h=0.29, total_last=True)
        cd = CategoryChartData()
        cd.categories = ["Capital stack"]
        for k, v in c["sources"]:
            cd.add_series(k, [round(v / 1e6, 1)])
        gf = sl.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100, Inches(M + 4.3), Inches(4.25), Inches(3.9),
                                 Inches(2.6), cd)
        ch = gf.chart
        _style_chart(ch, legend=True)
        ch.value_axis.visible = False
        ch.category_axis.visible = False
        ch.value_axis.has_major_gridlines = False
        cols = [NAVY, TEAL, AMBER, SLATE]
        for i, ser in enumerate(ch.plots[0].series):
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = cols[i % len(cols)]
        ch.plots[0].gap_width = 30
        ch.plots[0].has_data_labels = True
        ch.plots[0].data_labels.font.size = Pt(10)
        ch.plots[0].data_labels.font.color.rgb = WHITE
        ch.plots[0].data_labels.number_format = '"$"0.0"M"'
        ch.plots[0].data_labels.number_format_is_linked = False
        ch.plots[0].data_labels.position = XL_LABEL_POSITION.CENTER
    if not c["has_fin"]:
        _text(sl, M, 2.0, 8, 0.5, "n/a (finance model not run)", size=14, color=SLATE)
    _text(sl, M + 8.55, 1.6, W - 2 * M - 8.55, 0.35, "Key terms", size=16, bold=True, color=NAVY, font=HEAD)
    _table(sl, M + 8.55, 2.0, W - 2 * M - 8.55, c["fin_terms"][:12], col_w=[2.0, W - 2 * M - 8.55 - 2.0],
           size=10, row_h=0.36)

    # ---------------------------------------------------------------- 7 cash flows & returns
    sl = prs.slides.add_slide(blank)
    n += 1
    _title(sl, "Cash flows and returns", "Operating years 1-20, selected energy case")
    recs = [r for r in _annual_records(fin) if (_num(r.get("year")) or 0) > 0][:20]
    if recs:
        cd = CategoryChartData()
        cd.categories = [str(int(r["year"])) for r in recs]
        for key, lbl in (("total_revenue", "Revenue"), ("cfads", "CFADS"), ("debt_service", "Debt service"),
                         ("equity_cf", "Sponsor equity CF")):
            if all(key in r for r in recs):
                cd.add_series(lbl, [round((_num(r[key]) or 0) / 1e6, 2) for r in recs])
        gf = sl.shapes.add_chart(XL_CHART_TYPE.LINE, Inches(M), Inches(1.6), Inches(8.3), Inches(5.25), cd)
        ch = gf.chart
        _style_chart(ch, legend=True)
        ch.has_title = True
        ch.chart_title.text_frame.text = "$ millions by operating year"
        ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(13)
        ch.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = NAVY
        ch.value_axis.tick_labels.number_format = '"$"0"M"'
        ch.value_axis.tick_labels.number_format_is_linked = False
        cols = [AMBER, TEAL, NAVY, SLATE]
        for i, ser in enumerate(ch.plots[0].series):
            ser.format.line.color.rgb = cols[i % len(cols)]
            ser.format.line.width = Pt(2.5)
            ser.smooth = False
    else:
        _text(sl, M, 2.0, 8, 0.5, "n/a (finance model not run)", size=14, color=SLATE)
    x2 = M + 8.6
    stats = [("Sponsor equity IRR", cim._pct(s.get("sponsor_equity_irr", s.get("equity_irr"))), "after-tax, levered"),
             ("Project IRR", cim._pct(s.get("project_irr_after_tax")), "after-tax, unlevered"),
             ("Min DSCR", cim._x(s.get("min_dscr")), f"avg {cim._x(s.get('avg_dscr'))}"),
             ("LCOE", f"${_num(s.get('lcoe_mwh')):,.1f}/MWh" if _num(s.get("lcoe_mwh")) else NA, "nominal, simple")]
    for i, (lbl, val, sub) in enumerate(stats):
        _stat_card(sl, x2, 1.6 + i * 1.33, W - M - x2, 1.18, lbl, val, sub, dark=(i == 0))

    # ---------------------------------------------------------------- 8 risks
    sl = prs.slides.add_slide(blank)
    n += 1
    _title(sl, "Key risks and mitigants")
    risks = c["risks"][:6]
    cw, chh = (W - 2 * M - 0.3) / 2, 1.62
    for i, (risk, mit) in enumerate(risks):
        x = M + (i % 2) * (cw + 0.3)
        y = 1.3 + (i // 2) * (chh + 0.18)
        _rect(sl, x, y, cw, chh, LIGHT, shape=MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.06
        dot = _rect(sl, x + 0.2, y + 0.2, 0.36, 0.36, AMBER, shape=MSO_SHAPE.OVAL)
        dot.text_frame.text = str(i + 1)
        r = dot.text_frame.paragraphs[0].runs[0]
        r.font.size, r.font.bold, r.font.color.rgb = Pt(12), True, NAVY
        dot.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        _text(sl, x + 0.75, y + 0.18, cw - 0.95, 0.5, risk, size=13, bold=True, color=NAVY)
        _text(sl, x + 0.75, y + 0.7, cw - 0.95, chh - 0.8, mit, size=11, color=INK)

    # ---------------------------------------------------------------- 9 assumptions
    sl = prs.slides.add_slide(blank)
    n += 1
    _title(sl, "Assumptions and disclaimer")
    items = list(c["assumptions"])
    half = (len(items) + 1) // 2
    _bullets(sl, M, 1.3, (W - 2 * M - 0.4) / 2, 4.6, items[:half], size=10, space=4)
    _bullets(sl, M + (W - 2 * M) / 2 + 0.2, 1.3, (W - 2 * M - 0.4) / 2, 4.6, items[half:], size=10, space=4)
    _rect(sl, M, 6.0, W - 2 * M, 0.95, LIGHT, shape=MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.1
    _text(sl, M + 0.2, 6.08, W - 2 * M - 0.4, 0.8, c["disclaimer"], size=10, color=SLATE, italic=True,
          anchor=MSO_ANCHOR.MIDDLE)

    for i, slide in enumerate(prs.slides):
        if i > 0:
            _footer(slide, i + 1, name)
    prs.save(path)
    return path
