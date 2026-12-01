"""Tests for core.cim (CIM PDF / DOCX generator). Uses a stub finance result so it does
not depend on core.finance."""
from __future__ import annotations

import math
import os
import sys

import pandas as pd
import pytest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from core import cim  # noqa: E402
from core.schema import sample_project  # noqa: E402


def stub_fin(years: int = 35) -> dict:
    """A plausible finance result shaped like core.finance.run_finance output."""
    rows = []
    debt_tenor = 18
    for y in range(1, years + 1):
        energy = 172_000 * (1 - 0.005) ** (y - 1)
        ppa = y <= 20
        price = 55 * 1.02 ** (y - 1) if ppa else 42 * 1.02 ** (y - 1)
        bess = 30_000 * 9 * 12 * 1.015 ** (y - 1) if y <= 15 else 30_000 * 6 * 12
        rev = energy * price + energy * 3 + bess
        opex = 2.6e6 * 1.025 ** (y - 1)
        cfads = rev - opex
        ds = cfads / 1.30 if y <= debt_tenor else 0.0
        rows.append({"year": y, "energy_mwh": energy, "total_revenue": rev, "cfads": cfads,
                     "debt_service": ds, "equity_cf": cfads - ds})
    annual = pd.DataFrame(rows)
    summary = {
        "total_capex": 146_500_000.0,
        "capex_breakdown": {
            "pv_epc": 90_400_000.0, "bess": 33_600_000.0, "interconnection": 3_000_000.0,
            "gen_tie": 3_600_000.0, "development": 5_200_000.0, "contingency": 6_500_000.0,
        },
        "idc": 4_200_000.0,
        "term_debt": 82_000_000.0,
        "sponsor_equity": 25_400_000.0,
        "itc_amount": 42_300_000.0,
        "itc_proceeds": 38_900_000.0,
        "gearing_pct": 56.0,
        "min_dscr": 1.30,
        "avg_dscr": 1.36,
        "project_irr_after_tax": 0.087,
        "equity_irr": 0.124,
        "equity_npv": 11_800_000.0,
        "lcoe_mwh": 48.7,
        "year1_revenue": rows[0]["total_revenue"],
        "year1_ebitda": rows[0]["cfads"],
    }
    return {"annual": annual, "summary": summary}


def stub_rows(project: dict, n: int = 30) -> list:
    poly = project["site"]["polygon_lonlat"]
    lons = [p[0] for p in poly]
    lats = [p[1] for p in poly]
    lo0, lo1, la0, la1 = min(lons), max(lons), min(lats), max(lats)
    out = []
    for i in range(n):
        lon = lo0 + (lo1 - lo0) * (i + 0.5) / n
        out.append([[lon, la0 + 0.0005], [lon, la1 - 0.0005]])
    return out


def _is_pdf(path):
    with open(path, "rb") as f:
        return f.read(5) == b"%PDF-"


def test_site_png(tmp_path):
    p = sample_project()
    out = cim.render_site_png(p, str(tmp_path / "site.png"), rows_lonlat=stub_rows(p))
    assert os.path.exists(out) and os.path.getsize(out) > 20_000
    with open(out, "rb") as f:
        assert f.read(8) == b"\x89PNG\r\n\x1a\n"


def test_full_pdf_and_docx(tmp_path):
    p = sample_project()
    fin = stub_fin()
    png = cim.render_site_png(p, str(tmp_path / "site.png"), rows_lonlat=stub_rows(p))
    pdf = cim.build_cim_pdf(p, fin, str(tmp_path / "cim.pdf"), site_png=png)
    docx_path = cim.build_cim_docx(p, fin, str(tmp_path / "cim.docx"), site_png=png)
    assert _is_pdf(pdf) and os.path.getsize(pdf) > 60_000
    assert os.path.getsize(docx_path) > 60_000

    from docx import Document
    d = Document(docx_path)
    text = "\n".join(par.text for par in d.paragraphs)
    cells = "\n".join(c.text for t in d.tables for r in t.rows for c in r.cells)
    assert p["name"] in text
    assert "Key Risks" in text and "Disclaimer" in text
    assert "$146.5M" in cells            # total capex
    assert "12.4%" in cells              # equity IRR
    assert len(d.inline_shapes) == 3     # site map + 2 charts


def test_pdf_page_count_and_text(tmp_path):
    pypdf = pytest.importorskip("pypdf")
    p = sample_project()
    pdf = cim.build_cim_pdf(p, stub_fin(), str(tmp_path / "cim.pdf"),
                            site_png=cim.render_site_png(p, str(tmp_path / "s.png")))
    r = pypdf.PdfReader(pdf)
    assert 2 <= len(r.pages) <= 4
    first = r.pages[0].extract_text()
    assert "CONFIDENTIAL" in first and p["name"] in first


def test_no_storage_no_fin(tmp_path):
    p = sample_project()
    p["storage"]["enabled"] = False
    p["finance_inputs"]["revenue_mode"] = "Merchant only"
    png = cim.render_site_png(p, str(tmp_path / "site.png"))
    pdf = cim.build_cim_pdf(p, None, str(tmp_path / "cim.pdf"), site_png=png)
    dx = cim.build_cim_docx(p, None, str(tmp_path / "cim.docx"))
    assert _is_pdf(pdf) and os.path.getsize(pdf) > 20_000
    assert os.path.getsize(dx) > 20_000

    from docx import Document
    d = Document(dx)
    cells = "\n".join(c.text for t in d.tables for r in t.rows for c in r.cells)
    assert "n/a" in cells
    assert "BESS revenue" not in cells
    assert len(d.inline_shapes) == 1     # monthly chart only


def test_sparse_inputs_do_not_crash(tmp_path):
    p = {"name": "Bare", "site": {}, "design": {}, "production": {}, "assumptions": []}
    fin = {"summary": {"total_capex": float("nan"), "equity_irr": None}, "annual": pd.DataFrame()}
    cim.render_site_png(p, str(tmp_path / "s.png"))
    assert os.path.exists(cim.build_cim_pdf(p, fin, str(tmp_path / "b.pdf")))
    assert os.path.exists(cim.build_cim_docx(p, {}, str(tmp_path / "b.docx")))


def test_formatters():
    assert cim._money(146_500_000) == "$146.5M"
    assert cim._money(None) == "n/a"
    assert cim._pct(0.124) == "12.4%"
    assert cim._pct(12.4) == "12.4%"
    assert cim._pct(math.nan) == "n/a"
    assert cim._x(1.3) == "1.30x"


def test_cim_deck_pptx(tmp_path):
    from pptx import Presentation

    from core import cim_deck
    from core.finance import run_finance
    from core.schema import sample_project
    p = sample_project()
    out = cim_deck.build_cim_pptx(p, run_finance(p), str(tmp_path / "deck.pptx"), imagery=False)
    prs = Presentation(out)
    assert len(prs.slides) == 15
    assert prs.slide_width > prs.slide_height
    text = " ".join(sh.text_frame.text for sl in prs.slides for sh in sl.shapes if sh.has_text_frame)
    assert "Executive summary" in text and "Returns and sensitivities" in text
    out2 = cim_deck.build_cim_pptx(p, None, str(tmp_path / "deck_nofin.pptx"), imagery=False)
    assert len(Presentation(out2).slides) == 15
