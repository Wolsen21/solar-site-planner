"""End-to-end: polygon -> terrain -> layout -> production -> finance -> Excel + CIM.

Terrain needs network access to AWS terrain tiles; skipped if unreachable.
"""
import os

import pytest

from core import cim, excel_model, finance, resource, site
from core.schema import DEFAULT_FINANCE, ASSUMPTION_NOTES

POLY = [[-119.812, 36.293], [-119.789, 36.292], [-119.786, 36.304],
        [-119.798, 36.309], [-119.813, 36.305], [-119.812, 36.293]]


def _project(tmp_path, tech="Single-axis tracker", bess=True):
    p = site.polygon_from_lonlat(POLY)
    pr = site.Projector.for_point(p.centroid.x, p.centroid.y)
    terr = site.analyze_terrain(p, pr, 10.0)
    if not terr.ok:
        pytest.skip(terr.message)
    lay = site.layout_rows(p, pr, site.LayoutParams(technology=tech, bess_enabled=bess,
                                                    bess_mw=50, bess_mwh=200,
                                                    poi_lonlat=(-119.78, 36.33)), terr.steep_m)
    s = lay.stats
    prod = resource.build_production(s["mwdc"], s["mwac"],
                                     resource.fallback_production(36.3, -119.8, tech, 1.3))
    return {
        "name": "E2E Test", "location": {"lat": 36.3, "lon": -119.8, "address": "Kings County, CA",
                                         "state": "CA", "county": "Kings"},
        "site": {"polygon_lonlat": POLY, "gross_acres": s["gross_acres"],
                 "buildable_acres": s["buildable_acres"], "excluded_steep_acres": s["excluded_steep_acres"],
                 "setback_acres": s["setback_acres"], "mean_slope_pct": terr.mean_slope_pct,
                 "p95_slope_pct": terr.p95_slope_pct, "slope_limit_pct": 10.0,
                 "elevation_m_mean": terr.elev_mean_m},
        "design": {"technology": tech, "mwdc": s["mwdc"], "mwac": s["mwac"], "dc_ac_ratio": 1.3,
                   "gcr": 0.35, "row_pitch_m": s["row_pitch_m"], "tilt_deg": s["tilt_deg"],
                   "module_w": 600, "modules": s["modules"], "num_rows": s["num_rows"],
                   "acres_per_mwdc": s["acres_per_mwdc"]},
        "storage": {"enabled": bess, "mw": 50.0 if bess else 0, "mwh": 200.0 if bess else 0,
                    "duration_h": 4.0, "location_lonlat": list(lay.bess_center), "acres": s["bess_pad_acres"]},
        "production": prod,
        "interconnection": {"name": "Test 115 kV", "kind": "substation", "voltage_kv": 115.0,
                            "distance_mi": 2.5, "lat": 36.33, "lon": -119.78, "source": "test"},
        "finance_inputs": dict(DEFAULT_FINANCE), "assumptions": list(ASSUMPTION_NOTES),
    }, lay


@pytest.mark.parametrize("tech,bess", [("Single-axis tracker", True), ("Fixed tilt", False)])
def test_pipeline(tmp_path, tech, bess):
    proj, lay = _project(tmp_path, tech, bess)
    assert 150 < proj["design"]["mwdc"] < 300
    fin = finance.run_finance(proj, "P50")
    assert fin["summary"]["total_capex"] > 0
    x = excel_model.build_workbook(proj, str(tmp_path / "m.xlsx"))
    png = cim.render_site_png(proj, str(tmp_path / "s.png"), rows_lonlat=lay.rows_ll)
    pdf = cim.build_cim_pdf(proj, fin, str(tmp_path / "c.pdf"), site_png=png)
    docx = cim.build_cim_docx(proj, fin, str(tmp_path / "c.docx"), site_png=png)
    for f in (x, png, pdf, docx):
        assert os.path.getsize(f) > 5000
