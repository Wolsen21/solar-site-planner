"""Build the demo outputs in examples/ (CIM deck, Excel model, site plan) for a sample site.

    python scripts/make_demo.py [--out examples]

Terrain comes from AWS terrain tiles; imagery from Google (if GOOGLE_MAPS_API_KEY is set),
Esri World Imagery, or Sentinel-2 (if rasterio + mgrs are installed). Production uses the
offline estimate unless NREL_API_KEY is set. The POIs are illustrative placeholders.
"""
from __future__ import annotations

import argparse
import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from core import cim, cim_deck, excel_model, finance, interconnect as ic, resource, site  # noqa: E402
from core.schema import ASSUMPTION_NOTES, DEFAULT_FINANCE  # noqa: E402

# Farmland west of the Kings River, Kings County CA (agricultural parcels next to operating solar)
DEMO_POLY = [[-119.8691, 36.1892], [-119.8553, 36.1892], [-119.8553, 36.1680],
             [-119.8640, 36.1680], [-119.8691, 36.1730], [-119.8691, 36.1892]]
GRID = {  # illustrative candidates only; the app pulls real ones from OpenStreetMap / HIFLD
    "substations": [
        {"name": "Demo 230 kV collector substation", "kind": "substation", "voltage_kv": 230.0,
         "distance_mi": 1.6, "lat": 36.196, "lon": -119.884},
        {"name": "Demo 115 kV substation", "kind": "substation", "voltage_kv": 115.0,
         "distance_mi": 4.6, "lat": 36.232, "lon": -119.824},
        {"name": "Demo 70 kV substation", "kind": "substation", "voltage_kv": 70.0,
         "distance_mi": 3.9, "lat": 36.140, "lon": -119.815},
    ],
    "lines": [
        {"name": "Demo 230 kV line", "kind": "line", "voltage_kv": 230.0, "distance_mi": 1.4,
         "lat": 36.182, "lon": -119.885},
    ],
    "source": "illustrative",
}


def demo_project(name="Project Sunrise", tech="Single-axis tracker", bess=True):
    p = site.polygon_from_lonlat(DEMO_POLY)
    pr = site.Projector.for_point(p.centroid.x, p.centroid.y)
    terr = site.analyze_terrain(p, pr, 10.0)
    if not terr.ok:
        raise SystemExit(f"terrain failed: {terr.message}")
    ranked = ic.rank_pois(GRID, 150.0)
    best = ranked.iloc[0].to_dict()
    lay = site.layout_rows(p, pr, site.LayoutParams(technology=tech, bess_enabled=bess, bess_mw=50, bess_mwh=200,
                                                    poi_lonlat=(best["lon"], best["lat"])), terr.steep_m,
                           terrain_res=terr)
    s = lay.stats
    ranked = ic.rank_pois(GRID, s["mwac"])
    best = ranked.iloc[0].to_dict()
    lat, lon = p.centroid.y, p.centroid.x
    try:
        src = resource.get_production(lat, lon, tech, 1.3, 0.35, 0, 14.0, None, bool(os.environ.get("NREL_API_KEY")))
    except Exception:  # noqa: BLE001
        src = resource.fallback_production(lat, lon, tech, 1.3)
    prod = resource.build_production(s["mwdc"], s["mwac"], src)
    try:
        from core import energy_community
        ec = energy_community.lookup(lat, lon, use_live=False)
    except Exception:  # noqa: BLE001
        ec = None
    fi = dict(DEFAULT_FINANCE)
    dist = float(best["distance_mi"])
    fi["interconnection_fixed"] = float(best["poi_cost"] + best["upgrade_risk_cost"])
    fi["gen_tie_per_mile"] = float(best["gen_tie_cost"] / dist) if dist else 0.0
    gt = (lay.eng or {}).get("gentie")
    gt_cost = best["gen_tie_cost"]
    if gt and abs(gt["line_lonlat"][-1][0] - best["lon"]) < 1e-4:     # routed gen-tie to the chosen POI
        dist = float(gt["miles"])
        gt_cost = fi["gen_tie_per_mile"] * dist
    alts = [{k: r[k] for k in ("name", "kind", "voltage_kv", "distance_mi", "total_cost", "fits",
                                "queue_requests", "lat", "lon")} for r in ranked.head(5).to_dict("records")]
    proj = {
        "name": name,
        "location": {"lat": lat, "lon": lon, "address": "Kings County, CA", "state": "CA", "county": "Kings"},
        "site": {"polygon_lonlat": DEMO_POLY, "gross_acres": s["gross_acres"], "buildable_acres": s["buildable_acres"],
                 "array_acres": s.get("array_acres"), "excluded_steep_acres": s["excluded_steep_acres"],
                 "setback_acres": s["setback_acres"], "mean_slope_pct": terr.mean_slope_pct,
                 "p95_slope_pct": terr.p95_slope_pct, "slope_limit_pct": 10.0, "elevation_m_mean": terr.elev_mean_m},
        "design": {"technology": tech, "mwdc": s["mwdc"], "mwac": s["mwac"], "dc_ac_ratio": s["dc_ac_ratio"],
                   "gcr": s["gcr"], "row_pitch_m": s["row_pitch_m"], "tilt_deg": s["tilt_deg"],
                   "module_w": s["module_w"], "modules": s["modules"], "num_rows": s["num_rows"],
                   "acres_per_mwdc": s["acres_per_mwdc"], "rule_of_thumb_mwdc": s["gross_acres"] / 5 * 1.3,
                   "quantities": s.get("quantities") or {}},
        "layout_objects": site.layout_objects(lay.eng),
        "storage": {"enabled": bess, "mw": 50.0 if bess else 0, "mwh": 200.0 if bess else 0, "duration_h": 4.0,
                    "location_lonlat": list(lay.bess_center) if lay.bess_center else None,
                    "acres": s["bess_pad_acres"]},
        "production": prod,
        "interconnection": {"name": best["name"], "kind": best["kind"], "voltage_kv": best["voltage_kv"],
                            "distance_mi": dist, "lat": best["lat"], "lon": best["lon"], "source": "illustrative",
                            "queue_context": "Illustrative demo POIs; run the app for OpenStreetMap / HIFLD results.",
                            "est_gen_tie_cost": gt_cost,
                            "distance_basis": "routed" if gt else "straight line", "est_poi_cost": best["poi_cost"],
                            "est_upgrade_risk_cost": best["upgrade_risk_cost"], "alternatives": alts},
        "market": {"iso": "CAISO", "hub": "SP15"},
        "incentives": {"energy_community": ec},
        "finance_inputs": fi,
        "assumptions": list(ASSUMPTION_NOTES) + [
            "Demo site: points of interconnection are illustrative placeholders, not real facilities."],
    }
    return proj, lay


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=os.path.join(os.path.dirname(__file__), "..", "examples"))
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    proj, lay = demo_project()
    fin = finance.run_finance(proj, "P50")
    png = cim.render_site_png(proj, os.path.join(a.out, "demo_site.png"), rows_lonlat=lay.rows_ll)
    cim_deck.build_cim_pptx(proj, fin, os.path.join(a.out, "demo_CIM.pptx"), site_png=png, rows_lonlat=lay.rows_ll)
    excel_model.build_workbook(proj, os.path.join(a.out, "demo_finance_model.xlsx"))
    cim.build_cim_docx(proj, fin, os.path.join(a.out, "demo_CIM.docx"), site_png=png)
    # tax equity variant: partnership flip with HoldCo back-leverage (TaxEquity sheet populated)
    te = dict(proj, finance_inputs=dict(proj["finance_inputs"], tax_structure="Tax equity partnership flip",
                                        debt_structure="HoldCo back-leverage"))
    excel_model.build_workbook(te, os.path.join(a.out, "demo_TE_finance_model.xlsx"))
    # PDF of the deck for quick viewing (needs LibreOffice on PATH; skipped otherwise)
    import shutil
    import subprocess
    if shutil.which("soffice"):
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", a.out,
                        os.path.join(a.out, "demo_CIM.pptx")], capture_output=True, timeout=300)
    print("ok", {k: round(v, 1) for k, v in proj["design"].items() if isinstance(v, float)})


if __name__ == "__main__":
    main()
