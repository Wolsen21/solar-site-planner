"""Solar + Storage Site Planner — Streamlit app.

Run:  streamlit run app.py
"""
from __future__ import annotations

import base64
import io
import json
import os
from datetime import datetime

import altair as alt
import folium
import numpy as np
import pandas as pd
import streamlit as st
from folium.plugins import Draw, Fullscreen, Geocoder, MeasureControl
from PIL import Image
from streamlit_folium import st_folium

from components import site_editor

import ui_options
import ui_theme
from core import environment as env
from core import interconnect as ic
from core import resource, site
from core.schema import ASSUMPTION_NOTES

try:
    from core import energy_community
except Exception:  # noqa: BLE001
    energy_community = None
try:
    from core import merchant
except Exception:  # noqa: BLE001
    merchant = None

st.set_page_config(page_title="Solar Site Planner", page_icon="☀️", layout="wide",
                   initial_sidebar_state="collapsed")
ui_theme.inject_css()

OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "outputs")
os.makedirs(OUT_DIR, exist_ok=True)

# Farmland west of the Kings River, Kings County CA (same site as scripts/make_demo.py)
DEMO_POLY = [[-119.8691, 36.1892], [-119.8553, 36.1892], [-119.8553, 36.1680],
             [-119.8640, 36.1680], [-119.8691, 36.1730], [-119.8691, 36.1892]]
DEMO_CENTER = [36.1786, -119.8622]

ss = st.session_state
# the demo parcel is loaded and selected on first open
for k, v in {"center": list(DEMO_CENTER), "zoom": 15, "polygon": DEMO_POLY, "marker": None,
             "result": None, "place": "Demo: Kings County, CA", "map_key": 0,
             "blocks": [], "bess_poly": None, "keepouts": [], "last_sig": "",
             "draw_mode": "Parcel boundary"}.items():
    ss.setdefault(k, v)


def load_demo():
    ss.polygon, ss.center, ss.zoom, ss.result = DEMO_POLY, list(DEMO_CENTER), 15, None
    ss.place, ss.marker = "Demo: Kings County, CA", None
    ss.blocks, ss.bess_poly, ss.keepouts = [], None, []
    ss.map_key += 1


def fmt_m(x):
    return f"${x / 1e6:,.1f}M" if isinstance(x, (int, float)) and x == x else "n/a"


def fmt_pct(x):
    return f"{x * 100:.1f}%" if isinstance(x, (int, float)) and x == x else "n/a"


# ====================================================================================== landing
res = ss.result
if res is None:
    ui_theme.hero()
    bar = None
else:
    bar = st.empty()

# ---- start box: project, address search, keys (was the sidebar)
with st.container(border=True, key="start_box"):
    st.markdown("##### Start here: enter your site's address")
    st.caption("The demo parcel (farmland in Kings County, CA) is loaded and selected below so you can explore "
               "right away. Search an address or 'lat, lon' to move the map, then draw your own parcel.")
    sc = st.columns([3.2, 0.9, 0.9, 1.7, 1.6], vertical_alignment="bottom")
    q = sc[0].text_input("Address, place, or 'lat, lon' (worldwide)", key="addr",
                         placeholder="e.g. Hanford, CA · Seville, Spain · 36.30, -119.80")
    if sc[1].button("Search", width="stretch", type="primary", key="addr_go") and q:
        try:
            g = ic.geocode(q)
            if g:
                ss.center, ss.zoom, ss.place = [g["lat"], g["lon"]], 15, g["display_name"]
                ss.map_key += 1
            else:
                st.warning("Not found. Try 'lat, lon'.")
        except Exception as exc:  # noqa: BLE001
            st.error(f"Geocoder unavailable ({exc}). Enter coordinates as 'lat, lon'.")
    if sc[2].button("Demo", width="stretch", help="Reload the demo parcel", key="demo_btn"):
        load_demo()
    project_name = sc[3].text_input("Project name", "Project Sunrise", key="pname")
    nrel_key = sc[4].text_input("NREL API key (optional)", type="password", value="", key="nrel",  # never prefill: a hosted deploy would expose the key
                                help="Free at developer.nlr.gov/signup. Blank = server key if set, else DEMO_KEY (rate-limited). "
                                     "Outside the US, PVGIS is used and needs no key.")
    if not nrel_key:   # Streamlit Cloud: Settings -> Secrets (NREL_API_KEY = "..."); else env var
        try:
            nrel_key = st.secrets.get("NREL_API_KEY", "")
        except Exception:  # noqa: BLE001  (no secrets.toml)
            nrel_key = ""
        nrel_key = nrel_key or os.environ.get("NREL_API_KEY", "")
    if ss.place:
        st.caption(f"📍 {ss.place}")

map_box = st.container()          # satellite / topo map + parcel tools, filled below
ctx_us = res["us"] if res else True
opts = ui_options.render({"us": ctx_us, "ec": res.get("ec") if res else None})
if res and opts.get("us_override") is not None and opts["us_override"] != res["us"]:
    st.caption("Region changed since the last analysis: finance inputs use the new region now; "
               "**Run analysis** again to refresh production and screening.")
gen_box = st.container()          # one-click generate strip, filled once the model has run
fin_in = opts["fin"]
tech, is_tracker = opts["tech"], opts["tech"].startswith("Single")
bess_on, bess_mw, bess_h = opts["bess_on"], opts["bess_mw"], opts["bess_h"]
case = opts["case"]


# ====================================================================================== helpers
def esri_layers(m):
    folium.TileLayer(
        tiles="https://{s}.tile.opentopomap.org/{z}/{x}/{y}.png",
        attr="OpenTopoMap (CC-BY-SA)", name="Terrain (topo)", max_zoom=17).add_to(m)
    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Hillshade/MapServer/tile/{z}/{y}/{x}",
        attr="Esri World Hillshade", name="Hillshade", max_zoom=16).add_to(m)
    folium.TileLayer("OpenStreetMap", name="Streets").add_to(m)
    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri World Imagery", name="Satellite", max_zoom=19).add_to(m)


def rgba_to_data_url(arr: np.ndarray) -> str:
    buf = io.BytesIO()
    Image.fromarray(arr, "RGBA").save(buf, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()


def lonlat_to_latlon(coords):
    return [[c[1], c[0]] for c in coords]


DRAW_MODES = ("Parcel boundary", "Array block", "BESS yard", "Keep-out zone")


def extract_drawings(out):
    """Assign the newest shape drawn on the map to the selected draw mode, then redraw."""
    if not out:
        return
    feats = out.get("all_drawings") or []
    if not feats:
        return
    g = feats[-1].get("geometry", {})
    sig = json.dumps(g, sort_keys=True)
    if sig == ss.last_sig:
        return
    ss.last_sig = sig
    if g.get("type") == "Point":
        ss.marker = g["coordinates"]
    elif g.get("type") == "Polygon":
        coords = g["coordinates"][0]
        mode = ss.draw_mode
        if mode == "Array block":
            ss.blocks.append({"name": f"Block {len(ss.blocks) + 1}", "polygon_lonlat": coords,
                              "azimuth_deg": None})
        elif mode == "BESS yard":
            ss.bess_poly = coords
        elif mode == "Keep-out zone":
            ss.keepouts.append(coords)
        else:
            ss.polygon = coords
            ss.blocks, ss.bess_poly, ss.keepouts = [], None, []
    else:
        return
    ss.map_key += 1          # clears the drawing layer; stored shapes are redrawn with styles
    if ss.result is not None and g.get("type") == "Polygon" and ss.draw_mode != "Parcel boundary":
        ss.relayout_pending = True
    st.rerun()


# ====================================================================================== analysis
def do_layout(res, poly_ll=None):
    """(Re)run the row layout and production from cached terrain / screening results.
    Fast: no network calls, so it runs on every block / BESS / keep-out edit."""
    o = opts
    poly_ll = poly_ll or site.polygon_from_lonlat(ss.polygon)
    proj, terr, best = res["proj"], res["terrain"], res.get("best_poi")
    lp = site.LayoutParams(
        technology=tech, gcr=o["gcr"], tilt_deg=o["tilt"], module_w=int(o["module_w"]), dc_ac_ratio=o["dc_ac"],
        setback_m=o["setback"], packing_factor=o["packing"], target_mwac=o["target_mwac"],
        bess_enabled=bess_on, bess_mw=bess_mw, bess_mwh=bess_mw * bess_h,
        bess_lonlat=tuple(ss.marker) if ss.marker else None,
        poi_lonlat=(best["lon"], best["lat"]) if best else None,
        azimuth_deg=site.default_azimuth(is_tracker, poly_ll.centroid.y) + o.get("row_rotation", 0.0),
        blocks=[dict(b) for b in ss.blocks] or None, bess_polygon_lonlat=ss.bess_poly,
        keepouts_lonlat=ss.keepouts or None, detailed=o.get("detailed", True),
        road_width_m=o.get("road_width_m", 6.0), inverter_mwac=o.get("inverter_mwac", 4.0),
        max_axis_slope_pct=o.get("max_axis_slope_pct", 10.0))
    lay = site.layout_rows(poly_ll, proj, lp, terr.steep_m if terr.ok else None, res.get("excl_m") or {},
                           terrain_res=terr if terr.ok else None)
    res["layout"] = lay
    s = lay.stats
    for b in s["blocks"]:        # write back the headings actually used (auto ones resolved)
        for ub in ss.blocks:
            if ub["name"] == b["name"]:
                ub["azimuth_used"] = b["azimuth_deg"]
    grid, qdf = res.get("rank_inputs", (None, None))
    if grid is not None:
        res["poi_table"] = ic.rank_pois(grid, s["mwac"], qdf)
    f = s.get("orientation_factor", 1.0)
    rsrc = res["rsrc"]
    rs = dict(rsrc, specific_yield_kwh_kwp=rsrc["specific_yield_kwh_kwp"] * f,
              monthly_kwh_per_kwp=[m * f for m in rsrc["monthly_kwh_per_kwp"]])
    res["production"] = resource.build_production(s["mwdc"], s["mwac"], rs, o["sig_iav"], o["sig_mod"], o["avail"])
    if f < 0.9999:
        res["production"]["source"] += f" × {f:.3f} row-heading factor"
    res["layout_notes"] = s.get("layout_notes", [])


def run_analysis():
    o = opts
    poly_ll = site.polygon_from_lonlat(ss.polygon)
    c = poly_ll.centroid
    lat, lon = c.y, c.x
    proj = site.Projector.for_point(lon, lat)
    res = {"warnings": [], "info": [], "opts": {k: v for k, v in o.items() if k != "fin"}}

    with st.status("Running site analysis…", expanded=True) as status:
        st.write("Locating site…")
        loc = ic.reverse_geocode(lat, lon)
        us = (loc.get("country_code") == "US") if loc.get("country_code") else env.is_us(lat, lon)
        if o.get("us_override") is not None:      # region set on the Basic tab
            us = bool(o["us_override"])
        res["us"] = us
        res["location"] = {"lat": lat, "lon": lon, "address": ss.place or loc["label"],
                           "state": loc["state"], "county": loc["county"],
                           "country": loc.get("country") or ("United States" if us else "")}

        st.write("Searching substations and transmission lines…")
        if o["manual_poi"].strip() and ic.parse_latlon(o["manual_poi"]):
            plat, plon = ic.parse_latlon(o["manual_poi"])
            grid = {"substations": [{"name": "User-specified POI", "kind": "substation", "voltage_kv": None,
                                     "lat": plat, "lon": plon, "operator": "",
                                     "distance_mi": ic.haversine_mi(lat, lon, plat, plon)}],
                    "lines": [], "source": "User override"}
        else:
            grid = ic.find_grid(lat, lon, o["radius"], o["min_kv"])
            if not (grid.get("substations") or grid.get("lines")):
                res["warnings"].append("Could not reach OpenStreetMap/HIFLD grid data. Enter a POI override "
                                       "('lat, lon') under Advanced → Interconnection; gen-tie uses 0 mi until then.")
        res["grid"] = grid
        qdf, qmsg = ic.queue_context(loc["state"], loc["county"]) if us else (pd.DataFrame(), "Queue data is US-only.")
        res["queue"], res["queue_msg"] = qdf, qmsg

        st.write("Fetching elevation and computing slope…")
        terr = site.analyze_terrain(poly_ll, proj, o["slope_limit"], None if is_tracker else o["north_limit"])
        if not terr.ok:
            res["warnings"].append(terr.message)
        res["terrain"] = terr

        st.write("Screening wetlands and flood zones…")
        scr = env.screen(poly_ll, us, o["screen_wetlands"], o["screen_flood"]) if (
            o["screen_wetlands"] or o["screen_flood"]) else {"wetlands": None, "flood": None, "ran": [], "failed": []}
        res["env"] = scr
        if scr["failed"]:
            res["warnings"].append("Environmental screens not run (source unreachable): "
                                   + ", ".join(f.split(":")[0] for f in scr["failed"]))
            res["env_errors"] = scr["failed"]
        excl = {}
        if scr.get("wetlands") is not None and not scr["wetlands"].is_empty:
            excl["wetlands"] = (proj.fwd(scr["wetlands"]), o["wetland_buffer"])
        if scr.get("flood") is not None and not scr["flood"].is_empty:
            excl["flood"] = (proj.fwd(scr["flood"]), 0.0)

        if energy_community and us:
            st.write("Checking energy community status…")
            try:
                res["ec"] = energy_community.lookup(lat, lon)
            except Exception as exc:  # noqa: BLE001
                res["ec"] = {"status": "Unknown", "notes": str(exc)[:150]}

        # rank POIs using a first-pass capacity estimate (rule of thumb) so the pad sits near the best POI
        mwac_guess = o["target_mwac"] or site.acres(proj.fwd(poly_ll)) / 5.0
        ranked = ic.rank_pois(grid, mwac_guess, qdf)
        res["poi_table"] = ranked
        best = ranked.iloc[0].to_dict() if not ranked.empty else None

        res["excl_m"], res["rank_inputs"] = excl, (grid, qdf)
        res["proj"] = proj
        st.write("Modelling production, then laying out rows and the BESS yard…")
        res["rsrc"] = resource.get_production(lat, lon, tech, o["dc_ac"], o["gcr"], o["tilt"], o["losses"],
                                              nrel_key or None, o["use_api"], us=us)
        if res["rsrc"].get("is_estimate"):
            res["warnings"].append("Production uses the offline estimate: " + res["rsrc"]["source"])
        res["best_poi"] = best
        do_layout(res, poly_ll)

        if merchant and us:
            try:
                iso, hub = merchant.hub_for_location(lat, lon, loc["state"])
                res["market"] = {"iso": iso, "hub": hub}
            except Exception as exc:  # noqa: BLE001
                res["market"] = {"iso": None, "hub": None, "error": str(exc)[:150]}
        status.update(label="Analysis complete", state="complete")
    ss.result = res


def selected_poi(res):
    t = res.get("poi_table")
    if t is None or t.empty:
        return None
    idx = ss.get("poi_idx", 0)
    idx = idx if idx < len(t) else 0
    return t.iloc[idx].to_dict()


def _poi_alternatives(res, n: int = 5) -> list:
    t = res.get("poi_table")
    if t is None or t.empty:
        return []
    keep = ["name", "kind", "voltage_kv", "distance_mi", "total_cost", "fits", "queue_requests", "lat", "lon"]
    return [{k: r.get(k) for k in keep} for r in t.head(n).to_dict("records")]



def build_project(res) -> dict:
    s, terr, prod = res["layout"].stats, res["terrain"], res["production"]
    ro = res["opts"]
    poi = selected_poi(res) or {}
    fin = dict(fin_in)
    dist = float(poi.get("distance_mi") or 0.0)
    gt_cost = poi.get("gen_tie_cost")
    if ro.get("auto_ic_cost", True) and poi:
        fin["interconnection_fixed"] = float(poi["poi_cost"] + poi["upgrade_risk_cost"])
        fin["gen_tie_per_mile"] = float(poi["gen_tie_cost"] / dist) if dist > 0 else 0.0
    # routed gen-tie from the engineering layout replaces the straight line when it ends at this POI
    gt = (res["layout"].eng or {}).get("gentie") if res["layout"].eng else None
    dist_basis = "straight line"
    if gt and gt.get("miles") and poi.get("lon") is not None and \
            abs(gt["line_lonlat"][-1][0] - poi["lon"]) < 1e-4 and abs(gt["line_lonlat"][-1][1] - poi["lat"]) < 1e-4:
        per_mi = fin.get("gen_tie_per_mile") or ((gt_cost / dist) if gt_cost and dist > 0 else 0.0)
        dist, dist_basis = float(gt["miles"]), "routed around wetlands, steep ground and keep-outs"
        if gt_cost is not None:
            gt_cost = per_mi * dist
    mwh = bess_mw * bess_h if bess_on else 0.0
    env_ac = s.get("excluded_env_acres", {})
    return {
        "name": project_name,
        "location": res["location"],
        "site": {
            "polygon_lonlat": ss.polygon,
            "gross_acres": s["gross_acres"], "buildable_acres": s["buildable_acres"],
            "array_acres": s["array_acres"], "excluded_steep_acres": s["excluded_steep_acres"],
            "excluded_wetland_acres": env_ac.get("wetlands", 0.0), "excluded_flood_acres": env_ac.get("flood", 0.0),
            "setback_acres": s["setback_acres"], "mean_slope_pct": terr.mean_slope_pct,
            "p95_slope_pct": terr.p95_slope_pct, "slope_limit_pct": ro["slope_limit"],
            "elevation_m_mean": terr.elev_mean_m,
        },
        "design": {
            "technology": s["technology"], "mwdc": s["mwdc"], "mwac": s["mwac"], "dc_ac_ratio": s["dc_ac_ratio"],
            "gcr": s["gcr"], "row_pitch_m": s["row_pitch_m"], "tilt_deg": s["tilt_deg"],
            "module_w": s["module_w"], "modules": s["modules"], "num_rows": s["num_rows"],
            "acres_per_mwdc": s["acres_per_mwdc"], "rule_of_thumb_mwdc": s["gross_acres"] / 5 * s["dc_ac_ratio"],
            "orientation_factor": s.get("orientation_factor", 1.0),
            "blocks": [{k: b[k] for k in ("name", "azimuth_deg", "auto", "usable_acres", "rows", "mwdc")}
                       for b in s.get("blocks", [])],
            "quantities": s.get("quantities") or {},
        },
        "storage": {
            "enabled": bess_on, "mw": bess_mw if bess_on else 0.0, "mwh": mwh,
            "duration_h": bess_h if bess_on else 0.0,
            "location_lonlat": list(res["layout"].bess_center) if res["layout"].bess_center else None,
            "acres": s["bess_pad_acres"],
        },
        "production": prod,
        "interconnection": {
            "name": poi.get("name", "Not found"), "kind": poi.get("kind", ""),
            "voltage_kv": poi.get("voltage_kv"), "distance_mi": dist, "distance_basis": dist_basis,
            "lat": poi.get("lat"), "lon": poi.get("lon"),
            "source": res["grid"].get("source", ""), "queue_context": res.get("queue_msg", ""),
            "est_gen_tie_cost": gt_cost, "est_poi_cost": poi.get("poi_cost"),
            "est_upgrade_risk_cost": poi.get("upgrade_risk_cost"),
            "alternatives": _poi_alternatives(res),
        },
        "layout_objects": site.layout_objects(res["layout"].eng),
        "market": res.get("market") or {},
        "incentives": {"energy_community": res.get("ec")},
        "finance_inputs": fin,
        "assumptions": list(ASSUMPTION_NOTES) + [
            f"Layout: {s['technology']}, GCR {s['gcr']:.2f}, setback {ro['setback']:.0f} m, packing "
            f"{ro['packing']:.0%}, slope limit {ro['slope_limit']:.1f}%.",
            f"Production source: {prod['source']}",
            "Interconnection cost: voltage-class rules of thumb (gen-tie $/mi, POI bay/switchyard, "
            "upgrade-risk adder when MWac exceeds a typical limit for the voltage). Placeholder." if ro.get("auto_ic_cost")
            else "Interconnection cost: user inputs.",
            "Environmental screens run: " + (", ".join(res["env"].get("ran", [])) or "none") + ".",
        ],
        "generated": datetime.now().isoformat(timespec="minutes"),
    }


@st.cache_data(show_spinner=False)
def _run_fin_cached(project_json: str, case: str):
    from core import finance
    return finance.run_finance(json.loads(project_json), case=case)


def _slug():
    return "".join(ch if ch.isalnum() else "_" for ch in project_name).strip("_") or "project"


def gen_excel(project):
    from core import excel_model
    path = os.path.join(OUT_DIR, f"{_slug()}_finance_model.xlsx")
    excel_model.build_workbook(project, path, case=case)
    ss.xlsx = path
    return path


def gen_deck(project, fin, res):
    from core import cim, cim_deck
    png = cim.render_site_png(project, os.path.join(OUT_DIR, f"{_slug()}_site.png"),
                              rows_lonlat=res["layout"].rows_ll)
    path = os.path.join(OUT_DIR, f"{_slug()}_CIM.pptx")
    cim_deck.build_cim_pptx(project, fin, path, site_png=png, rows_lonlat=res["layout"].rows_ll)
    ss.pptx = path
    return path


def run_fin(project):
    try:
        return _run_fin_cached(json.dumps(project, default=str), case), None
    except Exception as exc:  # noqa: BLE001
        return None, exc


# ====================================================================================== tabs
warn_box = st.container()
BLOCK_COLORS = ("#3D8BFD", "#A06CFF", "#2EC4B6", "#FF7A59", "#E0C341", "#5AD17A")


def _fc(features):
    return {"type": "FeatureCollection", "features": features}


def _feat(gtype, coords, **props):
    geom = {"type": "Polygon", "coordinates": [coords]} if gtype == "poly" else {"type": "LineString", "coordinates": coords}
    return {"type": "Feature", "geometry": geom, "properties": props}


def _eng_layers(m, e):
    """Engineering objects from the detailed layout: trackers, power blocks, roads, yard, gen-tie, fence."""
    q = e.get("quantities", {})
    unit = q.get("unit_label", "trackers")
    if e.get("fence"):
        folium.GeoJson(_fc([_feat("line", r) for r in e["fence"]["polygons_lonlat"]]),
                       name=f"Fence ({q.get('fence_km', 0):.1f} km)",
                       style_function=lambda f: {"color": "#C9CED6", "weight": 1.2, "dashArray": "3 4"}).add_to(m)
    if e.get("power_blocks"):
        folium.GeoJson(_fc([_feat("poly", b["polygon_lonlat"], label=f"Power block {b['id']}: {b['mwdc']:.1f} MWdc, "
                                  f"{b['units']} {unit}") for b in e["power_blocks"] if b["polygon_lonlat"]]),
                       name=f"Power blocks ({len(e['power_blocks'])})", show=False,
                       style_function=lambda f: {"color": "#FFB21E", "weight": 1, "fillOpacity": 0.04},
                       tooltip=folium.GeoJsonTooltip(["label"], labels=False)).add_to(m)
    if e.get("roads"):
        folium.GeoJson(_fc([_feat("line", r["line_lonlat"], label=f"{r['kind'].title()} road, {r['width_m']:.0f} m")
                            for r in e["roads"]]),
                       name=f"Roads ({q.get('road_km', 0):.1f} km)",
                       style_function=lambda f: {"color": "#B8A27A", "weight": 4, "opacity": 0.9},
                       tooltip=folium.GeoJsonTooltip(["label"], labels=False)).add_to(m)
    if e.get("trackers"):
        folium.GeoJson(_fc([_feat("poly", t["polygon_lonlat"]) for t in e["trackers"] if t["polygon_lonlat"]]),
                       name=f"PV {unit} ({len(e['trackers']):,})",
                       style_function=lambda f: {"color": "#4C8DFF", "weight": 0.6, "fillColor": "#2A5DB0",
                                                 "fillOpacity": 0.85}).add_to(m)
    if e.get("dropped"):
        folium.GeoJson(_fc([_feat("line", d["line_lonlat"]) for d in e["dropped"]]),
                       name=f"Dropped {unit}: too steep ({len(e['dropped'])})",
                       style_function=lambda f: {"color": "#FF3B30", "weight": 2, "dashArray": "2 3"}).add_to(m)
    if e.get("power_blocks"):
        skids = folium.FeatureGroup(name="Inverter / MV skids")
        for b in e["power_blocks"]:
            folium.CircleMarker([b["inverter_lonlat"][1], b["inverter_lonlat"][0]], radius=4, color="#FFB21E",
                                fill=True, fill_opacity=1, weight=1,
                                tooltip=f"Skid PB{b['id']}: {b['mwac']:.1f} MWac / {b['mwdc']:.1f} MWdc").add_to(skids)
        skids.add_to(m)
    if e.get("bess"):
        folium.GeoJson(_fc([_feat("poly", b["polygon_lonlat"], kind=b["kind"]) for b in e["bess"]]),
                       name=f"BESS containers ({q.get('bess_containers', 0)}) + PCS",
                       style_function=lambda f: {"color": "#00E5A0" if f["properties"]["kind"] == "container"
                                                 else "#FFFFFF", "weight": 0.8, "fillOpacity": 0.8}).add_to(m)
    if e.get("substation"):
        folium.GeoJson(_feat("poly", e["substation"]["polygon_lonlat"]), name="Project substation",
                       style_function=lambda f: {"color": "#B388FF", "weight": 2, "fillOpacity": 0.45},
                       tooltip="Project substation").add_to(m)
    if e.get("gentie"):
        g = e["gentie"]
        folium.GeoJson(_feat("line", g["line_lonlat"]), name=f"Gen-tie ({g['miles']:.2f} mi routed)",
                       style_function=lambda f: {"color": "#FF2D95", "weight": 3.5, "dashArray": "10 6"},
                       tooltip=f"Gen-tie {g['miles']:.2f} mi routed vs {g['straight_miles'] or 0:.2f} mi straight").add_to(m)


def _quantity_rows(q: dict) -> dict:
    u = q.get("unit_label", "trackers")
    items = [(f"PV {u}", f"{q['units']:,}"), ("Modules", f"{q['modules']:,}"), ("Piles", f"{q['piles']:,}"),
             (f"{u.title()} dropped (axis grade)", f"{q['dropped_units_slope']:,}"),
             ("Power blocks / inverter skids", f"{q['power_blocks']} × {q['inverter_mwac']:.1f} MWac"),
             ("Roads", f"{q['road_km']:.2f} km ({q['road_acres']:.1f} ac)"), ("Fence", f"{q['fence_km']:.2f} km"),
             ("DC collection (est.)", f"{q['dc_cable_km']:.1f} km"), ("MV collection (est.)", f"{q['mv_cable_km']:.1f} km"),
             ("BESS containers / PCS", f"{q['bess_containers']} / {q['bess_pcs']}")]
    if q.get("gentie_mi_routed"):
        items.append(("Gen-tie routed / straight", f"{q['gentie_mi_routed']:.2f} / {q['gentie_mi_straight'] or 0:.2f} mi"))
    return {"Item": [a for a, _ in items], "Quantity": [b for _, b in items]}


def _eng_geojson(e) -> list:
    """Engineering objects as GeoJSON features (Layout GeoJSON export)."""
    if not e:
        return []
    out = [_feat("poly", t["polygon_lonlat"], layer="pv_unit", id=t["id"], block=t["block"],
                 power_block=t["power_block"], modules=t["modules"]) for t in e["trackers"] if t["polygon_lonlat"]]
    out += [_feat("poly", b["polygon_lonlat"], layer="power_block", id=b["id"], mwdc=round(b["mwdc"], 3))
            for b in e["power_blocks"] if b["polygon_lonlat"]]
    out += [{"type": "Feature", "properties": {"layer": "inverter_skid", "power_block": b["id"]},
             "geometry": {"type": "Point", "coordinates": b["inverter_lonlat"]}} for b in e["power_blocks"]]
    out += [_feat("line", r["line_lonlat"], layer="road", kind=r["kind"], width_m=r["width_m"]) for r in e["roads"]]
    out += [_feat("poly", b["polygon_lonlat"], layer=f"bess_{b['kind']}") for b in e["bess"]]
    if e.get("substation"):
        out.append(_feat("poly", e["substation"]["polygon_lonlat"], layer="substation"))
    if e.get("gentie"):
        out.append(_feat("line", e["gentie"]["line_lonlat"], layer="gentie", miles=round(e["gentie"]["miles"], 3)))
    if e.get("fence"):
        out += [_feat("line", r, layer="fence") for r in e["fence"]["polygons_lonlat"]]
    return out


def _site_map_layers(m, res):
    """Stored parcel / blocks / BESS yard / keep-outs, plus the last layout if analysed."""
    if ss.polygon:
        folium.Polygon(lonlat_to_latlon(ss.polygon), color="#FFB21E", weight=3, fill=True,
                       fill_opacity=0.06, tooltip="Parcel boundary").add_to(m)
    lay = res["layout"] if res else None
    if res:
        terr = res["terrain"]
        if terr.ok and terr.raster:
            folium.raster_layers.ImageOverlay(rgba_to_data_url(terr.raster["image"]),
                                              bounds=terr.raster["bounds"], name="Slope (green flat → red steep)",
                                              opacity=0.55, show=False).add_to(m)
        if lay.excluded_ll is not None:
            folium.GeoJson(site.geojson(lay.excluded_ll), name="Excluded (setback, slope, wetlands, flood, keep-out)",
                           style_function=lambda f: {"color": "#FF3B30", "weight": 1, "fillColor": "#FF3B30",
                                                     "fillOpacity": 0.28}).add_to(m)
    for i, b in enumerate(ss.blocks):
        c = BLOCK_COLORS[i % len(BLOCK_COLORS)]
        az = b.get("azimuth_used", b.get("azimuth_deg"))
        tip = f"{b['name']} · heading {'auto' if b.get('azimuth_deg') is None else ''}{'' if az is None else f' {az:.0f}°'}"
        folium.Polygon(lonlat_to_latlon(b["polygon_lonlat"]), color=c, weight=2, dash_array="6",
                       fill=True, fill_opacity=0.10, tooltip=tip).add_to(m)
    for k in ss.keepouts:
        folium.Polygon(lonlat_to_latlon(k), color="#FF3B30", weight=2, fill=True, fill_opacity=0.35,
                       tooltip="Keep-out zone").add_to(m)
    if ss.bess_poly:
        folium.Polygon(lonlat_to_latlon(ss.bess_poly), color="#00E5A0", weight=2, dash_array="4",
                       fill=False, tooltip="BESS yard (drawn)").add_to(m)
    if lay is not None and lay.eng:
        _eng_layers(m, lay.eng)
    elif lay is not None:
        rows_fg = folium.FeatureGroup(name=f"PV rows ({lay.stats['num_rows']})")
        if lay.rows_ll:
            folium.GeoJson({"type": "MultiLineString", "coordinates": lay.rows_ll},
                           style_function=lambda f: {"color": "#7FB2FF", "weight": 1.5, "opacity": 0.95}).add_to(rows_fg)
        rows_fg.add_to(m)
        if lay.bess_ll is not None:
            folium.GeoJson(site.geojson(lay.bess_ll), name="BESS + substation yard",
                           style_function=lambda f: {"color": "#00E5A0", "weight": 2, "fillOpacity": 0.55},
                           tooltip=f"BESS + project substation ({lay.stats['bess_pad_acres']:.1f} ac)").add_to(m)
    if ss.marker:
        folium.Marker([ss.marker[1], ss.marker[0]], tooltip="BESS / substation location",
                      icon=folium.Icon(color="green", icon="flash")).add_to(m)


MODE_HELP = {
    "Parcel boundary": "Draw the parcel with ⬟ or ▭. Replaces the current parcel and clears blocks.",
    "Array block": "Draw where the solar goes. Each block gets its own row heading (auto by default). "
                   "Blocks are trimmed to buildable ground. No blocks = fill the whole parcel.",
    "BESS yard": "Draw the battery + substation yard. Or drop a 📍 marker and the app sizes the yard there.",
    "Keep-out zone": "Draw areas to avoid (homes, easements, ponds the screens missed, access roads).",
}


# ====================================================================================== interactive editor
@st.cache_data(show_spinner=False, ttl=24 * 3600)
def _editor_image_cached(parcel_json: str):
    from core import imagery
    poly = json.loads(parcel_json)
    b = imagery.bounds_for_polygon(poly, pad=0.35)
    bm = imagery.fetch_basemap(b, px_w=1600, timeout=8)
    if bm is None:
        raise RuntimeError("; ".join(imagery.fetch_basemap.last_errors) or "no imagery provider answered")
    buf = io.BytesIO()
    bm.img.convert("RGB").save(buf, format="JPEG", quality=82)
    w, s_ = imagery.unmerc(bm.bounds[0], bm.bounds[1])
    e, n = imagery.unmerc(bm.bounds[2], bm.bounds[3])
    return {"url": "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode(),
            "bounds": [[w, s_], [e, n]], "source": bm.source}


def _editor_image(parcel_json: str):
    """Site satellite image as an offline basemap for the editor (Google key > Esri > Sentinel-2).
    Failures are not cached, so a later try can succeed."""
    try:
        return _editor_image_cached(parcel_json)
    except Exception as exc:  # noqa: BLE001
        st.caption(f"Site image unavailable ({str(exc)[:120]}).")
        return None


def render_site_editor():
    """MapLibre editor: edits come back as parcel / block polygons + headings / keep-outs / BESS yard."""
    res_ = ss.result
    lay = res_["layout"] if res_ else None
    img = None
    if ss.polygon and ss.get("editor_img_on"):
        with st.spinner("Fetching site imagery…"):
            img = _editor_image(json.dumps(ss.polygon))
    data = site_editor.editor_data(
        ss.polygon, ss.blocks, ss.keepouts, ss.bess_poly, lay,
        center=[ss.center[1], ss.center[0]] if not ss.polygon else None, zoom=ss.zoom, image=img,
        view=ss.get("editor_view"), basemap="image" if img else "esri", tracker=is_tracker,
        bess_mw=bess_mw if bess_on else 0, bess_mwh=bess_mw * bess_h if bess_on else 0)
    ev = site_editor.site_editor(data, height=640, key=f"site_editor{ss.map_key}")
    st.caption("🖱️ **Select** to drag, rotate (orange handle) and reshape · **Block / Rect** to add array blocks · "
               "**Paint** keep-outs · click a row for its tracker / module counts · **3D** tilts with terrain. Undo: Ctrl+Z.")
    st.checkbox("Use downloaded site image as the basemap (for networks that block map tiles)",
                key="editor_img_on")
    if not ev or (ev.get("nonce"), ev.get("seq")) == ss.get("editor_seen"):
        return
    ss.editor_seen = (ev.get("nonce"), ev.get("seq"))
    if ev.get("view"):
        ss.editor_view = ev["view"]
    pr = res_["proj"] if res_ else None
    d = site_editor.apply_edit(ev, pr)
    old_parcel = site_editor._ring(ss.polygon)
    used = {b["name"]: b.get("azimuth_used") for b in ss.blocks}
    ss.blocks = [dict(b, azimuth_used=used.get(b["name"])) for b in d["blocks"]]
    ss.keepouts, ss.bess_poly = d["keepouts"], d["bess_poly"]
    if d["parcel"] and d["parcel"] != old_parcel:
        ss.polygon = d["parcel"]
        if res_:
            st.toast("Parcel changed: click **Re-run full analysis** to re-screen terrain and wetlands.")
    elif res_:
        ss.relayout_pending = True
    st.rerun()

with map_box:
    st.markdown("##### Site map and layout")
    st.caption("Basemaps (Satellite, Terrain topo, Hillshade, Streets) and the slope / exclusion / row layers are "
               "in the box at the top right of the map. Measure with 📏, search with 🔍.")
    ss.map_editor = st.segmented_control(
        "Map", ("Interactive editor", "Classic draw"), default=ss.get("map_editor", "Interactive editor"),
        key="map_editor_ctl", help="Interactive editor: select, drag, rotate and snap blocks, remove rows "
        "(with counts), paint keep-outs, 3D with terrain. Classic draw: the original draw-and-replace map."
    ) or "Interactive editor"
    use_editor = ss.map_editor == "Interactive editor"
    if not use_editor:
        mc = st.columns([2.2, 3], vertical_alignment="center")
        ss.draw_mode = mc[0].segmented_control("Draw on the map", DRAW_MODES, default=ss.draw_mode,
                                               key="draw_mode_ctl") or "Parcel boundary"
        mc[1].caption("✏️ " + MODE_HELP[ss.draw_mode])
    left, right = st.columns([3, 1])
    with left:
        if use_editor:
            render_site_editor()
        else:
            m = folium.Map(location=ss.center, zoom_start=ss.zoom, tiles=None, control_scale=True)
            esri_layers(m)
            Draw(export=False, draw_options={"polyline": False, "circle": False, "circlemarker": False,
                                              "polygon": {"allowIntersection": False, "showArea": True},
                                              "rectangle": True, "marker": True},
                 edit_options={"edit": False, "remove": False}).add_to(m)
            Geocoder(collapsed=True, add_marker=False).add_to(m)
            MeasureControl(primary_length_unit="miles", primary_area_unit="acres").add_to(m)
            Fullscreen().add_to(m)
            _site_map_layers(m, ss.result)
            folium.LayerControl(collapsed=False, position="topright").add_to(m)
            out = st_folium(m, height=620, use_container_width=True, key=f"drawmap{ss.map_key}",
                            returned_objects=["all_drawings"])
            extract_drawings(out)
    with right:
        res_ = ss.result
        if ss.polygon:
            p = site.polygon_from_lonlat(ss.polygon)
            pr = site.Projector.for_point(p.centroid.x, p.centroid.y)
            ac = site.acres(pr.fwd(p))
            if res_:
                st_ = res_["layout"].stats
                st.metric("Layout capacity", f"{st_['mwdc']:,.1f} MWdc", f"{st_['mwac']:,.1f} MWac",
                          delta_color="off")
                qt = st_.get("quantities") or {}
                if qt:
                    st.caption(f"{qt['units']:,} {qt['unit_label']} · {qt['power_blocks']} power blocks · "
                               f"{qt['road_km']:.1f} km roads" + (f" · gen-tie {qt['gentie_mi_routed']:.2f} mi"
                                                                  if qt.get("gentie_mi_routed") else ""))
                st.caption(f"{st_['num_rows']:,} rows on {st_['buildable_acres']:,.0f} buildable of "
                           f"{ac:,.0f} ac · {st_['acres_per_mwac']:,.1f} ac/MWac "
                           f"(rule of thumb would say ~{ac / 5:,.0f} MWac)")
                for n in res_.get("layout_notes") or []:
                    st.warning(n)
            else:
                st.metric("Parcel", f"{ac:,.1f} acres", f"{ac * 0.404686:,.1f} ha", delta_color="off")
                st.caption(f"Pre-analysis estimate only (5 ac/MWac): ~{ac / 5:,.0f} MWac. **Run analysis** "
                           "screens slope, wetlands and flood zones and lays out real rows.")
            if st.button("▶️ Run analysis" if not res_ else "🔄 Re-run full analysis", type="primary",
                         width="stretch", key="run_btn"):
                ss.run_pending = True      # runs once the options below are read
            if res_ and st.button("📐 Update layout", width="stretch", key="relayout_btn",
                                  help="Re-lays rows with the current blocks, headings and design options using "
                                       "the cached terrain and screens (no new downloads)."):
                ss.relayout_pending = True
            cc = st.columns(2)
            if cc[0].button("Clear blocks", width="stretch", disabled=not (ss.blocks or ss.bess_poly or ss.keepouts)):
                ss.blocks, ss.bess_poly, ss.keepouts = [], None, []
                ss.map_key += 1
                if res_:
                    ss.relayout_pending = True
            if cc[1].button("Clear site", width="stretch"):
                ss.polygon, ss.marker, ss.result = None, None, None
                ss.blocks, ss.bess_poly, ss.keepouts = [], None, []
                ss.map_key += 1
                st.rerun()
        else:
            st.info("No parcel yet: choose **Parcel boundary** and draw it on the map.")
        with st.expander("Paste GeoJSON / coordinates"):
            txt = st.text_area("GeoJSON polygon or [[lon,lat],...]", height=100)
            if st.button("Use pasted shape") and txt.strip():
                try:
                    js = json.loads(txt)
                    if isinstance(js, dict):
                        g = js.get("geometry", js)
                        if g.get("type") == "FeatureCollection":
                            g = g["features"][0]["geometry"]
                        coords = g["coordinates"][0]
                    else:
                        coords = js
                    ss.polygon = coords
                    ss.center = [float(np.mean([c[1] for c in coords])), float(np.mean([c[0] for c in coords]))]
                    ss.map_key += 1
                    st.rerun()
                except Exception as exc:  # noqa: BLE001
                    st.error(f"Could not parse: {exc}")

    # ---- array blocks: per-block heading + stats
    if ss.blocks:
        st.markdown("**Array blocks** · heading = tracker axis bearing (0° = north-south) or fixed-tilt facing "
                    "azimuth (180° = south). Leave blank for auto (best fit on the block's buildable ground).")
        stats_by = {b["name"]: b for b in (ss.result["layout"].stats.get("blocks", []) if ss.result else [])}
        df_b = pd.DataFrame([{
            "Block": b["name"], "Heading (°)": b.get("azimuth_deg"),
            "Used (°)": stats_by.get(b["name"], {}).get("azimuth_deg"),
            "Usable ac": stats_by.get(b["name"], {}).get("usable_acres"),
            "Rows": stats_by.get(b["name"], {}).get("rows"),
            "MWdc": stats_by.get(b["name"], {}).get("mwdc")} for b in ss.blocks])
        ed = st.data_editor(
            df_b, key=f"blocks_ed{ss.map_key}", num_rows="dynamic", width="stretch", hide_index=True,
            disabled=["Block", "Used (°)", "Usable ac", "Rows", "MWdc"],
            column_config={"Heading (°)": st.column_config.NumberColumn(min_value=-180, max_value=360, step=1,
                                                                         help="Blank = auto"),
                           "Used (°)": st.column_config.NumberColumn(format="%.0f"),
                           "Usable ac": st.column_config.NumberColumn(format="%.1f"),
                           "MWdc": st.column_config.NumberColumn(format="%.1f")})
        new_blocks, changed = [], len(ed) != len(ss.blocks)
        by_name = {b["name"]: b for b in ss.blocks}
        for _, r in ed.iterrows():
            nm = r["Block"]
            src = by_name.get(nm)
            if src is None:            # renamed rows: match by position
                continue
            hd = r["Heading (°)"]
            hd = None if hd is None or (isinstance(hd, float) and np.isnan(hd)) else float(hd)
            if hd != src.get("azimuth_deg"):
                changed = True
            new_blocks.append(dict(src, azimuth_deg=hd))
        if changed:
            ss.blocks = new_blocks
            if ss.result:
                ss.relayout_pending = True
            ss.map_key += 1
            st.rerun()

if ss.pop("run_pending", False):
    run_analysis()
    st.rerun()
if ss.pop("relayout_pending", False) and ss.result is not None:
    with st.spinner("Updating layout…"):
        do_layout(ss.result)
    st.rerun()

tabs = st.tabs(["📐 Layout", "🧊 3D view", "⚡ Production", "🔌 Interconnection", "💵 Finance", "📦 Exports"])
res = ss.result
project = build_project(res) if res else None
fin, fin_err = run_fin(project) if project else (None, None)

if res and bar is not None:
    _s, _p = res["layout"].stats, res["production"]
    _sm = (fin or {}).get("summary", {}) if fin else {}
    _chips = [("MWdc", f"{_s['mwdc']:,.0f}"), ("MWac", f"{_s['mwac']:,.0f}"),
              ("P50 yr-1", f"{_p.get('p50_mwh', 0) / 1000:,.0f} GWh")]
    if bess_on:
        _chips.append(("Storage", f"{bess_mw * bess_h:,.0f} MWh"))
    if _sm.get("total_capex"):
        _chips.append(("Capex", fmt_m(_sm["total_capex"])))
    _chips.append(("Sponsor IRR", fmt_pct(_sm.get("equity_irr")) if _sm else "n/a"))
    with bar.container():
        ui_theme.project_bar(project_name, ss.place or res["location"].get("address", ""), _chips)

with gen_box:
    g = st.columns([1.4, 1, 1, 2.2])
    if res and project:
        go = g[0].button("⚡ Generate model + CIM", type="primary", width="stretch", key="gen_all",
                         disabled=fin is None)
        if go or ss.pop("gen_pending", False):
            with st.spinner("Building the Excel model and CIM deck…"):
                for fn, args, what in ((gen_excel, (project,), "Excel"), (gen_deck, (project, fin, res), "CIM deck")):
                    try:
                        fn(*args)
                    except Exception as exc:  # noqa: BLE001
                        st.error(f"{what} build failed: {exc}")
        if ss.get("xlsx") and os.path.exists(ss.xlsx):
            g[1].download_button("⬇️ Excel model", open(ss.xlsx, "rb").read(), key="dl_x_top",
                                 file_name=os.path.basename(ss.xlsx), width="stretch")
        if ss.get("pptx") and os.path.exists(ss.pptx):
            g[2].download_button("⬇️ CIM deck", open(ss.pptx, "rb").read(), key="dl_p_top",
                                 file_name=os.path.basename(ss.pptx), width="stretch")
        g[3].caption("Uses the inputs above. Change a slider and generate again; more formats under **Exports**.")
    elif ss.get("polygon"):
        if g[0].button("▶️ Run analysis + generate", type="primary", width="stretch", key="gen_run"):
            run_analysis()
            ss.gen_pending = True
            st.rerun()
        g[3].caption("Analyzes the drawn site, then builds the Excel model and CIM deck.")
    else:
        g[0].button("⚡ Generate model + CIM", width="stretch", key="gen_off", disabled=True)
        g[3].caption("Load the demo or draw a site on the map first.")

if res and res["warnings"]:
    with warn_box:
        for w in res["warnings"]:
            st.warning("⚠️ " + w)

# ------------------------------------------------------------------ Layout tab
with tabs[0]:
    if not res:
        st.info("Draw a site and run the analysis first.")
    else:
        s, lay, terr = res["layout"].stats, res["layout"], res["terrain"]
        k = st.columns(6)
        k[0].metric("Gross area (ac)", f"{s['gross_acres']:,.0f}")
        k[1].metric("Buildable (ac)", f"{s['buildable_acres']:,.0f}")
        k[2].metric("MWdc", f"{s['mwdc']:,.1f}")
        k[3].metric("MWac", f"{s['mwac']:,.1f}", f"5 ac/MW rule: {s['rule_of_thumb_mwac']:,.0f}", delta_color="off")
        k[4].metric("Acres / MWac", f"{s['acres_per_mwac']:,.2f}")
        k[5].metric("BESS MW / MWh", f"{bess_mw:,.0f} / {bess_mw * bess_h:,.0f}" if bess_on else "—")
        st.caption("Layout reflects the options when you clicked **Run analysis**; re-run after changing design, "
                   "site or storage inputs. Finance inputs update live.")

        lc = res["location"]
        m2 = folium.Map(location=[lc["lat"], lc["lon"]], zoom_start=15, tiles=None, control_scale=True)
        esri_layers(m2)
        folium.Polygon(lonlat_to_latlon(ss.polygon), color="#ffcc00", weight=3, fill=False,
                       tooltip="Site boundary").add_to(m2)
        if terr.ok and terr.raster:
            folium.raster_layers.ImageOverlay(rgba_to_data_url(terr.raster["image"]),
                                              bounds=terr.raster["bounds"], name="Slope",
                                              opacity=0.6, show=False).add_to(m2)
        e = res.get("env") or {}
        for key, color, label in (("wetlands", "#00b8d4", "Wetlands / water"), ("flood", "#7c4dff", "Flood zone (SFHA)")):
            g = e.get(key)
            if g is not None and not g.is_empty:
                folium.GeoJson(site.geojson(g), name=label,
                               style_function=lambda f, c=color: {"color": c, "weight": 1, "fillOpacity": 0.45}).add_to(m2)
        if lay.excluded_ll is not None:
            folium.GeoJson(site.geojson(lay.excluded_ll), name="All exclusions",
                           style_function=lambda f: {"color": "#ff3b30", "weight": 1, "fillOpacity": 0.2}).add_to(m2)
        if lay.eng:
            _eng_layers(m2, lay.eng)
        else:
            rows_fg = folium.FeatureGroup(name=f"PV rows ({s['num_rows']})")
            if lay.rows_ll:
                folium.GeoJson({"type": "MultiLineString", "coordinates": lay.rows_ll},
                               style_function=lambda f: {"color": "#2b6cff", "weight": 2, "opacity": 0.9}).add_to(rows_fg)
            rows_fg.add_to(m2)
        if lay.bess_ll is not None and not lay.eng:
            folium.GeoJson(site.geojson(lay.bess_ll), name="BESS + substation pad",
                           style_function=lambda f: {"color": "#00c853", "weight": 2, "fillOpacity": 0.6},
                           tooltip=f"BESS + project substation ({s['bess_pad_acres']:.1f} ac)").add_to(m2)
        poi = selected_poi(res)
        if poi and lay.bess_center:
            folium.Marker([poi["lat"], poi["lon"]], tooltip=f"POI: {poi['name']}",
                          icon=folium.Icon(color="red", icon="bolt", prefix="fa")).add_to(m2)
            if not (lay.eng and lay.eng.get("gentie")):
                folium.PolyLine([[lay.bess_center[1], lay.bess_center[0]], [poi["lat"], poi["lon"]]],
                                color="#ff9500", dash_array="8", weight=3,
                                tooltip=f"Gen-tie ~{poi['route_mi']:.1f} mi routed").add_to(m2)
        folium.LayerControl(collapsed=False).add_to(m2)
        st_folium(m2, height=540, use_container_width=True, key="layoutmap", returned_objects=[])

        c1, c2 = st.columns(2)
        with c1:
            st.markdown("**Layout details**")
            env_ac = s.get("excluded_env_acres", {})
            st.dataframe(pd.DataFrame({
                "Item": ["Technology", "GCR", "Row pitch (m)", "Collector width (m)", "Tilt (deg)", "Rows",
                         "Total row length (km)", "Modules", "Module (W)", "DC/AC", "Setback area (ac)",
                         "Steep/north excluded (ac)", "Wetlands excluded (ac)", "Flood zone excluded (ac)",
                         "Array footprint (ac)", "BESS + substation pad (ac)"],
                "Value": [s["technology"], f"{s['gcr']:.2f}", f"{s['row_pitch_m']:.1f}",
                          f"{s['collector_width_m']:.2f}", f"{s['tilt_deg']:.0f}", f"{s['num_rows']:,}",
                          f"{s['row_length_km']:.1f}", f"{s['modules']:,}", f"{s['module_w']}",
                          f"{s['dc_ac_ratio']:.2f}", f"{s['setback_acres']:.1f}", f"{s['excluded_steep_acres']:.1f}",
                          f"{env_ac.get('wetlands', 0):.1f}", f"{env_ac.get('flood', 0):.1f}",
                          f"{s['array_acres']:.1f}", f"{s['bess_pad_acres']:.1f}"]}),
                hide_index=True, width="stretch")
            st.caption("Environmental screens run: " + (", ".join(e.get("ran", [])) or "none"))
            qt = s.get("quantities") or {}
            if qt:
                st.markdown("**Engineering quantities** (screening-grade)")
                st.dataframe(pd.DataFrame(_quantity_rows(qt)), hide_index=True, width="stretch")
                st.caption("Whole trackers / tables placed inside the buildable blocks after internal roads; "
                           "power blocks grouped around inverter skids; cable lengths are Manhattan estimates. "
                           "Not a substitute for civil or electrical design.")
        with c2:
            st.markdown("**Terrain**")
            if terr.ok:
                st.caption(terr.message + " · AWS Terrain Tiles (USGS 3DEP/NED in the US; SRTM etc. elsewhere)")
                t1, t2, t3 = st.columns(3)
                t1.metric("Mean slope", f"{terr.mean_slope_pct:.1f}%")
                t2.metric("P95 slope", f"{terr.p95_slope_pct:.1f}%")
                t3.metric("Elevation", f"{terr.elev_min_m:.0f}–{terr.elev_max_m:.0f} m")
                hdf = pd.DataFrame({"Slope": list(terr.slope_hist), "% of site": list(terr.slope_hist.values())})
                st.altair_chart(alt.Chart(hdf).mark_bar().encode(
                    x=alt.X("Slope", sort=None), y="% of site",
                    tooltip=["Slope", alt.Tooltip("% of site", format=".1f")]).properties(height=200), width="stretch")
            else:
                st.warning(terr.message)

# ------------------------------------------------------------------ 3D tab
with tabs[1]:
    if not res:
        st.info("Run the analysis first.")
    else:
        from core import view3d
        c1, c2, c3 = st.columns([1, 1, 2])
        exag = c1.slider("Vertical exaggeration", 1.0, 5.0, 1.0, 0.5)
        ground = c2.radio("Ground", ["Satellite terrain (online)", "Elevation mesh (offline)", "None"],
                          help="Satellite terrain streams AWS elevation + Esri imagery tiles. If it shows blank, "
                               "use the offline elevation mesh.")
        show_ter = ground != "None"
        c3.caption("Drag to pan, right-drag / Ctrl-drag to rotate and tilt, scroll to zoom. Panels, BESS "
                   "containers and the gen-tie are drawn to scale on the elevation model.")
        with st.spinner("Building 3D scene…"):
            deck = view3d.build_deck(project, res["layout"], res["terrain"], res["proj"],
                                     tracker_angle_deg=opts.get("tracker_angle", 25), exaggeration=exag,
                                     show_terrain=show_ter, ground="mesh" if ground.startswith("Elevation") else "satellite")
        st.pydeck_chart(deck, height=650, width="stretch")

# ------------------------------------------------------------------ Production tab
with tabs[2]:
    if not res:
        st.info("Run the analysis first.")
    else:
        p = res["production"]
        st.caption(("⚠️ " if p["is_estimate"] else "✅ ") + "Source: " + p["source"])
        k = st.columns(5)
        k[0].metric("P50 (yr 1)", f"{p['p50_mwh']:,.0f} MWh")
        k[1].metric("P75", f"{p['p75_mwh']:,.0f} MWh")
        k[2].metric("P90", f"{p['p90_mwh']:,.0f} MWh")
        k[3].metric("P99", f"{p['p99_mwh']:,.0f} MWh")
        k[4].metric("Net CF (AC)", f"{p['capacity_factor_ac_pct']:.1f}%")
        c1, c2 = st.columns([2, 1])
        with c1:
            months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
            mdf = pd.DataFrame({"Month": months, "P50 MWh": p["monthly_mwh"]})
            st.altair_chart(alt.Chart(mdf).mark_bar(color="#f5a623").encode(
                x=alt.X("Month", sort=None), y=alt.Y("P50 MWh", title="MWh"),
                tooltip=["Month", alt.Tooltip("P50 MWh", format=",.0f")]).properties(height=300), width="stretch")
        with c2:
            st.markdown("**Exceedance table**")
            st.dataframe(pd.DataFrame({
                "Case": ["P50", "P75", "P90", "P95", "P99", "P90 (10-yr avg)", "P99 (10-yr avg)"],
                "MWh": [p["p50_mwh"], p["p75_mwh"], p["p90_mwh"], p["p95_mwh"], p["p99_mwh"],
                        p["p90_10yr_mwh"], p["p99_10yr_mwh"]]}).style.format({"MWh": "{:,.0f}"}),
                hide_index=True, width="stretch")
            st.caption(f"Specific yield {p['specific_yield_kwh_kwp']:,.0f} kWh/kWp · σ total "
                       f"{p['sigma_total_pct']:.2f}% = √(IAV {p['sigma_iav_pct']:.1f}%² + model "
                       f"{p['sigma_model_pct']:.1f}%²). Pxx = P50·(1 − z·σ).")

# ------------------------------------------------------------------ Interconnection tab
with tabs[3]:
    if not res:
        st.info("Run the analysis first.")
    else:
        g, t = res["grid"], res.get("poi_table")
        if t is not None and not t.empty:
            labels = [f"{r['name']} · {('%.0f kV' % r['voltage_kv']) if r['voltage_kv'] == r['voltage_kv'] and r['voltage_kv'] else 'kV n/a'}"
                      f" · {r['route_mi']:.1f} mi · {fmt_m(r['total_cost'])}" for _, r in t.iterrows()]
            st.selectbox("Point of interconnection (ranked by estimated cost)", range(len(labels)),
                         format_func=lambda i, _l=labels: _l[i], key="poi_idx")
            poi = selected_poi(res)
            k = st.columns(5)
            k[0].metric("Routed gen-tie", f"{poi['route_mi']:.1f} mi")
            k[1].metric("Gen-tie cost", fmt_m(poi["gen_tie_cost"]))
            k[2].metric("POI / switchyard", fmt_m(poi["poi_cost"]))
            k[3].metric("Upgrade-risk adder", fmt_m(poi["upgrade_risk_cost"]))
            k[4].metric("Queue at this POI", f"{poi['queue_active_mw']:,.0f} MW active",
                        f"{poi['queue_requests']} requests", delta_color="off")
            if poi["fits"] == "over":
                st.warning(f"Project ({project['design']['mwac']:.0f} MWac) exceeds the typical "
                           f"~{poi['rule_of_thumb_max_mw']:.0f} MW for {poi['voltage_kv']:.0f} kV; expect network "
                           "upgrades or pick a higher-voltage POI.")
            st.caption("The selected POI drives the finance model (when *Use estimated gen-tie / POI costs* is on). "
                       "The BESS pad was placed toward the top-ranked POI at analysis time. Source: "
                       f"{g.get('source', '')}. Costs are voltage-class rules of thumb, not a study.")
            show = t.drop(columns=["geometry", "lat", "lon"], errors="ignore").copy()
            for c in ("gen_tie_cost", "poi_cost", "upgrade_risk_cost", "total_cost"):
                show[c] = show[c] / 1e6
            st.dataframe(show.rename(columns={"gen_tie_cost": "gen-tie $M", "poi_cost": "POI $M",
                                              "upgrade_risk_cost": "upgrade risk $M", "total_cost": "total $M"}),
                         hide_index=True, width="stretch",
                         column_config={c: st.column_config.NumberColumn(format="%.2f") for c in
                                        ["distance_mi", "route_mi", "gen-tie $M", "POI $M", "upgrade risk $M", "total $M"]})
        else:
            st.warning("No POI candidates. Use Advanced → Interconnection → Override POI.")
        st.markdown("**Interconnection queue context** (Wolsen21/QueueDashboard snapshots)")
        st.caption(res["queue_msg"])
        qdf = res["queue"]
        if isinstance(qdf, pd.DataFrame) and not qdf.empty:
            pois = (qdf.assign(MW=pd.to_numeric(qdf["Capacity (MW)"], errors="coerce"))
                    .groupby("Interconnection Location", dropna=True)
                    .agg(requests=("MW", "size"), MW=("MW", "sum")).sort_values("MW", ascending=False).head(15))
            st.markdown("Most-requested POIs in this county")
            st.dataframe(pois, width="stretch")
            with st.expander(f"All {len(qdf)} queue entries"):
                st.dataframe(qdf, hide_index=True, width="stretch")

# ------------------------------------------------------------------ Finance tab
with tabs[4]:
    if not res:
        st.info("Run the analysis first.")
    elif fin is None:
        st.error(f"Finance module error: {fin_err}")
    else:
        sm = fin["summary"]
        ec = res.get("ec")
        st.caption(f"Energy case **{case}** · PV revenue **{fin_in['revenue_mode']}** · "
                   f"Incentives **{fin_in.get('incentive_regime')}**"
                   + (f" · **{fin_in.get('pv_credit_type')}** via **{fin_in.get('tax_structure')}**"
                      if fin_in.get("incentive_regime") == "US IRA" else "")
                   + (f" · Energy community lookup: **{ec.get('status')}**" if ec else ""))
        k = st.columns(6)
        k[0].metric("Total capex", fmt_m(sm.get("total_capex")))
        _bl = sm.get("bl_amount") or 0
        k[1].metric("OpCo debt" + (" + back-lev." if _bl else ""),
                    fmt_m((sm.get("term_debt") or 0) + _bl),
                    f"{sm.get('total_debt_gearing_pct', sm.get('gearing_pct', 0)) or 0:.0f}% gearing", delta_color="off")
        te = sm.get("te_investment") or 0
        if te:
            k[2].metric("Tax equity", fmt_m(te), f"TE IRR {fmt_pct(sm.get('te_irr'))}", delta_color="off")
        else:
            k[2].metric("Credit transfer (COD)", fmt_m(sm.get("itc_proceeds")))
        k[3].metric("Sponsor equity", fmt_m(sm.get("sponsor_equity")))
        k[4].metric("Sponsor equity IRR", fmt_pct(sm.get("sponsor_equity_irr", sm.get("equity_irr"))))
        _md = sm.get("min_dscr")
        if isinstance(_md, (int, float)) and _md == _md:
            k[5].metric("Min DSCR (OpCo)", f"{_md:.2f}x")
        elif isinstance(sm.get("bl_min_dscr"), (int, float)):
            k[5].metric("Min DSCR (HoldCo)", f"{sm['bl_min_dscr']:.2f}x")
        else:
            k[5].metric("Min DSCR", "—")
        k = st.columns(6)
        k[0].metric("Project IRR (after-tax)", fmt_pct(sm.get("project_irr_after_tax")))
        k[1].metric("Project IRR (pre-tax)", fmt_pct(sm.get("project_irr_pre_tax")))
        k[2].metric("LCOE ($/MWh)", f"${sm.get('lcoe_mwh', 0):,.1f}")
        k[3].metric("Yr-1 revenue", fmt_m(sm.get("year1_revenue")))
        k[4].metric("Yr-1 EBITDA", fmt_m(sm.get("year1_ebitda")))
        k[5].metric("ITC / PTC (nominal)", fmt_m((sm.get("itc_amount") or 0) + (sm.get("ptc_total_nominal") or 0)))
        for w in sm.get("warnings") or []:
            st.warning("⚠️ " + str(w))
        cs = sm.get("capital_structure") or {}
        if cs:
            st.markdown("#### Capital structure & debt metrics")
            c1, c2, c3 = st.columns(3)
            with c1:
                st.dataframe(pd.DataFrame([{"Source": k, "$M": (v.get("amount") or 0) / 1e6, "%": (v.get("pct") or 0)}
                                           for k, v in cs.items() if (v.get("amount") or 0)])
                             .style.format({"$M": "{:,.1f}", "%": "{:.1f}%"}), hide_index=True, width="stretch")
            with c2:
                def _x(v):
                    return f"{v:.2f}x" if isinstance(v, (int, float)) and v == v else "—"
                st.dataframe(pd.DataFrame({"Metric": ["Min / avg DSCR (P50)", "Min DSCR P90 / P99", "LLCR / PLCR",
                                                      "HoldCo min DSCR", "Lock-up years", "DSRA / O&M reserve"],
                                           "Value": [f"{_x(sm.get('min_dscr_p50'))} / {_x(sm.get('avg_dscr_p50'))}",
                                                     f"{_x(sm.get('min_dscr_p90'))} / {_x(sm.get('min_dscr_p99'))}",
                                                     f"{_x(sm.get('llcr'))} / {_x(sm.get('plcr'))}",
                                                     _x(sm.get("bl_min_dscr")) if sm.get("bl_amount") else "—",
                                                     str(sm.get("lockup_years", 0)),
                                                     f"{fmt_m(sm.get('dsra_amount'))} / {fmt_m(sm.get('om_reserve_amount'))}"]}),
                             hide_index=True, width="stretch")
            with c3:
                st.dataframe(pd.DataFrame({"Valuation": ["Contracted CF NPV", "Merchant CF NPV", "Project value",
                                                         "Implied blended rate", "Back-leverage IRR uplift"],
                                           "Value": [fmt_m(sm.get("npv_contracted")), fmt_m(sm.get("npv_merchant")),
                                                     fmt_m(sm.get("project_value")), fmt_pct(sm.get("blended_discount_rate")),
                                                     fmt_pct(sm.get("bl_irr_effect")) if sm.get("bl_amount") else "—"]}),
                             hide_index=True, width="stretch")
            with st.expander("Sponsor IRR sensitivity (PPA price × capex)"):
                try:
                    from core import finance as _f
                    stbl = _f.sensitivity_table(project, case)
                    grid = pd.DataFrame(
                        [[f"{v * 100:.1f}%" if isinstance(v, (int, float)) and v == v else "n/a" for v in row]
                         for row in stbl["irr"]],
                        index=[f"PPA {p:+.0%}" for p in stbl["ppa_steps"]],
                        columns=[f"Capex {c_:+.0%}" for c_ in stbl["capex_steps"]])
                    st.dataframe(grid, width="stretch")
                except Exception as exc:  # noqa: BLE001
                    st.caption(f"Sensitivity unavailable: {exc}")
        an = fin["annual"]
        c1, c2 = st.columns([2, 1])
        with c1:
            names = {"total_revenue": "Revenue", "cfads": "CFADS", "debt_service": "Debt service",
                     "equity_cf": "Sponsor equity CF"}
            cols = [c for c in names if c in an.columns]
            long = an[["year"] + cols].rename(columns=names).melt("year", var_name="Series", value_name="$M")
            long["$M"] = long["$M"] / 1e6
            st.altair_chart(alt.Chart(long).mark_line().encode(
                x=alt.X("year:O", title="Operating year", axis=alt.Axis(labelAngle=0, values=list(an["year"])[::5])),
                y=alt.Y("$M:Q", title="$ millions"), color=alt.Color("Series:N", legend=alt.Legend(orient="bottom")),
                tooltip=["year", "Series", alt.Tooltip("$M:Q", format=",.2f")]).properties(height=320), width="stretch")
        with c2:
            cb = sm.get("capex_breakdown") or {}
            labels = {"pv_epc": "PV EPC", "tracker_adder": "Tracker adder", "bess": "BESS",
                      "interconnection_fixed": "POI / upgrades", "gen_tie": "Gen-tie",
                      "hard_costs": "Hard costs (subtotal)", "development": "Development",
                      "contingency": "Contingency", "land_purchase": "Land purchase", "total_capex": "Total capex"}
            st.markdown("**Capex breakdown**")
            st.dataframe(pd.DataFrame({"Item": [labels.get(k, k) for k in cb], "$M": [v / 1e6 for v in cb.values()]})
                         .style.format({"$M": "{:,.2f}"}), hide_index=True, width="stretch")
            bu = sm.get("pv_build_up") or {}
            if bu:
                w = (res["layout"].stats["mwdc"] or 1) * 1e6
                st.markdown(f"**PV EPC built from layout quantities** · ${sum(bu.values()) / w:.3f}/Wdc")
                st.dataframe(pd.DataFrame({"Item": list(bu), "$M": [v / 1e6 for v in bu.values()],
                                           "$/Wdc": [v / w for v in bu.values()]})
                             .style.format({"$M": "{:,.2f}", "$/Wdc": "{:.3f}"}), hide_index=True, width="stretch")
            else:
                st.caption("PV EPC priced at $/Wdc all-in (no layout quantities, or the method is set to $/Wdc).")

        # ---- merchant history -> curve
        st.markdown("### Merchant price history")
        mk = res.get("market") or {}
        if merchant is None:
            st.caption("Merchant price module not installed.")
        elif not mk.get("iso"):
            st.caption("No ISO/hub mapping for this location (non-US or unmapped). Use the merchant curve "
                       "input under Advanced → Revenue detail.")
        else:
            try:
                hist = merchant.history(mk["iso"], mk["hub"], include_forecast=True)
                c1, c2 = st.columns([2, 1])
                with c1:
                    hl = hist.melt("year", value_vars=[c for c in ["avg_lmp", "solar_capture_price"] if c in hist.columns],
                                   var_name="Series", value_name="$/MWh").dropna()
                    st.altair_chart(alt.Chart(hl).mark_line(point=True).encode(
                        x=alt.X("year:O", axis=alt.Axis(labelAngle=0)), y="$/MWh:Q", color="Series:N",
                        tooltip=["year", "Series", alt.Tooltip("$/MWh:Q", format=",.1f")]).properties(
                        height=260, title=f"{mk['iso']} · {mk['hub']}"), width="stretch")
                with c2:
                    lookback = st.slider("Average of last N years", 1, 8, 3, key="mk_lb")
                    esc = st.number_input("Curve escalator (%/yr)", 0.0, 10.0, 2.0, 0.25, key="mk_esc")
                    cr_def, cr_note = merchant.default_capture_ratio(mk["iso"])
                    cr = st.slider("Solar capture ratio (× hub average)", 0.2, 1.2, float(round(cr_def, 2)), 0.01,
                                   key=f"mk_cr_{mk['iso']}", help=cr_note)
                    curve = merchant.build_curve(mk["iso"], mk["hub"], int(fin_in["cod_year"]),
                                                 int(fin_in["project_life_yrs"]), lookback=lookback,
                                                 escalator_pct=esc, capture_ratio=cr)

                    def _apply(c=curve):
                        ss["curve"] = ", ".join(f"{x:.2f}" for x in c)
                    st.button("Use as merchant curve", on_click=_apply, width="stretch",
                              help="Fills Advanced → Revenue detail → merchant curve override.")
                    st.caption(f"Year-1 merchant capture ≈ ${curve[0]:,.1f}/MWh. Sources: "
                               + "; ".join(sorted(set(hist.get("source", pd.Series(dtype=str)).dropna().astype(str))))[:300])
                with st.expander("Pull more history with gridstatus (runs on your machine)"):
                    st.caption("Bundled history is thin (EIA STEO 2025 actuals + 2026-27 forecast). If `gridstatus` "
                               "is installed (`pip install gridstatus`), this fetches hourly day-ahead LMPs for the "
                               "hub, computes annual averages and battery top-4/bottom-4 spreads, and saves them into "
                               "data/merchant/. Large downloads; a few years at a time is best.")
                    yrs = st.slider("Years", 2015, 2026, (2021, 2025), key="gs_years")
                    if st.button("Fetch with gridstatus", key="gs_fetch"):
                        try:
                            with st.spinner("Downloading LMPs…"):
                                rows = merchant.fetch_gridstatus_annual(mk["iso"], mk["hub"], list(range(yrs[0], yrs[1] + 1)))
                                merchant.save_history(rows)
                            st.success(f"Saved {len(rows)} rows. Re-open this tab to see them.")
                        except Exception as exc:  # noqa: BLE001
                            st.error(f"gridstatus fetch failed: {exc}")
            except Exception as exc:  # noqa: BLE001
                st.caption(f"Merchant history unavailable: {exc}")

        with st.expander("Annual cash flows"):
            st.dataframe(an.style.format(precision=0, thousands=","), width="stretch")

# ------------------------------------------------------------------ Exports tab
with tabs[5]:
    if not res:
        st.info("Run the analysis first.")
    else:
        slug = "".join(ch if ch.isalnum() else "_" for ch in project_name).strip("_") or "project"
        st.markdown("#### Model structure (applied to the exports)")
        cc = st.columns(4)
        cc[0].metric("Incentives", fin_in.get("incentive_regime", "US IRA"))
        cc[1].metric("PV credit", fin_in.get("pv_credit_type", "ITC") if fin_in.get("incentive_regime") == "US IRA" else "—")
        cc[2].metric("Monetization", (fin_in.get("tax_structure") or "").replace("partnership ", "")
                     if fin_in.get("incentive_regime") == "US IRA" else "—")
        cc[3].metric("Energy case", case)
        st.caption("Change these under **Basic options → Tax credits & structure** before generating. "
                   "Every choice is also a live input in the workbook.")
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            st.markdown("**Excel finance model**")
            st.caption("Live formulas; blue cells are inputs.")
            if st.button("Generate Excel", width="stretch", type="primary"):
                try:
                    gen_excel(project)
                except Exception as exc:  # noqa: BLE001
                    st.error(f"Excel build failed: {exc}")
            if ss.get("xlsx") and os.path.exists(ss.xlsx):
                st.download_button("⬇️ Download .xlsx", open(ss.xlsx, "rb").read(),
                                   file_name=os.path.basename(ss.xlsx), width="stretch")
        with c2:
            st.markdown("**CIM deck (PowerPoint)**")
            st.caption("Landscape 16:9 deck with editable charts. PDF of the old one-pager is below.")
            if st.button("Generate CIM deck", width="stretch"):
                try:
                    gen_deck(project, fin, res)
                except Exception as exc:  # noqa: BLE001
                    st.error(f"CIM deck build failed: {exc}")
            if ss.get("pptx") and os.path.exists(ss.pptx):
                st.download_button("⬇️ Download .pptx", open(ss.pptx, "rb").read(),
                                   file_name=os.path.basename(ss.pptx), width="stretch")
            with st.expander("Portrait PDF version"):
                if st.button("Generate CIM PDF", width="stretch"):
                    try:
                        from core import cim
                        png = cim.render_site_png(project, os.path.join(OUT_DIR, f"{slug}_site.png"),
                                                  rows_lonlat=res["layout"].rows_ll)
                        path = os.path.join(OUT_DIR, f"{slug}_CIM.pdf")
                        cim.build_cim_pdf(project, fin, path, site_png=png)
                        ss.pdf = path
                    except Exception as exc:  # noqa: BLE001
                        st.error(f"CIM build failed: {exc}")
                if ss.get("pdf") and os.path.exists(ss.pdf):
                    st.download_button("⬇️ Download PDF", open(ss.pdf, "rb").read(),
                                       file_name=os.path.basename(ss.pdf), width="stretch")
        with c3:
            st.markdown("**CIM (Word)**")
            st.caption("Editable version of the same content.")
            if st.button("Generate CIM Word", width="stretch"):
                try:
                    from core import cim
                    png = cim.render_site_png(project, os.path.join(OUT_DIR, f"{slug}_site.png"),
                                              rows_lonlat=res["layout"].rows_ll)
                    path = os.path.join(OUT_DIR, f"{slug}_CIM.docx")
                    cim.build_cim_docx(project, fin, path, site_png=png)
                    ss.docx = path
                except Exception as exc:  # noqa: BLE001
                    st.error(f"Word build failed: {exc}")
            if ss.get("docx") and os.path.exists(ss.docx):
                st.download_button("⬇️ Download .docx", open(ss.docx, "rb").read(),
                                   file_name=os.path.basename(ss.docx), width="stretch")
        with c4:
            st.markdown("**Project data**")
            st.caption("Site, layout and inputs (JSON / GeoJSON).")
            st.download_button("⬇️ Project JSON", json.dumps(project, default=str, indent=1),
                               file_name=f"{slug}.json", width="stretch")
            gj = {"type": "FeatureCollection", "features": [
                {"type": "Feature", "properties": {"layer": "site"},
                 "geometry": {"type": "Polygon", "coordinates": [ss.polygon]}},
                {"type": "Feature", "properties": {"layer": "pv_rows"},
                 "geometry": {"type": "MultiLineString", "coordinates": res["layout"].rows_ll}}]}
            if res["layout"].bess_ll is not None:
                gj["features"].append({"type": "Feature", "properties": {"layer": "bess_pad"},
                                       "geometry": site.geojson(res["layout"].bess_ll)})
            gj["features"] += _eng_geojson(res["layout"].eng)
            st.download_button("⬇️ Layout GeoJSON", json.dumps(gj), file_name=f"{slug}_layout.geojson",
                               width="stretch")
        st.divider()
        st.markdown("**Assumptions** ⚠️")
        for a in project["assumptions"]:
            st.markdown(f"- {a}")
