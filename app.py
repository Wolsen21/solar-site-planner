"""Solar + Storage Site Planner — Streamlit app.

Run:  streamlit run app.py
"""
from __future__ import annotations

import base64
import copy
import io
import json
import os
import tempfile
from datetime import datetime

import folium
import numpy as np
import pandas as pd
import streamlit as st
from folium.plugins import Draw, Fullscreen, Geocoder, MeasureControl
from PIL import Image
from streamlit_folium import st_folium

from core import interconnect as ic
from core import resource, site
from core.schema import ASSUMPTION_NOTES, DEFAULT_FINANCE, TECHNOLOGIES

st.set_page_config(page_title="Solar Site Planner", page_icon="☀️", layout="wide")

OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "outputs")
os.makedirs(OUT_DIR, exist_ok=True)

DEMO_POLY = [[-119.812, 36.293], [-119.789, 36.292], [-119.786, 36.304],
             [-119.798, 36.309], [-119.813, 36.305], [-119.812, 36.293]]

ss = st.session_state
ss.setdefault("center", [36.30, -119.80])
ss.setdefault("zoom", 14)
ss.setdefault("polygon", None)          # list of [lon, lat]
ss.setdefault("marker", None)           # user-placed BESS location [lon, lat]
ss.setdefault("result", None)
ss.setdefault("place", "")
ss.setdefault("map_key", 0)


# ====================================================================================== sidebar
def num(label, key, default, step=None, fmt=None, help=None, minv=None, maxv=None):
    return st.number_input(label, value=default, step=step, format=fmt, help=help,
                           key=key, min_value=minv, max_value=maxv)


with st.sidebar:
    st.title("☀️ Site Planner")
    project_name = st.text_input("Project name", "Project Sunrise")

    st.subheader("1 · Location")
    q = st.text_input("Address, place, or 'lat, lon'", placeholder="e.g. Hanford, CA  or  36.30, -119.80")
    c1, c2 = st.columns(2)
    if c1.button("Search", width="stretch") and q:
        try:
            g = ic.geocode(q)
            if g:
                ss.center, ss.zoom, ss.place = [g["lat"], g["lon"]], 15, g["display_name"]
            else:
                st.warning("Not found. Try 'lat, lon'.")
        except Exception as exc:  # noqa: BLE001
            st.error(f"Geocoder unavailable ({exc}). Enter coordinates as 'lat, lon'.")
    if c2.button("Load demo site", width="stretch"):
        ss.polygon, ss.center, ss.zoom, ss.result = DEMO_POLY, [36.30, -119.80], 15, None
        ss.map_key += 1
        ss.place = "Demo: Kings County, CA"

    st.subheader("2 · Layout")
    tech = st.radio("Technology", TECHNOLOGIES, index=1, horizontal=True)
    is_tracker = tech.startswith("Single")
    gcr = st.slider("Ground coverage ratio (GCR)", 0.20, 0.60, 0.35 if is_tracker else 0.45, 0.01,
                    help="Collector width / row pitch. Trackers typically 0.30-0.40; fixed 0.40-0.55.")
    tilt = st.slider("Fixed tilt angle (deg)", 5, 40, 25, disabled=is_tracker)
    dc_ac = st.slider("DC/AC ratio", 1.00, 1.60, 1.30, 0.01)
    module_w = st.number_input("Module rating (W)", 300, 800, 600, 5)
    target_mwac = st.number_input("Target MWac (0 = fill site)", 0.0, 2000.0, 0.0, 5.0)
    with st.expander("Site screening"):
        slope_limit = st.slider("Max slope (%)", 2.0, 25.0, 10.0 if is_tracker else 15.0, 0.5,
                                help="Typical: trackers ≤ 8-15% N-S, fixed tilt ≤ 15-20%.")
        north_limit = st.slider("Max north-facing slope (%)", 1.0, 25.0, 5.0, 0.5,
                                help="North-facing ground loses yield and needs wider pitch.")
        setback = st.number_input("Perimeter setback (m)", 0.0, 300.0, 30.0, 5.0)
        packing = st.slider("Packing factor (roads, pads, gaps)", 0.60, 1.00, 0.88, 0.01)

    st.subheader("3 · Storage")
    bess_on = st.checkbox("Include battery storage (BESS)", True)
    bess_mw = st.number_input("BESS power (MW)", 0.0, 2000.0, 50.0, 5.0, disabled=not bess_on)
    bess_h = st.number_input("Duration (hours)", 1.0, 12.0, 4.0, 0.5, disabled=not bess_on)
    st.caption("Draw a **marker** on the map to fix the BESS/substation pad location; "
               "otherwise it is placed nearest the interconnection.")

    st.subheader("4 · Production")
    nrel_key = st.text_input("NREL API key (optional)", type="password",
                             value=os.environ.get("NREL_API_KEY", ""),
                             help="Free at developer.nrel.gov/signup. Blank = DEMO_KEY "
                                  "(rate-limited), then offline fallback.")
    use_api = st.checkbox("Use NREL PVWatts (online)", True)
    losses = st.slider("PVWatts system losses (%)", 5.0, 25.0, 14.0, 0.5)
    avail = st.slider("Availability (%)", 90.0, 100.0, 99.0, 0.1)
    sig_iav = st.slider("Interannual variability σ (%)", 2.0, 10.0, 5.0, 0.1,
                        help="Year-to-year GHI variability. NSRDB typically 3-6% in the US.")
    sig_mod = st.slider("Model / data uncertainty σ (%)", 0.0, 10.0, 3.0, 0.1)

    st.subheader("5 · Interconnection")
    radius = st.slider("Search radius (km)", 5, 80, 25)
    min_kv = st.selectbox("Minimum voltage (kV)", [34.5, 69, 115, 138, 230, 345], index=1)
    manual_poi = st.text_input("Override POI ('lat, lon', optional)")

    st.subheader("6 · Finance")
    fin_in = copy.deepcopy(DEFAULT_FINANCE)
    with st.expander("Revenue: PPA / merchant"):
        fin_in["revenue_mode"] = st.selectbox("PV revenue", ["PPA then merchant", "Merchant only"])
        fin_in["ppa_price_mwh"] = num("PPA price ($/MWh)", "ppa", 55.0, 1.0)
        fin_in["ppa_escalator_pct"] = num("PPA escalator (%/yr)", "ppaesc", 2.0, 0.25)
        fin_in["ppa_term_yrs"] = int(num("PPA term (yrs)", "ppaterm", 20, 1))
        fin_in["merchant_price_mwh"] = num("Merchant capture price yr 1 ($/MWh)", "mp", 42.0, 1.0)
        fin_in["merchant_escalator_pct"] = num("Merchant escalator (%/yr)", "mpesc", 2.0, 0.25)
        curve = st.text_input("Merchant curve override ($/MWh by op. year, comma-sep, optional)")
        if curve.strip():
            try:
                fin_in["merchant_curve"] = [float(x) for x in curve.split(",") if x.strip()]
            except ValueError:
                st.warning("Could not parse merchant curve; ignoring.")
        fin_in["rec_price_mwh"] = num("REC value ($/MWh)", "rec", 3.0, 0.5)
    with st.expander("Revenue: battery"):
        fin_in["bess_revenue_mode"] = st.selectbox("BESS revenue", ["Tolling / capacity", "Merchant arbitrage"])
        fin_in["bess_toll_per_kw_month"] = num("Toll / RA ($/kW-month)", "toll", 9.0, 0.5)
        fin_in["bess_toll_term_yrs"] = int(num("Toll term (yrs)", "tollterm", 15, 1))
        fin_in["bess_merchant_spread_mwh"] = num("Arbitrage spread ($/MWh)", "spread", 45.0, 1.0)
        fin_in["bess_cycles_per_yr"] = int(num("Cycles / yr", "cyc", 330, 10))
        fin_in["bess_rte_pct"] = num("Round-trip efficiency (%)", "rte", 86.0, 0.5)
    with st.expander("Capex"):
        fin_in["pv_capex_per_wdc"] = num("PV EPC ($/Wdc)", "pvcap", 1.05, 0.01, "%.2f")
        fin_in["tracker_adder_per_wdc"] = num("Tracker adder ($/Wdc)", "trk", 0.08, 0.01, "%.2f")
        fin_in["bess_capex_per_kwh"] = num("BESS installed ($/kWh)", "bcap", 280.0, 5.0)
        fin_in["interconnection_fixed"] = num("Interconnection / network upgrades ($)", "icx", 3_000_000.0, 250_000.0, "%.0f")
        fin_in["gen_tie_per_mile"] = num("Gen-tie ($/mile)", "gt", 1_500_000.0, 100_000.0, "%.0f")
        fin_in["dev_cost_pct"] = num("Development costs (% of hard)", "dev", 4.0, 0.5)
        fin_in["contingency_pct"] = num("Contingency (% of hard)", "cont", 5.0, 0.5)
    with st.expander("Opex"):
        fin_in["pv_opex_per_kwdc_yr"] = num("PV O&M ($/kWdc-yr)", "pvom", 16.0, 0.5)
        fin_in["bess_opex_per_kwh_yr"] = num("BESS O&M ($/kWh-yr)", "bom", 7.0, 0.5)
        fin_in["bess_augmentation_per_kwh_yr"] = num("BESS augmentation reserve ($/kWh-yr)", "aug", 3.0, 0.5)
        fin_in["land_lease_per_acre_yr"] = num("Land lease ($/acre-yr)", "lease", 900.0, 50.0)
        fin_in["property_tax_pct_capex"] = num("Property tax (% capex/yr)", "ptax", 0.5, 0.05)
        fin_in["opex_escalator_pct"] = num("Opex escalator (%/yr)", "opesc", 2.5, 0.25)
        fin_in["degradation_pct"] = num("PV degradation (%/yr)", "deg", 0.5, 0.05)
    with st.expander("ITC & tax"):
        fin_in["itc_pct"] = num("ITC base rate (%)", "itc", 30.0, 1.0)
        fin_in["itc_energy_community"] = st.checkbox("Energy community adder (+10%)")
        fin_in["itc_domestic_content"] = st.checkbox("Domestic content adder (+10%)")
        fin_in["itc_eligible_pct"] = num("ITC-eligible share of capex (%)", "elig", 95.0, 1.0)
        fin_in["itc_transfer_price"] = num("Transfer price ($ per $1 credit)", "tp", 0.92, 0.01, "%.2f")
        fin_in["tax_rate_pct"] = num("Tax rate (%)", "tax", 25.0, 0.5)
    with st.expander("Debt"):
        fin_in["construction_months"] = int(num("Construction period (months)", "cm", 12, 1))
        fin_in["construction_loan_pct"] = num("Construction loan (% of costs)", "clp", 80.0, 1.0)
        fin_in["construction_loan_rate_pct"] = num("Construction loan rate (%)", "clr", 7.5, 0.25)
        fin_in["debt_rate_pct"] = num("Term debt rate (%)", "dr", 6.25, 0.25)
        fin_in["debt_tenor_yrs"] = int(num("Term debt tenor (yrs)", "ten", 18, 1))
        fin_in["dscr_target_p50"] = num("Target DSCR on P50", "d50", 1.30, 0.05, "%.2f")
        fin_in["dscr_target_p99"] = num("Target DSCR on P99", "d99", 1.00, 0.05, "%.2f")
        fin_in["max_gearing_pct"] = num("Max gearing (%)", "gear", 75.0, 1.0)
    with st.expander("Timing & returns"):
        fin_in["cod_year"] = int(num("COD year", "cod", 2028, 1))
        fin_in["project_life_yrs"] = int(num("Project life (yrs)", "life", 35, 1))
        fin_in["discount_rate_pct"] = num("Equity discount rate (%)", "disc", 8.0, 0.25)
    case = st.selectbox("Energy case for finance", ["P50", "P75", "P90", "P99"])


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


def extract_drawings(out):
    """Pull the latest polygon / marker drawn on the map."""
    if not out:
        return
    for f in (out.get("all_drawings") or []):
        g = f.get("geometry", {})
        if g.get("type") == "Polygon":
            ss.polygon = g["coordinates"][0]
        elif g.get("type") == "Point":
            ss.marker = g["coordinates"]


# ====================================================================================== analysis
def run_analysis():
    poly_ll = site.polygon_from_lonlat(ss.polygon)
    c = poly_ll.centroid
    lat, lon = c.y, c.x
    proj = site.Projector.for_point(lon, lat)
    res = {"warnings": []}

    with st.status("Running site analysis…", expanded=True) as status:
        st.write("Reverse-geocoding location…")
        loc = ic.reverse_geocode(lat, lon)
        res["location"] = {"lat": lat, "lon": lon, "address": ss.place or loc["label"],
                           "state": loc["state"], "county": loc["county"]}

        st.write("Finding nearest substations / transmission lines…")
        poi = None
        if manual_poi.strip() and ic.parse_latlon(manual_poi):
            plat, plon = ic.parse_latlon(manual_poi)
            grid = {"substations": [], "lines": [], "source": "User override"}
            poi = {"name": "User-specified POI", "kind": "substation", "voltage_kv": None,
                   "lat": plat, "lon": plon, "distance_mi": ic.haversine_mi(lat, lon, plat, plon)}
        else:
            grid = ic.find_grid(lat, lon, radius, min_kv)
            poi = grid.get("poi")
            if not poi:
                res["warnings"].append("Could not reach OpenStreetMap/HIFLD grid data (network). Enter a POI "
                                       "override ('lat, lon') in the sidebar; gen-tie cost uses 0 mi until then.")
                res["grid_errors"] = grid.get("errors", [])
        res["grid"] = grid

        st.write("Fetching elevation tiles and computing slope…")
        terr = site.analyze_terrain(poly_ll, proj, slope_limit, None if is_tracker else north_limit)
        if not terr.ok:
            res["warnings"].append(terr.message)
        res["terrain"] = terr

        st.write("Laying out rows and BESS pad…")
        lp = site.LayoutParams(
            technology=tech, gcr=gcr, tilt_deg=tilt, module_w=int(module_w), dc_ac_ratio=dc_ac,
            setback_m=setback, packing_factor=packing, target_mwac=target_mwac,
            bess_enabled=bess_on, bess_mw=bess_mw, bess_mwh=bess_mw * bess_h,
            bess_lonlat=tuple(ss.marker) if ss.marker else None,
            poi_lonlat=(poi["lon"], poi["lat"]) if poi else None)
        lay = site.layout_rows(poly_ll, proj, lp, terr.steep_m if terr.ok else None)
        res["layout"] = lay
        s = lay.stats

        st.write("Getting solar resource / production…")
        rsrc = resource.get_production(lat, lon, tech, dc_ac, gcr, tilt, losses, nrel_key or None, use_api)
        if rsrc.get("is_estimate"):
            res["warnings"].append("Production uses the offline fallback estimate: " + rsrc["source"])
        prod = resource.build_production(s["mwdc"], s["mwac"], rsrc, sig_iav, sig_mod, avail)
        res["production"] = prod

        qdf, qmsg = ic.queue_context(loc["state"], loc["county"])
        res["queue"], res["queue_msg"] = qdf, qmsg
        status.update(label="Analysis complete", state="complete")
    ss.result = res


def build_project(res) -> dict:
    s = res["layout"].stats
    terr = res["terrain"]
    poi = res["grid"].get("poi") or {}
    prod = res["production"]
    mwh = bess_mw * bess_h if bess_on else 0.0
    return {
        "name": project_name,
        "location": res["location"],
        "site": {
            "polygon_lonlat": ss.polygon,
            "gross_acres": s["gross_acres"], "buildable_acres": s["buildable_acres"],
            "array_acres": s["array_acres"],
            "excluded_steep_acres": s["excluded_steep_acres"], "setback_acres": s["setback_acres"],
            "mean_slope_pct": terr.mean_slope_pct, "p95_slope_pct": terr.p95_slope_pct,
            "slope_limit_pct": slope_limit, "elevation_m_mean": terr.elev_mean_m,
        },
        "design": {
            "technology": tech, "mwdc": s["mwdc"], "mwac": s["mwac"], "dc_ac_ratio": dc_ac,
            "gcr": gcr, "row_pitch_m": s["row_pitch_m"], "tilt_deg": s["tilt_deg"],
            "module_w": int(module_w), "modules": s["modules"], "num_rows": s["num_rows"],
            "acres_per_mwdc": s["acres_per_mwdc"], "rule_of_thumb_mwdc": s["gross_acres"] / 5 * dc_ac,
            "rows_lonlat": res["layout"].rows_ll,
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
            "voltage_kv": poi.get("voltage_kv"), "distance_mi": poi.get("distance_mi", 0.0) or 0.0,
            "lat": poi.get("lat"), "lon": poi.get("lon"),
            "source": res["grid"].get("source", ""), "queue_context": res.get("queue_msg", ""),
        },
        "finance_inputs": fin_in,
        "assumptions": list(ASSUMPTION_NOTES) + [
            f"Layout: {tech}, GCR {gcr:.2f}, setback {setback:.0f} m, packing factor {packing:.0%}, "
            f"slope limit {slope_limit:.1f}%" + ("" if is_tracker else f", north-facing limit {north_limit:.1f}%"),
            f"Production source: {prod['source']}",
        ],
        "generated": datetime.now().isoformat(timespec="minutes"),
    }


def run_fin(project):
    try:
        from core import finance
        return finance.run_finance(project, case=case), None
    except Exception as exc:  # noqa: BLE001
        return None, exc


# ====================================================================================== main
st.title(f"{project_name}")
st.caption("Screening-level solar + storage site planner · draw a site, run the analysis, export the "
           "finance model and CIM. All placeholder assumptions are flagged ⚠️.")

warn_box = st.container()
tabs = st.tabs(["🗺️ Site", "📐 Layout", "⚡ Production", "🔌 Interconnection", "💵 Finance", "📦 Exports"])

# ------------------------------------------------------------------ Site tab
with tabs[0]:
    left, right = st.columns([3, 1])
    with left:
        m = folium.Map(location=ss.center, zoom_start=ss.zoom, tiles=None, control_scale=True)
        esri_layers(m)
        Draw(export=False, draw_options={"polyline": False, "circle": False, "circlemarker": False,
                                          "polygon": {"allowIntersection": False, "showArea": True},
                                          "rectangle": True, "marker": True},
             edit_options={"edit": True, "remove": True}).add_to(m)
        Geocoder(collapsed=True, add_marker=False).add_to(m)
        MeasureControl(primary_length_unit="miles", primary_area_unit="acres").add_to(m)
        Fullscreen().add_to(m)
        if ss.polygon:
            folium.Polygon(lonlat_to_latlon(ss.polygon), color="#ffcc00", weight=3, fill=True,
                           fill_opacity=0.08, tooltip="Current site").add_to(m)
        if ss.marker:
            folium.Marker([ss.marker[1], ss.marker[0]], tooltip="BESS / substation pad",
                          icon=folium.Icon(color="green", icon="flash")).add_to(m)
        folium.LayerControl(collapsed=True).add_to(m)
        out = st_folium(m, height=620, use_container_width=True, key=f"drawmap{ss.map_key}",
                        returned_objects=["all_drawings"])
        extract_drawings(out)
    with right:
        st.markdown("**How to use**")
        st.markdown("1. Search an address (sidebar) or use the 🔍 on the map.\n"
                    "2. Draw a polygon ⬟ or rectangle ▭ around the site.\n"
                    "3. Optional: drop a marker 📍 where the BESS/substation should go.\n"
                    "4. Click **Run analysis**.")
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
                    ss.center = [np.mean([c[1] for c in coords]), np.mean([c[0] for c in coords])]
                except Exception as exc:  # noqa: BLE001
                    st.error(f"Could not parse: {exc}")
        if ss.polygon:
            p = site.polygon_from_lonlat(ss.polygon)
            pr = site.Projector.for_point(p.centroid.x, p.centroid.y)
            ac = site.acres(pr.fwd(p))
            st.metric("Drawn area", f"{ac:,.1f} acres")
            st.caption(f"Rule of thumb (5 ac/MWac): **~{ac / 5:,.0f} MWac**")
            if st.button("▶️ Run analysis", type="primary", width="stretch"):
                run_analysis()
            if st.button("Clear site", width="stretch"):
                ss.polygon, ss.marker, ss.result = None, None, None
                ss.map_key += 1
                st.rerun()
        else:
            st.info("No site drawn yet.")
        if ss.place:
            st.caption(f"📍 {ss.place}")

res = ss.result
project = build_project(res) if res else None
fin, fin_err = run_fin(project) if project else (None, None)

if res and res["warnings"]:
    with warn_box:
        for w in res["warnings"]:
            st.warning("⚠️ " + w)

# ------------------------------------------------------------------ Layout tab
with tabs[1]:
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
        st.caption("Layout reflects the sidebar settings at the time you clicked **Run analysis**; re-run after "
                   "changing layout, slope or storage inputs. Finance inputs update live.")

        lc = res["location"]
        m2 = folium.Map(location=[lc["lat"], lc["lon"]], zoom_start=15, tiles=None, control_scale=True)
        esri_layers(m2)
        folium.Polygon(lonlat_to_latlon(ss.polygon), color="#ffcc00", weight=3, fill=False,
                       tooltip="Site boundary").add_to(m2)
        if terr.ok and terr.raster:
            folium.raster_layers.ImageOverlay(rgba_to_data_url(terr.raster["image"]),
                                              bounds=terr.raster["bounds"], name="Slope",
                                              opacity=0.6, show=False).add_to(m2)
        if lay.excluded_ll is not None:
            folium.GeoJson(site.geojson(lay.excluded_ll), name="Excluded (setback/steep)",
                           style_function=lambda f: {"color": "#ff3b30", "weight": 1, "fillOpacity": 0.25}).add_to(m2)
        rows_fg = folium.FeatureGroup(name=f"PV rows ({s['num_rows']})")
        if lay.rows_ll:
            folium.GeoJson({"type": "MultiLineString", "coordinates": lay.rows_ll},
                           style_function=lambda f: {"color": "#2b6cff", "weight": 2, "opacity": 0.9}
                           ).add_to(rows_fg)
        rows_fg.add_to(m2)
        if lay.bess_ll is not None:
            folium.GeoJson(site.geojson(lay.bess_ll), name="BESS + substation pad",
                           style_function=lambda f: {"color": "#00c853", "weight": 2, "fillOpacity": 0.6},
                           tooltip=f"BESS + project substation ({s['bess_pad_acres']:.1f} ac)").add_to(m2)
        poi = res["grid"].get("poi")
        if poi and lay.bess_center:
            folium.Marker([poi["lat"], poi["lon"]], tooltip=f"POI: {poi['name']}",
                          icon=folium.Icon(color="red", icon="bolt", prefix="fa")).add_to(m2)
            folium.PolyLine([[lay.bess_center[1], lay.bess_center[0]], [poi["lat"], poi["lon"]]],
                            color="#ff9500", dash_array="8", weight=3,
                            tooltip=f"Gen-tie ~{poi['distance_mi']:.1f} mi").add_to(m2)
        folium.LayerControl(collapsed=False).add_to(m2)
        st_folium(m2, height=560, use_container_width=True, key="layoutmap", returned_objects=[])

        c1, c2 = st.columns(2)
        with c1:
            st.markdown("**Layout details**")
            st.dataframe(pd.DataFrame({
                "Item": ["Technology", "GCR", "Row pitch (m)", "Collector width (m)", "Tilt (deg)",
                         "Rows", "Total row length (km)", "Modules", "Module (W)", "DC/AC",
                         "Setback area (ac)", "Steep/north excluded (ac)", "Array footprint (ac)",
                         "BESS + substation pad (ac)"],
                "Value": [s["technology"], f"{s['gcr']:.2f}", f"{s['row_pitch_m']:.1f}",
                          f"{s['collector_width_m']:.2f}", f"{s['tilt_deg']:.0f}", f"{s['num_rows']:,}",
                          f"{s['row_length_km']:.1f}", f"{s['modules']:,}", f"{s['module_w']}",
                          f"{s['dc_ac_ratio']:.2f}", f"{s['setback_acres']:.1f}",
                          f"{s['excluded_steep_acres']:.1f}", f"{s['array_acres']:.1f}",
                          f"{s['bess_pad_acres']:.1f}"]}), hide_index=True, width="stretch")
        with c2:
            st.markdown("**Terrain**")
            if terr.ok:
                st.caption(terr.message + " · source: AWS Terrain Tiles (USGS 3DEP/NED in US)")
                t1, t2, t3 = st.columns(3)
                t1.metric("Mean slope", f"{terr.mean_slope_pct:.1f}%")
                t2.metric("P95 slope", f"{terr.p95_slope_pct:.1f}%")
                t3.metric("Elevation", f"{terr.elev_min_m:.0f}–{terr.elev_max_m:.0f} m")
                import altair as alt
                hdf = pd.DataFrame({"Slope": list(terr.slope_hist), "% of site": list(terr.slope_hist.values())})
                st.altair_chart(alt.Chart(hdf).mark_bar().encode(
                    x=alt.X("Slope", sort=None), y="% of site",
                    tooltip=["Slope", alt.Tooltip("% of site", format=".1f")]).properties(height=200),
                    width="stretch")
            else:
                st.warning(terr.message)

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
            import altair as alt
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
        g = res["grid"]
        poi = g.get("poi")
        if poi:
            kv = f"{poi['voltage_kv']:.0f} kV" if poi.get("voltage_kv") else "voltage n/a"
            st.success(f"**Selected POI:** {poi['name']} ({kv}) — {poi['distance_mi']:.2f} mi from site centroid "
                       f"· source: {g.get('source', '')}")
        else:
            st.warning("No POI found. Use the sidebar override.")
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("**Nearby substations**")
            if g.get("substations"):
                st.dataframe(pd.DataFrame(g["substations"])[["name", "voltage_kv", "distance_mi", "operator", "lat", "lon"]]
                             .round({"distance_mi": 2, "lat": 5, "lon": 5}), hide_index=True, width="stretch")
            else:
                st.caption("None returned.")
        with c2:
            st.markdown("**Nearby transmission lines**")
            if g.get("lines"):
                st.dataframe(pd.DataFrame(g["lines"])[["name", "voltage_kv", "distance_mi", "operator"]]
                             .round({"distance_mi": 2}), hide_index=True, width="stretch")
            else:
                st.caption("None returned.")
        st.markdown("**Interconnection queue context** (from Wolsen21/QueueDashboard snapshots)")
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
        st.caption("⚠️ Distance is straight-line from the site centroid. Available capacity / upgrade cost at the POI "
                   "is not studied; network upgrade cost is the sidebar placeholder.")

# ------------------------------------------------------------------ Finance tab
with tabs[4]:
    if not res:
        st.info("Run the analysis first.")
    elif fin is None:
        st.error(f"Finance module error: {fin_err}")
    else:
        sm = fin["summary"]

        def pct(x):
            return f"{x * 100:.1f}%" if isinstance(x, (int, float)) and x == x else "n/a"

        def mm(x):
            return f"${x / 1e6:,.1f}M" if isinstance(x, (int, float)) else "n/a"
        st.caption(f"Energy case: **{case}** · PV revenue: **{fin_in['revenue_mode']}** · "
                   f"BESS revenue: **{fin_in['bess_revenue_mode'] if bess_on else 'n/a'}**")
        k = st.columns(6)
        k[0].metric("Total capex", mm(sm.get("total_capex")))
        k[1].metric("Term debt", mm(sm.get("term_debt")), f"{sm.get('gearing_pct', 0):.0f}% gearing", delta_color="off")
        k[2].metric("ITC proceeds", mm(sm.get("itc_proceeds")))
        k[3].metric("Sponsor equity", mm(sm.get("sponsor_equity")))
        k[4].metric("Equity IRR", pct(sm.get("equity_irr")))
        k[5].metric("Min DSCR", f"{sm.get('min_dscr', float('nan')):.2f}x")
        k = st.columns(6)
        k[0].metric("Project IRR (after-tax)", pct(sm.get("project_irr_after_tax")))
        k[1].metric("Project IRR (pre-tax)", pct(sm.get("project_irr_pre_tax")))
        k[2].metric("LCOE ($/MWh)", f"${sm.get('lcoe_mwh', 0):,.1f}")
        k[3].metric("Yr-1 revenue", mm(sm.get("year1_revenue")))
        k[4].metric("Yr-1 EBITDA", mm(sm.get("year1_ebitda")))
        k[5].metric("Equity NPV", mm(sm.get("equity_npv")))
        c1, c2 = st.columns([2, 1])
        an = fin["annual"]
        with c1:
            import altair as alt
            names = {"total_revenue": "Revenue", "cfads": "CFADS", "debt_service": "Debt service",
                     "equity_cf": "Equity cash flow"}
            cols = [c for c in names if c in an.columns]
            long = (an[["year"] + cols].rename(columns=names)
                    .melt("year", var_name="Series", value_name="$M"))
            long["$M"] = long["$M"] / 1e6
            st.altair_chart(alt.Chart(long).mark_line(point=False).encode(
                x=alt.X("year:O", title="Operating year", axis=alt.Axis(labelAngle=0, values=list(an["year"])[::5])),
                y=alt.Y("$M:Q", title="$ millions"), color=alt.Color("Series:N", legend=alt.Legend(orient="bottom")),
                tooltip=["year", "Series", alt.Tooltip("$M:Q", format=",.2f")]).properties(height=330), width="stretch")
        with c2:
            cb = sm.get("capex_breakdown") or {}
            if cb:
                st.markdown("**Capex breakdown**")
                labels = {"pv_epc": "PV EPC", "tracker_adder": "Tracker adder", "bess": "BESS",
                          "interconnection_fixed": "Interconnection / upgrades", "gen_tie": "Gen-tie",
                          "hard_costs": "Hard costs (subtotal)", "development": "Development",
                          "contingency": "Contingency", "land_purchase": "Land purchase",
                          "total_capex": "Total capex"}
                st.dataframe(pd.DataFrame({"Item": [labels.get(k, k) for k in cb],
                                           "$M": [v / 1e6 for v in cb.values()]})
                             .style.format({"$M": "{:,.2f}"}), hide_index=True, width="stretch")
        with st.expander("Annual cash flows"):
            st.dataframe(an.style.format(precision=0, thousands=","), width="stretch")

# ------------------------------------------------------------------ Exports tab
with tabs[5]:
    if not res:
        st.info("Run the analysis first.")
    else:
        slug = "".join(ch if ch.isalnum() else "_" for ch in project_name).strip("_") or "project"
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            st.markdown("**Excel finance model**")
            st.caption("Live formulas; blue cells are inputs. Change the case selector on Summary.")
            if st.button("Build Excel", width="stretch"):
                try:
                    from core import excel_model
                    path = os.path.join(OUT_DIR, f"{slug}_finance_model.xlsx")
                    excel_model.build_workbook(project, path, case=case)
                    ss.xlsx = path
                except Exception as exc:  # noqa: BLE001
                    st.error(f"Excel build failed: {exc}")
            if ss.get("xlsx") and os.path.exists(ss.xlsx):
                st.download_button("⬇️ Download .xlsx", open(ss.xlsx, "rb").read(),
                                   file_name=os.path.basename(ss.xlsx), width="stretch")
        with c2:
            st.markdown("**CIM (PDF)**")
            st.caption("One-pager + project overview.")
            if st.button("Build CIM PDF", width="stretch"):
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
            if st.button("Build CIM Word", width="stretch"):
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
            st.caption("Site polygon, layout and all inputs (JSON / GeoJSON).")
            export = {k: v for k, v in project.items()}
            st.download_button("⬇️ Project JSON", json.dumps(export, default=str, indent=1),
                               file_name=f"{slug}.json", width="stretch")
            gj = {"type": "FeatureCollection", "features": [
                {"type": "Feature", "properties": {"layer": "site"},
                 "geometry": {"type": "Polygon", "coordinates": [ss.polygon]}},
                {"type": "Feature", "properties": {"layer": "pv_rows"},
                 "geometry": {"type": "MultiLineString", "coordinates": res["layout"].rows_ll}}]}
            if res["layout"].bess_ll is not None:
                gj["features"].append({"type": "Feature", "properties": {"layer": "bess_pad"},
                                       "geometry": site.geojson(res["layout"].bess_ll)})
            st.download_button("⬇️ Layout GeoJSON (open in Google Earth/QGIS)", json.dumps(gj),
                               file_name=f"{slug}_layout.geojson", width="stretch")
        st.divider()
        st.markdown("**Assumptions** ⚠️")
        for a in project["assumptions"]:
            st.markdown(f"- {a}")
