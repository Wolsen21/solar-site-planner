"""Geocoding, nearest interconnection point, and interconnection-queue context.

Sources (no keys needed):
* Geocoding / reverse geocoding: OpenStreetMap Nominatim (1 request/second policy).
* Substations + transmission lines: OpenStreetMap via the Overpass API
  (power=substation, power=line with voltage tags). Several public mirrors are tried.
* Fallback transmission lines: HIFLD "Electric Power Transmission Lines" ArcGIS feature
  service (public; URL may move, configurable below).
* Queue context: ISO/utility interconnection-queue snapshots from Will's QueueDashboard repo
  (github.com/Wolsen21/QueueDashboard, ``changelog_data``), bundled in data/queue/.
"""
from __future__ import annotations

import glob
import math
import os
from functools import lru_cache

import pandas as pd
import requests

UA = {"User-Agent": "solar-site-planner/0.1 (screening tool; contact: local user)"}
NOMINATIM = "https://nominatim.openstreetmap.org"
OVERPASS_MIRRORS = [
    "https://overpass-api.de/api/interpreter",
    "https://overpass.kumi.systems/api/interpreter",
    "https://overpass.private.coffee/api/interpreter",
]
HIFLD_LINES = ("https://services1.arcgis.com/Hp6G80Pky0om7QvQ/arcgis/rest/services/"
               "Electric_Power_Transmission_Lines/FeatureServer/0/query")
DATA_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "queue")


def haversine_mi(lat1, lon1, lat2, lon2) -> float:
    p1, p2 = math.radians(lat1), math.radians(lat2)
    a = (math.sin((p2 - p1) / 2) ** 2
         + math.cos(p1) * math.cos(p2) * math.sin(math.radians(lon2 - lon1) / 2) ** 2)
    return 2 * 3958.8 * math.asin(math.sqrt(a))


def nearest_on_polyline(lat: float, lon: float, pts_lonlat) -> dict:
    """Nearest point on a lon/lat polyline (local equirectangular approximation)."""
    from shapely.geometry import LineString, Point
    k = math.cos(math.radians(lat))
    if len(pts_lonlat) == 1:
        x, y = pts_lonlat[0]
        return {"lat": y, "lon": x}
    ln = LineString([(x * k, y) for x, y in pts_lonlat])
    p = ln.interpolate(ln.project(Point(lon * k, lat)))
    return {"lat": p.y, "lon": p.x / k}


# ------------------------------------------------------------------------------- geocoding
def parse_latlon(text: str):
    """Accept '36.3, -119.8' style input."""
    try:
        a, b = [float(x) for x in text.replace(";", ",").split(",")[:2]]
        if -90 <= a <= 90 and -180 <= b <= 180:
            return a, b
    except Exception:  # noqa: BLE001
        pass
    return None


def geocode(query: str) -> dict | None:
    ll = parse_latlon(query)
    if ll:
        return {"lat": ll[0], "lon": ll[1], "display_name": query}
    r = requests.get(f"{NOMINATIM}/search", params={"q": query, "format": "json", "limit": 1},
                     headers=UA, timeout=20)
    r.raise_for_status()
    js = r.json()
    if not js:
        return None
    return {"lat": float(js[0]["lat"]), "lon": float(js[0]["lon"]),
            "display_name": js[0]["display_name"]}


STATE_ABBR = {
    "Alabama": "AL", "Alaska": "AK", "Arizona": "AZ", "Arkansas": "AR", "California": "CA",
    "Colorado": "CO", "Connecticut": "CT", "Delaware": "DE", "Florida": "FL", "Georgia": "GA",
    "Hawaii": "HI", "Idaho": "ID", "Illinois": "IL", "Indiana": "IN", "Iowa": "IA",
    "Kansas": "KS", "Kentucky": "KY", "Louisiana": "LA", "Maine": "ME", "Maryland": "MD",
    "Massachusetts": "MA", "Michigan": "MI", "Minnesota": "MN", "Mississippi": "MS",
    "Missouri": "MO", "Montana": "MT", "Nebraska": "NE", "Nevada": "NV", "New Hampshire": "NH",
    "New Jersey": "NJ", "New Mexico": "NM", "New York": "NY", "North Carolina": "NC",
    "North Dakota": "ND", "Ohio": "OH", "Oklahoma": "OK", "Oregon": "OR", "Pennsylvania": "PA",
    "Rhode Island": "RI", "South Carolina": "SC", "South Dakota": "SD", "Tennessee": "TN",
    "Texas": "TX", "Utah": "UT", "Vermont": "VT", "Virginia": "VA", "Washington": "WA",
    "West Virginia": "WV", "Wisconsin": "WI", "Wyoming": "WY", "District of Columbia": "DC",
}


def reverse_geocode(lat: float, lon: float) -> dict:
    try:
        r = requests.get(f"{NOMINATIM}/reverse", params={"lat": lat, "lon": lon, "format": "json",
                                                         "zoom": 10}, headers=UA, timeout=20)
        a = r.json().get("address", {})
        county = a.get("county", "").replace(" County", "").replace(" Parish", "")
        state = STATE_ABBR.get(a.get("state", ""), a.get("state", ""))
        return {"county": county, "state": state, "country": a.get("country", ""),
                "country_code": (a.get("country_code") or "").upper(),
                "label": ", ".join(x for x in [a.get("county") or a.get("state_district"),
                                               a.get("state"), a.get("country")] if x)}
    except Exception:  # noqa: BLE001
        return {"county": "", "state": "", "country": "", "country_code": "",
                "label": f"{lat:.4f}, {lon:.4f}"}


# ------------------------------------------------------------------------------- grid assets
def _parse_kv(v) -> float | None:
    if v is None:
        return None
    best = None
    for part in str(v).replace(",", ";").split(";"):
        try:
            x = float(part.strip())
        except ValueError:
            continue
        kv = x / 1000 if x > 2000 else x
        best = kv if best is None else max(best, kv)
    return best


def overpass_grid(lat: float, lon: float, radius_km: float = 25.0) -> dict:
    """Substations (nodes/ways/relations, centre point) and HV line vertices near a point."""
    r = int(radius_km * 1000)
    q = f"""
    [out:json][timeout:60];
    (
      nwr["power"="substation"](around:{r},{lat},{lon});
    )->.subs;
    .subs out center tags;
    way["power"="line"](around:{r},{lat},{lon});
    out geom tags;
    """
    last = None
    for url in OVERPASS_MIRRORS:
        try:
            resp = requests.post(url, data={"data": q}, headers=UA, timeout=90)
            resp.raise_for_status()
            return parse_overpass(resp.json(), lat, lon) | {"source": f"OpenStreetMap via {url.split('/')[2]}"}
        except Exception as exc:  # noqa: BLE001
            last = exc
    raise RuntimeError(f"Overpass unavailable: {last}")


def parse_overpass(js: dict, lat: float, lon: float) -> dict:
    subs, lines = [], []
    for el in js.get("elements", []):
        tags = el.get("tags", {})
        if tags.get("power") == "substation":
            c = el.get("center") or {"lat": el.get("lat"), "lon": el.get("lon")}
            if c.get("lat") is None:
                continue
            subs.append({
                "name": tags.get("name") or tags.get("ref") or f"Unnamed substation ({tags.get('substation', 'type n/a')})",
                "kind": "substation", "voltage_kv": _parse_kv(tags.get("voltage")),
                "operator": tags.get("operator", ""), "sub_type": tags.get("substation", ""),
                "lat": c["lat"], "lon": c["lon"],
                "distance_mi": haversine_mi(lat, lon, c["lat"], c["lon"]),
            })
        elif tags.get("power") == "line" and el.get("geometry"):
            geom = el["geometry"]
            pt = nearest_on_polyline(lat, lon, [(g["lon"], g["lat"]) for g in geom])
            d = haversine_mi(lat, lon, pt["lat"], pt["lon"])
            lines.append({
                "name": tags.get("name") or tags.get("ref") or "Transmission line",
                "kind": "line", "voltage_kv": _parse_kv(tags.get("voltage")),
                "operator": tags.get("operator", ""), "lat": pt["lat"], "lon": pt["lon"],
                "distance_mi": d, "geometry": [[g["lon"], g["lat"]] for g in geom],
            })
    subs.sort(key=lambda s: s["distance_mi"])
    lines.sort(key=lambda s: s["distance_mi"])
    return {"substations": subs, "lines": lines}


def hifld_lines(lat: float, lon: float, radius_km: float = 25.0) -> dict:
    d = radius_km / 111.0
    params = {
        "geometry": f"{lon - d / math.cos(math.radians(lat))},{lat - d},"
                    f"{lon + d / math.cos(math.radians(lat))},{lat + d}",
        "geometryType": "esriGeometryEnvelope", "inSR": 4326, "outSR": 4326,
        "spatialRel": "esriSpatialRelIntersects", "outFields": "VOLTAGE,OWNER,SUB_1,SUB_2",
        "returnGeometry": "true", "f": "json",
    }
    resp = requests.get(HIFLD_LINES, params=params, headers=UA, timeout=60)
    resp.raise_for_status()
    lines = []
    for f in resp.json().get("features", []):
        pts = [p for path in f["geometry"].get("paths", []) for p in path]
        if not pts:
            continue
        q = nearest_on_polyline(lat, lon, pts)
        dmin, p = haversine_mi(lat, lon, q["lat"], q["lon"]), (q["lon"], q["lat"])
        a = f["attributes"]
        v = a.get("VOLTAGE")
        lines.append({"name": f"{a.get('SUB_1', '?')} - {a.get('SUB_2', '?')}", "kind": "line",
                      "voltage_kv": v if v and v > 0 else None, "operator": a.get("OWNER", ""),
                      "lat": p[1], "lon": p[0], "distance_mi": dmin,
                      "geometry": [list(q) for q in pts]})
    lines.sort(key=lambda s: s["distance_mi"])
    return {"substations": [], "lines": lines, "source": "HIFLD transmission lines"}


def find_grid(lat: float, lon: float, radius_km: float = 25.0, min_kv: float = 34.5) -> dict:
    """Try Overpass (expanding radius), then HIFLD. Returns dict with candidates + chosen POI."""
    errors = []
    for rad in (radius_km, radius_km * 2.5):
        try:
            g = overpass_grid(lat, lon, rad)
            if g["substations"] or g["lines"]:
                return _choose(g, min_kv)
        except Exception as exc:  # noqa: BLE001
            errors.append(str(exc)[:150])
            break
    try:
        return _choose(hifld_lines(lat, lon, radius_km * 2.5), min_kv)
    except Exception as exc:  # noqa: BLE001
        errors.append(str(exc)[:150])
    return {"substations": [], "lines": [], "poi": None, "source": "none",
            "errors": errors}


def _choose(g: dict, min_kv: float) -> dict:
    def ok(x):
        return x["voltage_kv"] is None or x["voltage_kv"] >= min_kv
    subs = [s for s in g["substations"] if ok(s)]
    lines = [l for l in g["lines"] if ok(l)]
    poi = None
    # prefer a substation unless a line is much closer (a tap/new switchyard costs more)
    if subs:
        poi = subs[0]
    if lines and (poi is None or lines[0]["distance_mi"] < 0.5 * poi["distance_mi"]):
        poi = dict(lines[0], name=f"Tap: {lines[0]['name']}")
    g.update({"poi": poi, "substations": subs[:15], "lines": lines[:15]})
    return g


# ------------------------------------------------------------------------------- queue context
@lru_cache(maxsize=1)
def load_queues() -> pd.DataFrame:
    frames = []
    for f in glob.glob(os.path.join(DATA_DIR, "*_data.csv")):
        try:
            d = pd.read_csv(f, low_memory=False)
        except Exception:  # noqa: BLE001
            continue
        d["Queue"] = os.path.basename(f).replace("_data.csv", "").replace("_", " ")
        frames.append(d)
    if not frames:
        return pd.DataFrame()
    df = pd.concat(frames, ignore_index=True)
    keep = [c for c in ["Queue", "Queue ID", "Project Name", "County", "State",
                        "Interconnection Location", "Transmission Owner", "Generation Type",
                        "Capacity (MW)", "Status", "Queue Date", "Proposed Completion Date"]
            if c in df.columns]
    df = df[keep].copy()
    df["County_norm"] = df["County"].astype(str).str.lower().str.replace(" county", "", regex=False).str.strip()
    df["State"] = df["State"].astype(str).str.upper().str.strip()
    return df


def queue_context(state: str, county: str) -> tuple[pd.DataFrame, str]:
    df = load_queues()
    if df.empty or not state:
        return pd.DataFrame(), "No queue data for this location."
    sub = df[df["State"] == state.upper()]
    if county:
        c = county.lower().replace(" county", "").strip()
        sub_c = sub[sub["County_norm"].str.contains(c, na=False, regex=False)]
        if not sub_c.empty:
            sub = sub_c
    if sub.empty:
        return sub, f"No queue entries found for {county}, {state} in bundled data."
    active = sub[sub["Status"].astype(str).str.lower().str.contains("active", na=False)]
    gen = sub["Generation Type"].astype(str).str.lower()
    solar_bess = sub[gen.str.contains("solar|storage|battery", na=False)]
    msg = (f"{len(sub)} queue entries in {county or 'state'} {state} "
           f"({len(active)} active; {len(solar_bess)} solar/storage; "
           f"{pd.to_numeric(active['Capacity (MW)'], errors='coerce').sum():,.0f} MW active).")
    return sub.drop(columns=["County_norm"]), msg


# ------------------------------------------------------------------------------- cost ranking
# Screening-level placeholders (2026 $). Replace with utility / consultant estimates.
GEN_TIE_COST_PER_MI = [(69, 1.0e6), (138, 1.6e6), (230, 2.4e6), (345, 3.2e6), (1e9, 4.2e6)]
POI_COST = [(69, 2.5e6), (138, 4.0e6), (230, 6.0e6), (345, 9.0e6), (1e9, 12.0e6)]
TAP_SWITCHYARD_ADDER = [(138, 4.0e6), (230, 7.0e6), (1e9, 11.0e6)]
# rule-of-thumb maximum injection without major network upgrades, MW
TYPICAL_MAX_MW = [(35, 20), (69, 60), (115, 150), (138, 200), (161, 250), (230, 400),
                  (345, 1000), (1e9, 1500)]
ROUTE_FACTOR = 1.2   # routed gen-tie length / straight-line distance


def _lookup(table, kv):
    kv = kv or 115.0
    for lim, val in table:
        if kv <= lim:
            return val
    return table[-1][1]


def queue_at_poi(name: str, qdf: pd.DataFrame | None) -> tuple[int, float]:
    """Requests and active MW in the queue whose POI text mentions this substation's name."""
    if qdf is None or qdf.empty or not name or name.lower().startswith(("unnamed", "tap:")):
        return 0, 0.0
    key = name.lower().replace("substation", "").strip()
    if len(key) < 4:
        return 0, 0.0
    m = qdf["Interconnection Location"].astype(str).str.lower().str.contains(key, regex=False, na=False)
    sub = qdf[m]
    act = sub[sub["Status"].astype(str).str.lower().str.contains("active", na=False)]
    return len(sub), float(pd.to_numeric(act["Capacity (MW)"], errors="coerce").sum())


def rank_pois(grid: dict, project_mwac: float, qdf: pd.DataFrame | None = None,
              n: int = 12) -> pd.DataFrame:
    """Score each candidate substation / line tap by estimated interconnection cost."""
    rows = []
    for c in (grid.get("substations") or [])[:n] + (grid.get("lines") or [])[:n]:
        kv = c.get("voltage_kv")
        route_mi = c["distance_mi"] * ROUTE_FACTOR
        gt = route_mi * _lookup(GEN_TIE_COST_PER_MI, kv)
        poi = _lookup(POI_COST, kv)
        if c["kind"] == "line":
            poi += _lookup(TAP_SWITCHYARD_ADDER, kv)
        cap = _lookup(TYPICAL_MAX_MW, kv) if kv else None
        oversize = cap is not None and project_mwac > cap
        q_n, q_mw = queue_at_poi(c["name"], qdf) if c["kind"] == "substation" else (0, 0.0)
        # crude network-upgrade risk adder when the project exceeds the voltage rule of thumb
        upg = (project_mwac - cap) * 150_000 if oversize else 0.0
        rows.append({
            "name": c["name"] if c["kind"] == "substation" else f"Tap: {c['name']}",
            "kind": c["kind"], "voltage_kv": kv, "distance_mi": c["distance_mi"],
            "route_mi": route_mi, "gen_tie_cost": gt, "poi_cost": poi,
            "upgrade_risk_cost": upg, "total_cost": gt + poi + upg,
            "rule_of_thumb_max_mw": cap, "fits": "unknown kV" if cap is None else ("yes" if not oversize else "over"),
            "queue_requests": q_n, "queue_active_mw": q_mw,
            "lat": c["lat"], "lon": c["lon"], "operator": c.get("operator", ""),
            "geometry": c.get("geometry"),
        })
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    # unknown-voltage candidates go after known ones at similar cost
    df["_unk"] = df["voltage_kv"].isna()
    df = df.sort_values(["_unk", "total_cost"]).drop(columns="_unk").reset_index(drop=True)
    return df
