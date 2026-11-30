"""IRA energy-community bonus (§45 / §48 / §45Y / §48E) screening for a site.

Categories (IRC §45(b)(11)(B)):
* Statistical area category: an MSA / non-MSA that has (or had since 2009) >= 0.17% direct
  fossil-fuel employment (FFE) AND an unemployment rate at or above the national average for
  the prior year. Status is re-determined every year from new unemployment data.
* Coal closure category: a census tract (2020 tracts) with a coal mine closed after 1999 or a
  coal-fired generating unit retired after 2009, or a tract directly adjoining one. Once listed,
  a tract stays listed.
* Brownfield category: site specific, not screened here.

Bundled data (data/energy_community/, see SOURCE.md there): DOE/NETL Energy Community
Data Layers, dataset version 2024.1 (the 2024 lists under IRS Notice 2024-48):
* statistical_area_2024.csv: 901 counties that qualify (FFE + unemployment, 2023 rates) and
  1,048 counties that meet only the FFE threshold.
* coal_closure_tracts_2024.csv: 4,325 qualifying 2020 census tracts (777 with a mine closure,
  311 with a generator retirement, the rest adjoining).
* us_counties_2020_simplified.geojson: 2020 county polygons for point-in-county.

Newer lists (Notice 2025-31, June 2025; Notice 2026-39, June 2026) are NOT bundled. They
update the statistical-area list and add coal-closure tracts, so a 2024-list hit is reported as
"Likely" and a miss cannot rule out tracts added in 2025/2026.

Runtime (works on the user's machine, not in the sandbox): ``live_lookup`` queries the NETL
ArcGIS feature services, and ``census_tract_for_point`` uses the Census geocoder to resolve the
point to a 2020 tract. Both fail soft and return None.
"""
from __future__ import annotations

import csv
import json
import os
from functools import lru_cache

import requests

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(ROOT, "data", "energy_community")
UA = {"User-Agent": "solar-site-planner/0.1 (screening tool; contact: local user)"}

NETL_BASE = "https://arcgis.netl.doe.gov/server/rest/services/Hosted"
NETL_MSA = f"{NETL_BASE}/2024_MSAs_NonMSAs_that_are_Energy_Communities/FeatureServer/0/query"
NETL_FFE = f"{NETL_BASE}/2024_MSAs_NonMSAs_that_only_meet_the_FFE_Threshold/FeatureServer/0/query"
NETL_COAL = f"{NETL_BASE}/2024_Coal_Closure_Energy_Communities/FeatureServer/0/query"
CENSUS_GEOCODER = "https://geocoding.geo.census.gov/geocoder/geographies/coordinates"

BUNDLED_SOURCE = ("DOE/NETL Energy Community Data Layers v2024.1 (IRS Notice 2024-48 lists), "
                  "bundled in data/energy_community/")
LIVE_SOURCE = "DOE/NETL ArcGIS feature services (2024 energy community layers), live query"
BROWNFIELD_NOTE = ("Brownfield category is site specific (CERCLA §101(39) brownfield or "
                   "mine-scarred land) and is not screened.")
NEWER_LISTS_NOTE = ("Lists are the 2024 vintage; check IRS Notice 2025-31 and Notice 2026-39 "
                    "(statistical areas change annually; coal-closure tracts were added).")


# ----------------------------------------------------------------------------- bundled data
@lru_cache(maxsize=1)
def _stat_area() -> dict:
    out = {}
    with open(os.path.join(DATA_DIR, "statistical_area_2024.csv"), newline="") as fh:
        for r in csv.DictReader(fh):
            out[r["geoid_county"]] = r
    return out


@lru_cache(maxsize=1)
def _coal_tracts() -> dict:
    out = {}
    with open(os.path.join(DATA_DIR, "coal_closure_tracts_2024.csv"), newline="") as fh:
        for r in csv.DictReader(fh):
            out[r["geoid_tract"]] = {k: (int(v) if k in ("mine_closure", "generator_closure",
                                                        "adjoining_only") else v)
                                     for k, v in r.items()}
    return out


@lru_cache(maxsize=1)
def _coal_counties() -> dict:
    out: dict[str, int] = {}
    for t in _coal_tracts():
        out[t[:5]] = out.get(t[:5], 0) + 1
    return out


@lru_cache(maxsize=1)
def _counties():
    from shapely.geometry import shape
    from shapely.strtree import STRtree
    with open(os.path.join(DATA_DIR, "us_counties_2020_simplified.geojson")) as fh:
        gj = json.load(fh)
    geoms, props = [], []
    for f in gj["features"]:
        geoms.append(shape(f["geometry"]))
        props.append(f["properties"])
    return STRtree(geoms), geoms, props


def county_for_point(lat: float, lon: float) -> dict | None:
    """2020 county (GEOID, NAME, STATE) containing the point, from the bundled polygons."""
    from shapely.geometry import Point
    tree, geoms, props = _counties()
    p = Point(lon, lat)
    idx = tree.query(p)
    hits = [i for i in idx if geoms[i].covers(p)]
    if not hits:  # simplified edges: accept a polygon within ~1 km
        near = [i for i in tree.query(p.buffer(0.01)) if geoms[i].distance(p) <= 0.01]
        hits = sorted(near, key=lambda i: geoms[i].distance(p))[:1]
    return dict(props[hits[0]]) if hits else None


# ------------------------------------------------------------------------------ live calls
def census_tract_for_point(lat: float, lon: float, timeout: float = 10) -> str | None:
    """2020 census tract GEOID (11 digits) via the Census geocoder, or None on any failure."""
    try:
        r = requests.get(CENSUS_GEOCODER, params={
            "x": lon, "y": lat, "benchmark": "Public_AR_Current",
            "vintage": "Census2020_Current", "layers": "Census Tracts", "format": "json"},
            headers=UA, timeout=timeout)
        r.raise_for_status()
        geos = r.json()["result"]["geographies"]
        for k, v in geos.items():
            if "Tract" in k and v:
                return str(v[0]["GEOID"])
    except Exception:  # noqa: BLE001
        return None
    return None


def _arcgis_point_query(url: str, lat: float, lon: float, timeout: float) -> list[dict] | None:
    r = requests.get(url, params={
        "geometry": f"{lon},{lat}", "geometryType": "esriGeometryPoint", "inSR": 4326,
        "spatialRel": "esriSpatialRelIntersects", "outFields": "*", "returnGeometry": "false",
        "f": "json"}, headers=UA, timeout=timeout)
    r.raise_for_status()
    js = r.json()
    if "error" in js or "features" not in js:
        return None
    return [f.get("attributes", {}) for f in js["features"]]


def live_lookup(lat: float, lon: float, timeout: float = 10) -> dict | None:
    """Query the DOE/NETL ArcGIS energy-community layers for the point.

    Returns a result dict like ``lookup`` (with ``source`` = live) or None if any service fails.
    """
    try:
        coal = _arcgis_point_query(NETL_COAL, lat, lon, timeout)
        msa = _arcgis_point_query(NETL_MSA, lat, lon, timeout)
        if coal is None or msa is None:
            return None
        ffe = _arcgis_point_query(NETL_FFE, lat, lon, timeout) or []
    except Exception:  # noqa: BLE001
        return None
    cats, notes = [], []
    status = "No"
    if coal:
        a = coal[0]
        kind = []
        if str(a.get("mine_closure", "")).lower() == "yes":
            kind.append("coal mine closure")
        if str(a.get("generator_closure", "")).lower() == "yes":
            kind.append("coal generator retirement")
        if not kind:
            kind.append("adjoins a tract with a coal closure")
        cats.append("Coal closure")
        notes.append(f"Census tract {a.get('geoid_tract_2020')} ({a.get('tract_name', '')}, "
                     f"{a.get('county_name', '')}, {a.get('state_name', '')}): "
                     + ", ".join(kind) + ".")
        status = "Yes"
    if msa:
        a = msa[0]
        cats.append("Statistical area")
        notes.append(f"{a.get('county_name_2020', 'County')} is in a qualifying "
                     f"{a.get('msa_nmsa_label') or 'MSA/non-MSA'} "
                     f"({a.get('msa_area_name') or ''}) on the 2024 list.")
        status = status if status == "Yes" else "Likely"
    elif ffe:
        notes.append("County meets the fossil-fuel employment threshold but not the "
                     "unemployment test on the 2024 list.")
        if status == "No":
            status = "Unknown"
    if status == "No":
        notes.append("Not in a 2024-list statistical area or coal-closure tract.")
    notes.append(NEWER_LISTS_NOTE)
    notes.append(BROWNFIELD_NOTE)
    return {"status": status, "categories": cats, "notes": " ".join(notes),
            "source": LIVE_SOURCE}


# --------------------------------------------------------------------------------- lookup
def bundled_lookup(lat: float, lon: float, tract: str | None = None) -> dict:
    """Screen against bundled 2024 lists. ``tract`` (2020 GEOID) refines the coal check."""
    county = county_for_point(lat, lon)
    if county is None:
        return {"status": "Unknown", "categories": [],
                "notes": "Point is outside the bundled US county coverage. " + BROWNFIELD_NOTE,
                "source": BUNDLED_SOURCE}
    geoid = county["GEOID"]
    cname = f"{county.get('NAME')}, {county.get('STATE')}"
    cats, notes = [], []
    status = "No"

    coal = _coal_tracts()
    if tract and tract[:5] != geoid:
        tract = None  # geocoder disagrees with county polygon; ignore it
    if tract:
        rec = coal.get(tract)
        if rec:
            kind = []
            if rec["mine_closure"]:
                kind.append("coal mine closure")
            if rec["generator_closure"]:
                kind.append("coal generator retirement")
            if not kind:
                kind.append("adjoins a tract with a coal closure")
            cats.append("Coal closure")
            notes.append(f"Census tract {tract} ({cname}) is on the coal-closure list: "
                         + ", ".join(kind) + ".")
            status = "Yes"
        else:
            notes.append(f"Census tract {tract} is not on the 2024 coal-closure list.")
    else:
        n = _coal_counties().get(geoid, 0)
        if n:
            cats.append("Coal closure (county has qualifying tracts)")
            notes.append(f"{cname} has {n} qualifying coal-closure census tract(s); the site's "
                         "tract was not resolved, so confirm the tract.")
            status = "Likely"

    sa = _stat_area().get(geoid)
    if sa and sa["status"] == "EC":
        cats.append("Statistical area")
        notes.append(f"{cname} is in an MSA/non-MSA on the 2024 statistical-area list "
                     "(status changes annually with unemployment data).")
        if status != "Yes":
            status = "Likely"
    elif sa and sa["status"] == "FFE_ONLY":
        notes.append(f"{cname} meets the 0.17% fossil-fuel employment threshold but not the "
                     "unemployment test on the 2024 list; it qualifies in any year its "
                     "unemployment is at or above the national average.")
        if status == "No":
            status = "Unknown"
    if status == "No":
        notes.append(f"{cname} is not on the 2024 statistical-area list and has no 2024 "
                     "coal-closure tracts.")
    notes.append(NEWER_LISTS_NOTE)
    notes.append(BROWNFIELD_NOTE)
    return {"status": status, "categories": cats, "notes": " ".join(notes),
            "source": BUNDLED_SOURCE, "county_geoid": geoid, "county": cname, "tract": tract}


def lookup(lat: float, lon: float, use_live: bool = True, timeout: float = 10) -> dict:
    """Energy-community screen for a point.

    Returns {"status": "Yes"|"Likely"|"No"|"Unknown", "categories": [...], "notes": str,
    "source": str}. Tries the live NETL services first (if ``use_live``), then the bundled
    lists, resolving the census tract with the Census geocoder when it is reachable.
    """
    if use_live:
        res = live_lookup(lat, lon, timeout=timeout)
        if res is not None:
            return res
        tract = census_tract_for_point(lat, lon, timeout=timeout)
        return bundled_lookup(lat, lon, tract=tract)
    return bundled_lookup(lat, lon)
