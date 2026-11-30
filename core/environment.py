"""Environmental screening: wetlands and flood zones.

Sources (no keys; all queried live from the user's machine):
* US wetlands: USFWS National Wetlands Inventory (NWI) map service.
* US flood zones: FEMA National Flood Hazard Layer (NFHL), "Flood Hazard Zones" layer.
  Special Flood Hazard Areas (zones A, AE, AH, AO, AR, A99, V, VE) are excluded by default.
* Outside the US (and as a wetland fallback): OpenStreetMap natural=wetland / water polygons
  via Overpass.

Results are shapely geometries in lon/lat. Every source fails soft: the analysis continues
and the UI shows which screens actually ran.
"""
from __future__ import annotations

import math

import requests
import shapely
from shapely.geometry import MultiPolygon, Polygon, shape

from .interconnect import OVERPASS_MIRRORS, UA

NWI_URL = ("https://fwspublicservices.wim.usgs.gov/wetlandsmapservice/rest/services/"
           "Wetlands/MapServer/0/query")
NFHL_URL = "https://hazards.fema.gov/arcgis/rest/services/public/NFHL/MapServer/28/query"
SFHA_ZONES = {"A", "AE", "AH", "AO", "AR", "A99", "V", "VE"}


def _envelope(bounds, pad=0.002):
    x0, y0, x1, y1 = bounds
    return f"{x0 - pad},{y0 - pad},{x1 + pad},{y1 + pad}"


def _esri_rings_to_geom(rings):
    """Esri polygon rings -> shapely (outer rings clockwise, holes counter-clockwise)."""
    polys, holes = [], []
    for r in rings:
        if len(r) < 4:
            continue
        ring = Polygon(r)
        # Esri: clockwise = exterior => negative signed area in shapely's convention
        (polys if not ring.exterior.is_ccw else holes).append(ring)
    out = []
    for p in polys:
        hs = [h.exterior.coords for h in holes if p.contains(h.representative_point())]
        out.append(Polygon(p.exterior.coords, hs))
    if not out and holes:  # orientation not respected by server: treat all as outers
        out = holes
    return shapely.union_all(out) if out else Polygon()


def _arcgis_query(url, bounds, out_fields, where="1=1", timeout=45):
    params = {
        "where": where, "geometry": _envelope(bounds), "geometryType": "esriGeometryEnvelope",
        "inSR": 4326, "outSR": 4326, "spatialRel": "esriSpatialRelIntersects",
        "outFields": out_fields, "returnGeometry": "true", "f": "json",
        "resultRecordCount": 2000,
    }
    r = requests.get(url, params=params, headers=UA, timeout=timeout)
    r.raise_for_status()
    js = r.json()
    if "error" in js:
        raise RuntimeError(js["error"].get("message", "ArcGIS error"))
    return js.get("features", [])


def nwi_wetlands(bounds) -> tuple[object, list[dict]]:
    feats = _arcgis_query(NWI_URL, bounds, "WETLAND_TYPE,ATTRIBUTE,ACRES")
    geoms, rows = [], []
    for f in feats:
        g = _esri_rings_to_geom(f.get("geometry", {}).get("rings", []))
        if g.is_empty:
            continue
        a = f.get("attributes", {})
        wtype = a.get("WETLAND_TYPE") or a.get("Wetland_Type") or "Wetland"
        geoms.append(g)
        rows.append({"type": wtype, "code": a.get("ATTRIBUTE", ""), "acres": a.get("ACRES")})
    return (shapely.union_all(geoms) if geoms else Polygon()), rows


def fema_flood(bounds, sfha_only=True) -> tuple[object, list[dict]]:
    feats = _arcgis_query(NFHL_URL, bounds, "FLD_ZONE,ZONE_SUBTY,SFHA_TF")
    geoms, rows = [], []
    for f in feats:
        a = f.get("attributes", {})
        zone = str(a.get("FLD_ZONE", "")).strip()
        if sfha_only and not (zone in SFHA_ZONES or str(a.get("SFHA_TF", "")).upper() == "T"):
            continue
        g = _esri_rings_to_geom(f.get("geometry", {}).get("rings", []))
        if g.is_empty:
            continue
        geoms.append(g)
        rows.append({"zone": zone, "subtype": a.get("ZONE_SUBTY", "")})
    return (shapely.union_all(geoms) if geoms else Polygon()), rows


def osm_wetlands_water(bounds) -> tuple[object, list[dict]]:
    x0, y0, x1, y1 = bounds
    bbox = f"{y0 - 0.002},{x0 - 0.002},{y1 + 0.002},{x1 + 0.002}"
    q = f"""[out:json][timeout:60];
    (way["natural"="wetland"]({bbox}); way["natural"="water"]({bbox}); way["waterway"="riverbank"]({bbox});
     relation["natural"="wetland"]({bbox}); relation["natural"="water"]({bbox}););
    out geom tags;"""
    last = None
    for url in OVERPASS_MIRRORS:
        try:
            r = requests.post(url, data={"data": q}, headers=UA, timeout=90)
            r.raise_for_status()
            return parse_osm_polys(r.json())
        except Exception as exc:  # noqa: BLE001
            last = exc
    raise RuntimeError(f"Overpass unavailable: {last}")


def parse_osm_polys(js) -> tuple[object, list[dict]]:
    geoms, rows = [], []
    for el in js.get("elements", []):
        tags = el.get("tags", {})
        kind = tags.get("natural") or tags.get("waterway") or "water"
        parts = []
        if el.get("type") == "way" and el.get("geometry"):
            parts = [el["geometry"]]
        elif el.get("type") == "relation":
            parts = [m["geometry"] for m in el.get("members", [])
                     if m.get("role") == "outer" and m.get("geometry")]
        for pts in parts:
            coords = [(p["lon"], p["lat"]) for p in pts]
            if len(coords) >= 4 and coords[0] == coords[-1]:
                g = Polygon(coords).buffer(0)
                if not g.is_empty:
                    geoms.append(g)
                    rows.append({"type": kind, "name": tags.get("name", "")})
    return (shapely.union_all(geoms) if geoms else Polygon()), rows


def screen(poly_ll: Polygon, us: bool, wetlands=True, flood=True, sfha_only=True) -> dict:
    """Run available screens for a site polygon. Returns geometries clipped to the site."""
    out = {"wetlands": Polygon(), "flood": Polygon(), "wetland_rows": [], "flood_rows": [],
           "ran": [], "failed": []}
    b = poly_ll.bounds
    if wetlands:
        srcs = [("USFWS NWI", nwi_wetlands)] if us else []
        srcs.append(("OSM wetlands/water", osm_wetlands_water))
        for name, fn in srcs:
            try:
                g, rows = fn(b)
                out["wetlands"], out["wetland_rows"] = g.intersection(poly_ll).buffer(0), rows
                out["ran"].append(name)
                break
            except Exception as exc:  # noqa: BLE001
                out["failed"].append(f"{name}: {str(exc)[:120]}")
    if flood and us:
        try:
            g, rows = fema_flood(b, sfha_only)
            out["flood"], out["flood_rows"] = g.intersection(poly_ll).buffer(0), rows
            out["ran"].append("FEMA NFHL")
        except Exception as exc:  # noqa: BLE001
            out["failed"].append(f"FEMA NFHL: {str(exc)[:120]}")
    elif flood:
        out["failed"].append("Flood zones: no global open dataset wired in yet (US only)")
    return out


def is_us(lat: float, lon: float) -> bool:
    """Rough CONUS/AK/HI/PR bounding boxes (good enough to pick data sources)."""
    boxes = [(24.0, -125.0, 49.6, -66.5), (51.0, -180.0, 71.6, -129.0),
             (18.8, -161.0, 22.4, -154.5), (17.8, -67.4, 18.6, -65.2)]
    return any(a <= lat <= c and b <= lon <= d for a, b, c, d in boxes)
