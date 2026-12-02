"""Interactive site editor: a Streamlit custom component on MapLibre GL (bundled, no CDN).

Python side of the contract:

* ``editor_data(...)`` packs the stored design (parcel, array blocks, keep-outs, BESS yard) and the last
  ``LayoutResult`` (rows or engineered trackers, roads, substation, BESS containers, inverters, gen-tie, fence)
  into the JSON the frontend renders.
* ``site_editor(data, key=...)`` renders it and returns the latest edit, or None.
* ``apply_edit(value, proj)`` turns that edit into the stored design: ``{"parcel", "blocks", "keepouts",
  "bess_poly"}`` in the same shapes ``LayoutParams`` takes (``blocks`` = ``[{"name", "polygon_lonlat",
  "azimuth_deg" | None}]``). Brush strokes are buffered into keep-out polygons here with shapely.

The layout engine (core.site.layout_rows) stays the single source of truth; the editor only moves shapes.
"""
from __future__ import annotations

import hashlib
import json
import math
import os

import streamlit.components.v1 as components
from shapely.geometry import LineString, Point, mapping

_FRONTEND = os.path.join(os.path.dirname(os.path.abspath(__file__)), "frontend")
_component = components.declare_component("site_editor", path=_FRONTEND)


# ------------------------------------------------------------------------------------------- helpers
def _ring(coords):
    """Open/closed ring -> list of [lon, lat] floats (closed), or None."""
    if not coords or len(coords) < 3:
        return None
    r = [[round(float(p[0]), 7), round(float(p[1]), 7)] for p in coords]
    if r[0] != r[-1]:
        r.append(list(r[0]))
    return r


def _feat(geom: dict, **props) -> dict:
    return {"type": "Feature", "properties": props, "geometry": geom}


def _poly(ring) -> dict:
    return {"type": "Polygon", "coordinates": [_ring(ring)]}


def _line(coords) -> dict:
    return {"type": "LineString", "coordinates": [[round(float(p[0]), 7), round(float(p[1]), 7)] for p in coords]}


def _box_ll(lon, lat, w_m, h_m):
    kx = 111320 * math.cos(math.radians(lat))
    dx, dy = w_m / 2 / kx, h_m / 2 / 110574
    return [[lon - dx, lat - dy], [lon + dx, lat - dy], [lon + dx, lat + dy], [lon - dx, lat + dy], [lon - dx, lat - dy]]


def _geom_rings(g):
    """shapely (Multi)Polygon in lon/lat -> list of exterior rings."""
    if g is None or g.is_empty:
        return []
    polys = list(g.geoms) if hasattr(g, "geoms") else [g]
    return [[list(p) for p in pp.exterior.coords] for pp in polys if pp.geom_type == "Polygon"]


def row_belts(trackers: list, collector_w: float = 2.4, module_w: float = 600, gap_m: float = 8.0) -> list[dict]:
    """Group engineered trackers into continuous row "belts": trackers end to end on one axis line.

    Fallback for engines without ``eng["belts"]``. Uses the ``belt`` / ``row`` index when trackers carry one (with ``block``), otherwise groups by axis
    bearing + perpendicular offset. Contiguous trackers (gap <= ``gap_m``) form one belt; each belt keeps
    its counts: trackers, modules, MWdc, length and the tracker ids it covers.
    """
    pts = [(t, t.get("line_lonlat")) for t in trackers if t.get("line_lonlat") and len(t["line_lonlat"]) >= 2]
    if not pts:
        return []
    lon0 = sum(l[0][0] for _, l in pts) / len(pts)
    lat0 = sum(l[0][1] for _, l in pts) / len(pts)
    kx, ky = 111320 * math.cos(math.radians(lat0)), 110574.0

    def m(p):
        return ((p[0] - lon0) * kx, (p[1] - lat0) * ky)

    groups: dict = {}
    for t, line in pts:
        a, b = m(line[0]), m(line[-1])
        ang = math.atan2(b[0] - a[0], b[1] - a[1]) % math.pi          # axis direction, 0..pi
        ux, uy = math.sin(ang), math.cos(ang)                          # unit along axis
        off = a[0] * uy - a[1] * ux                                    # perpendicular offset
        s0, s1 = sorted((a[0] * ux + a[1] * uy, b[0] * ux + b[1] * uy))
        if t.get("belt") is not None:
            key = ("belt", t.get("belt"))
        elif t.get("row") is not None:
            key = (t.get("block"), t.get("row"))
        else:
            key = (t.get("block"), round(math.degrees(ang) / 0.5), round(off / 1.0))
        groups.setdefault(key, []).append((s0, s1, off, ux, uy, t))
    belts = []
    for key, items in groups.items():
        items.sort(key=lambda x: x[0])
        runs, cur = [], [items[0]]
        for it in items[1:]:
            if it[0] - max(c[1] for c in cur) <= gap_m:
                cur.append(it)
            else:
                runs.append(cur)
                cur = [it]
        runs.append(cur)
        for run in runs:
            s0, s1 = run[0][0], max(r[1] for r in run)
            off = sum(r[2] for r in run) / len(run)
            ux, uy = run[0][3], run[0][4]
            px, py = uy, -ux                                           # unit perpendicular (off = x*py... )
            # point on axis at along-coordinate s: s*u + off*(uy, -ux)
            ends = [(s * ux + off * uy, s * uy - off * ux) for s in (s0, s1)]
            h = collector_w / 2
            ring_m = [(ends[0][0] + px * h, ends[0][1] + py * h), (ends[1][0] + px * h, ends[1][1] + py * h),
                      (ends[1][0] - px * h, ends[1][1] - py * h), (ends[0][0] - px * h, ends[0][1] - py * h)]
            ring = [[x / kx + lon0, y / ky + lat0] for x, y in ring_m]
            mods = sum(int(r[5].get("modules") or 0) for r in run)
            belts.append({"id": len(belts), "trackers": len(run), "modules": mods,
                          "mwdc": round(mods * module_w / 1e6, 4), "length_m": round(s1 - s0, 1),
                          "block_name": run[0][5].get("block"),
                          "power_blocks": sorted({r[5].get("power_block") for r in run
                                                  if r[5].get("power_block") is not None}, key=str),
                          "tracker_ids": [r[5].get("id") for r in run], "polygon_lonlat": ring})
    return belts


def engineering_features(lay) -> tuple[dict, dict]:
    """(trackers FeatureCollection, other engineering objects FeatureCollection) from a LayoutResult.

    Works with the detailed engine (``lay.eng``) and falls back to plain rows + the BESS pad without it.
    """
    trackers, eng = [], []
    if lay is None:
        return {"type": "FeatureCollection", "features": []}, {"type": "FeatureCollection", "features": []}
    e = getattr(lay, "eng", None) or {}
    module_w = (lay.stats or {}).get("module_w", 600)
    collector_w = (lay.stats or {}).get("collector_width_m", 2.4)
    if e.get("belts"):                       # engine-native belts (continuous row runs between roads)
        pb: dict = {}
        for t in e.get("trackers") or []:
            if t.get("belt") is not None:
                pb.setdefault(t["belt"], []).append(t)
        belts = []
        for b in e["belts"]:
            if not b.get("polygon_lonlat"):
                continue
            ts = pb.get(b.get("id"), [])
            belts.append({"id": b.get("id"), "trackers": b.get("units", len(ts)), "modules": b.get("modules"),
                          "mwdc": b.get("mwdc"), "length_m": b.get("length_m"), "block_name": b.get("block"),
                          "power_blocks": sorted({t.get("power_block") for t in ts
                                                  if t.get("power_block") is not None}, key=str),
                          "tracker_ids": [t.get("id") for t in ts], "polygon_lonlat": b["polygon_lonlat"]})
    else:
        belts = row_belts(e.get("trackers") or [], collector_w, module_w)
    trackers = [_feat(_poly(b["polygon_lonlat"]), **{k: v for k, v in b.items() if k != "polygon_lonlat"})
                for b in belts]
    for r in e.get("roads") or []:
        if r.get("line_lonlat"):
            eng.append(_feat(_line(r["line_lonlat"]), kind="road", width_m=r.get("width_m"), road=r.get("kind")))
    sub = e.get("substation")
    if sub and sub.get("polygon_lonlat"):
        eng.append(_feat(_poly(sub["polygon_lonlat"]), kind="substation", height_m=7, acres=sub.get("acres")))
    for b in e.get("bess") or []:
        if b.get("polygon_lonlat"):
            k = "inverter" if b.get("kind") == "pcs" else "bess"
            eng.append(_feat(_poly(b["polygon_lonlat"]), kind=k, height_m=2.9 if k == "bess" else 2.5, mwh=b.get("mwh")))
    for pb in e.get("power_blocks") or []:
        inv = pb.get("inverter_lonlat")
        if inv:
            eng.append(_feat({"type": "Polygon", "coordinates": [_box_ll(inv[0], inv[1], 6.0, 2.6)]}, kind="inverter",
                             height_m=2.6, power_block=pb.get("id"), mwac=pb.get("mwac")))
    gt = e.get("gentie")
    if gt and gt.get("line_lonlat"):
        eng.append(_feat(_line(gt["line_lonlat"]), kind="gentie", miles=gt.get("miles"), kv=gt.get("kv")))
        eng.append(_feat({"type": "Point", "coordinates": list(gt["line_lonlat"][-1])}, kind="poi"))
    fence = e.get("fence") or {}
    for ring in fence.get("polygons_lonlat") or []:
        eng.append(_feat(_line(ring), kind="fence"))
    for g in _geom_rings(getattr(lay, "bess_ll", None)):
        eng.append(_feat(_poly(g), kind="bess_pad"))
    return ({"type": "FeatureCollection", "features": trackers}, {"type": "FeatureCollection", "features": eng})


def editor_data(parcel, blocks, keepouts, bess_poly, layout=None, *, center=None, zoom=15, image=None,
                view=None, basemap="esri", tracker=True, bess_mw=0.0, bess_mwh=0.0, grid_m=0.0) -> dict:
    """JSON for the frontend. ``center`` = [lon, lat]; ``image`` = {"url": data-url, "bounds": [[w,s],[e,n]]}."""
    stats = layout.stats if layout is not None else {}
    by_name = {b["name"]: b for b in stats.get("blocks", []) if b.get("name")}
    bl = []
    for i, b in enumerate(blocks or []):
        s = by_name.get(b.get("name"), {})
        bl.append({"name": b.get("name") or f"Block {i + 1}", "polygon_lonlat": _ring(b.get("polygon_lonlat")),
                   "azimuth_deg": b.get("azimuth_deg"),
                   "azimuth_used": s.get("azimuth_deg", b.get("azimuth_used")),
                   "stats": {k: s.get(k) for k in ("mwdc", "rows", "usable_acres", "orientation_factor") if k in s}})
    design = {"parcel": _ring(parcel), "blocks": bl, "keepouts": [r for r in (_ring(k) for k in keepouts or []) if r],
              "bess_poly": _ring(bess_poly)}
    if center is None and design["parcel"]:
        pts = design["parcel"][:-1]
        center = [sum(p[0] for p in pts) / len(pts), sum(p[1] for p in pts) / len(pts)]
    trackers, eng = engineering_features(layout)
    excl = getattr(layout, "excluded_ll", None) if layout is not None else None
    hud = {}
    if layout is not None:
        hud = {"mwdc": stats.get("mwdc"), "mwac": stats.get("mwac"),
               "rows": sum(f["properties"]["trackers"] for f in trackers["features"]) or stats.get("num_rows"),
               "belts": len(trackers["features"]),
               "buildable_acres": stats.get("buildable_acres"), "gross_acres": stats.get("gross_acres"),
               "bess_mw": bess_mw, "bess_mwh": bess_mwh}
    data = dict(design, center=center or [0, 0], zoom=zoom, view=view, basemap=basemap, tracker=bool(tracker),
                collector_w_m=stats.get("collector_width_m", 2.4 if tracker else 4.8),
                rows=(layout.rows_ll if layout is not None and not trackers["features"] else []),
                trackers=trackers, eng=eng,
                excluded=mapping(excl) if excl is not None and not excl.is_empty else None,
                stats=hud, image=image, grid_m=grid_m)
    sig = json.dumps([design, hud, len(trackers["features"]), len(data["rows"])], sort_keys=True, default=str)
    data["rev"] = hashlib.sha1(sig.encode()).hexdigest()[:12]
    return data


def site_editor(data: dict, *, height: int = 640, key: str | None = None):
    """Render the editor. Returns the latest edit dict (see module doc) or None."""
    return _component(data=data, height=height, key=key, default=None)


def apply_edit(value: dict, proj=None) -> dict:
    """Edit from the frontend -> stored design. ``proj`` (core.site.Projector) is needed to buffer brush strokes."""
    blocks = []
    for i, b in enumerate(value.get("blocks") or []):
        r = _ring(b.get("polygon_lonlat"))
        if not r:
            continue
        az = b.get("azimuth_deg")
        blocks.append({"name": b.get("name") or f"Block {i + 1}", "polygon_lonlat": r,
                       "azimuth_deg": None if az is None else float(az)})
    keepouts = [r for r in (_ring(k) for k in value.get("keepouts") or []) if r]
    for s in value.get("strokes") or []:
        line = s.get("line_lonlat") or []
        rad = float(s.get("radius_m") or 10)
        if not line:
            continue
        if proj is None:
            from core.site import Projector        # local import keeps the component importable on its own
            proj = Projector.for_point(*line[0])
        g = LineString(line) if len(line) > 1 else Point(line[0])
        poly = proj.fwd(g).buffer(rad, quad_segs=6).simplify(rad / 6)
        for r in _geom_rings(proj.inv(poly)):
            keepouts.append(_ring(r))
    return {"parcel": _ring(value.get("parcel")), "blocks": blocks, "keepouts": keepouts,
            "bess_poly": _ring(value.get("bess_poly"))}


__all__ = ["editor_data", "site_editor", "apply_edit", "engineering_features"]
