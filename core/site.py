"""Site geometry, buildable-area screening and PV row layout.

All geometry work happens in a local UTM projection (metres); results are returned in
lon/lat for the map. Layout is a screening-level "fill the buildable area with rows" model:

* Single-axis tracker: rows run north-south, 1-in-portrait (1P), pitch = module length / GCR.
* Fixed tilt: rows run east-west, 2-in-portrait (2P), pitch = 2 x module length / GCR,
  facing south.
* Steep pixels (slope > limit) are removed from the buildable area, as are north-facing
  slopes above a lower limit for fixed tilt (they shade and lose yield).
* A packing factor (default 88%) knocks out row length for roads, inverter pads and gaps.
* Optional user placement: array blocks (each with its own row heading, or "auto" = the
  heading that fits the most row length), a user-drawn BESS yard and keep-out zones. Blocks
  are clipped to the buildable area (setbacks, slope, wetlands, flood, keep-outs).

Row heading convention (``azimuth``): tracker = bearing of the torque tube, 0 = north-south;
fixed tilt = the direction the modules face, 180 = due south (rows run perpendicular).
"""
from __future__ import annotations

import math
from dataclasses import dataclass, field

import numpy as np
import shapely
from pyproj import CRS, Transformer
from shapely.geometry import LineString, MultiPolygon, Point, Polygon, box, mapping
from shapely import affinity
from shapely.ops import nearest_points, transform

from . import terrain

M2_PER_ACRE = 4046.8564224
MI_PER_M = 1 / 1609.344


# ----------------------------------------------------------------------------------- geometry
@dataclass
class Projector:
    to_m: Transformer
    to_ll: Transformer

    @classmethod
    def for_point(cls, lon: float, lat: float) -> "Projector":
        zone = int((lon + 180) // 6) + 1
        epsg = (32600 if lat >= 0 else 32700) + zone
        utm = CRS.from_epsg(epsg)
        return cls(Transformer.from_crs(4326, utm, always_xy=True),
                   Transformer.from_crs(utm, 4326, always_xy=True))

    def fwd(self, geom):
        return transform(self.to_m.transform, geom)

    def inv(self, geom):
        return transform(self.to_ll.transform, geom)


def polygon_from_lonlat(coords) -> Polygon:
    poly = Polygon([(float(x), float(y)) for x, y in coords])
    if not poly.is_valid:
        poly = poly.buffer(0)
        if isinstance(poly, MultiPolygon):
            poly = max(poly.geoms, key=lambda g: g.area)
    return poly


def acres(geom_m) -> float:
    return geom_m.area / M2_PER_ACRE


def _as_polys(geom):
    if geom.is_empty:
        return []
    if isinstance(geom, Polygon):
        return [geom]
    if isinstance(geom, MultiPolygon):
        return list(geom.geoms)
    return [g for g in getattr(geom, "geoms", []) if isinstance(g, Polygon)]


# ----------------------------------------------------------------------------------- terrain
@dataclass
class TerrainResult:
    ok: bool
    message: str
    mean_slope_pct: float = float("nan")
    p95_slope_pct: float = float("nan")
    max_slope_pct: float = float("nan")
    elev_mean_m: float = float("nan")
    elev_min_m: float = float("nan")
    elev_max_m: float = float("nan")
    steep_m: object = None              # shapely geometry (metres) of excluded steep area
    slope_hist: dict = field(default_factory=dict)
    raster: dict = field(default_factory=dict)   # for map overlay: bounds + RGBA image
    dem: object = None                           # terrain.DEM, kept for 3D view sampling

    def elevation_at(self, lon, lat):
        """Bilinear elevation (m) at lon/lat arrays; NaN-safe fallback to the site mean."""
        lon = np.atleast_1d(np.asarray(lon, dtype=float))
        lat = np.atleast_1d(np.asarray(lat, dtype=float))
        if self.dem is None:
            return np.full(lon.shape, self.elev_mean_m if self.elev_mean_m == self.elev_mean_m else 0.0)
        c, r = self.dem.lonlat_to_pixel(lon, lat)
        e = self.dem.elev
        c = np.clip(c, 0, e.shape[1] - 1.001)
        r = np.clip(r, 0, e.shape[0] - 1.001)
        c0, r0 = np.floor(c).astype(int), np.floor(r).astype(int)
        fc, fr = c - c0, r - r0
        return (e[r0, c0] * (1 - fc) * (1 - fr) + e[r0, c0 + 1] * fc * (1 - fr)
                + e[r0 + 1, c0] * (1 - fc) * fr + e[r0 + 1, c0 + 1] * fc * fr)


def analyze_terrain(poly_ll: Polygon, proj: Projector, slope_limit_pct: float,
                    north_slope_limit_pct: float | None = None) -> TerrainResult:
    """Fetch DEM, compute slope inside polygon, and vectorise the excluded (too steep) area."""
    try:
        dem = terrain.fetch_dem(poly_ll.bounds)
    except Exception as exc:  # network etc.
        return TerrainResult(False, f"Terrain tiles unavailable ({exc}); slope screening skipped.")
    slope, aspect = terrain.slope_aspect(dem)
    rows, cols = np.indices(slope.shape)
    lon, lat = dem.pixel_lonlat(cols, rows)
    inside = shapely.contains_xy(poly_ll, lon, lat)
    if inside.sum() < 4:
        return TerrainResult(False, "Polygon too small for the DEM resolution.")
    s_in = slope[inside]
    e_in = dem.elev[inside]
    steep = inside & (slope > slope_limit_pct)
    if north_slope_limit_pct is not None:
        north = (aspect > 270) | (aspect < 90)
        steep |= inside & north & (slope > north_slope_limit_pct)

    # vectorise excluded pixels as projected squares (pixel footprint in metres)
    steep_geom = Polygon()
    if steep.any():
        sx, sy = proj.to_m.transform(lon[steep], lat[steep])
        h = dem.pixel_m / 2 * 1.01
        boxes = shapely.box(np.asarray(sx) - h, np.asarray(sy) - h,
                            np.asarray(sx) + h, np.asarray(sy) + h)
        steep_geom = shapely.union_all(boxes).buffer(0)

    # RGBA overlay: green flat -> yellow -> red steep, transparent outside polygon
    r0, r1 = np.where(inside.any(axis=1))[0][[0, -1]]
    c0, c1 = np.where(inside.any(axis=0))[0][[0, -1]]
    sub = slope[r0:r1 + 1, c0:c1 + 1]
    ins = inside[r0:r1 + 1, c0:c1 + 1]
    t = np.clip(sub / max(slope_limit_pct, 0.1), 0, 1.5) / 1.5
    rgba = np.zeros(sub.shape + (4,), dtype=np.uint8)
    rgba[..., 0] = (255 * np.clip(2 * t, 0, 1)).astype(np.uint8)
    rgba[..., 1] = (255 * np.clip(2 - 2 * t, 0, 1)).astype(np.uint8)
    rgba[..., 3] = np.where(ins, 150, 0)
    rgba[steep[r0:r1 + 1, c0:c1 + 1]] = (200, 0, 0, 200)
    lon_a, lat_a = dem.pixel_lonlat(np.array([c0 - 0.5, c1 + 0.5]), np.array([r0 - 0.5, r1 + 0.5]))
    bins = [0, 2, 5, 8, 10, 15, 20, 1e9]
    hist, _ = np.histogram(s_in, bins=bins)
    labels = ["0-2%", "2-5%", "5-8%", "8-10%", "10-15%", "15-20%", ">20%"]
    return TerrainResult(
        ok=True,
        message=f"DEM zoom {dem.z}, ~{dem.pixel_m:.1f} m pixels, {inside.sum():,} samples in site",
        mean_slope_pct=float(s_in.mean()), p95_slope_pct=float(np.percentile(s_in, 95)),
        max_slope_pct=float(s_in.max()), elev_mean_m=float(e_in.mean()),
        elev_min_m=float(e_in.min()), elev_max_m=float(e_in.max()),
        steep_m=steep_geom,
        slope_hist={l: float(h) / inside.sum() * 100 for l, h in zip(labels, hist)},
        raster={"image": rgba, "bounds": [[float(lat_a[1]), float(lon_a[0])],
                                          [float(lat_a[0]), float(lon_a[1])]]},
        dem=dem,
    )


# ----------------------------------------------------------------------------------- layout
MODULE_LENGTH_M = 2.38     # long side of a ~600 W bifacial module
MODULE_WIDTH_M = 1.134
MODULE_GAP_M = 0.02


@dataclass
class LayoutParams:
    technology: str = "Single-axis tracker"
    gcr: float = 0.35
    tilt_deg: float = 25.0             # fixed tilt only
    module_w: int = 600
    dc_ac_ratio: float = 1.30
    setback_m: float = 30.0
    packing_factor: float = 0.88       # roads, inverter pads, row-end gaps
    min_row_m: float = 40.0            # drop row fragments shorter than this
    target_mwac: float = 0.0           # 0 = fill the site
    bess_enabled: bool = True
    bess_mw: float = 0.0
    bess_mwh: float = 0.0
    bess_lonlat: tuple | None = None   # user-placed BESS location, else auto
    poi_lonlat: tuple | None = None    # interconnection point to site BESS/substation near
    azimuth_deg: float | None = None   # site-wide row heading (None = 0 tracker / 180 fixed)
    blocks: list | None = None         # [{"name", "polygon_lonlat", "azimuth_deg" | None = auto}]
    bess_polygon_lonlat: list | None = None   # user-drawn BESS / substation yard
    keepouts_lonlat: list | None = None       # user-drawn keep-out polygons


TRACKER_AZ_RANGE = range(-30, 31, 5)        # auto-heading search, tracker axis bearings
FIXED_AZ_RANGE = range(150, 211, 5)         # auto-heading search, fixed-tilt facing azimuths


def default_azimuth(tracker: bool, lat: float = 1.0) -> float:
    return 0.0 if tracker else (180.0 if lat >= 0 else 0.0)


def orientation_factor(tracker: bool, azimuth: float, lat: float = 1.0) -> float:
    """Screening energy factor for a row heading off the ideal (quadratic in the deviation):
    fixed tilt ~ -2.4% at 20 deg off south, tracker ~ -1% at 20 deg off north-south."""
    ideal = default_azimuth(tracker, lat)
    dev = (azimuth - ideal + 180) % 360 - 180
    if tracker:
        dev = (dev + 90) % 180 - 90              # an axis has no direction
        return max(0.0, 1 - 0.000025 * dev ** 2)
    return max(0.0, 1 - 0.00006 * dev ** 2)


def _row_bearing(tracker: bool, azimuth: float) -> float:
    return azimuth if tracker else azimuth - 90.0


def _scan_rows(area, bearing: float, pitch: float, collector_w: float, min_row_m: float) -> list:
    """Fill ``area`` (metres) with parallel rows at ``bearing`` (deg clockwise from north)."""
    if area is None or area.is_empty:
        return []
    c = area.centroid
    # rotating CCW by the bearing turns rows of that bearing into vertical lines
    rot = affinity.rotate(area, bearing, origin=c)
    fit = rot.buffer(-collector_w / 2)
    if fit.is_empty:
        return []
    minx, miny, maxx, maxy = fit.bounds
    out = []
    for x in np.arange(minx + pitch / 2, maxx, pitch):
        seg = LineString([(x, miny - 1), (x, maxy + 1)]).intersection(fit)
        for g in getattr(seg, "geoms", [seg]):
            if isinstance(g, LineString) and g.length >= min_row_m:
                out.append(affinity.rotate(g, -bearing, origin=c))
    return out


def best_azimuth(area, tracker: bool, pitch: float, collector_w: float, min_row_m: float,
                 lat: float = 1.0) -> float:
    """Heading that maximises energy-weighted row length on ``area``."""
    rng = TRACKER_AZ_RANGE if tracker else FIXED_AZ_RANGE
    if lat < 0 and not tracker:
        rng = [a - 180 for a in rng]
    best = default_azimuth(tracker, lat)
    best_v = sum(r.length for r in _scan_rows(area, _row_bearing(tracker, best), pitch, collector_w,
                                              min_row_m))
    for az in rng:
        rows = _scan_rows(area, _row_bearing(tracker, az), pitch, collector_w, min_row_m)
        v = sum(r.length for r in rows) * orientation_factor(tracker, az, lat)
        if v > best_v * 1.002:                   # prefer the default on near-ties
            best, best_v = float(az), v
    return best


@dataclass
class LayoutResult:
    rows_ll: list                      # list of [[lon,lat],[lon,lat]]
    buildable_ll: object
    excluded_ll: object
    bess_ll: object
    bess_center: tuple | None
    stats: dict


def bess_footprint_acres(mwh: float) -> float:
    """~0.012 acre/MWh for containerised LFP incl. spacing, + 1.5 ac for project substation."""
    return (mwh * 0.012 + 1.5) if mwh > 0 else 1.5


def _place_bess(buildable_m, side_m: float, anchor_m: Point | None):
    """Square pad inside buildable area, as close as possible to anchor (POI or user point)."""
    if buildable_m.is_empty:
        return None
    target = anchor_m or buildable_m.centroid
    # candidate centres: points of an inner-buffered area (so the square fits), nearest to target
    inner = buildable_m.buffer(-side_m / 2 * 1.05)
    if inner.is_empty:
        inner = buildable_m
    if inner.contains(target):
        c = target
    else:
        c = nearest_points(inner, target)[0]
    return box(c.x - side_m / 2, c.y - side_m / 2, c.x + side_m / 2, c.y + side_m / 2)


def layout_rows(poly_ll: Polygon, proj: Projector, params: LayoutParams,
                steep_m=None, exclusions_m: dict | None = None) -> LayoutResult:
    """exclusions_m: optional {label: (geometry_in_metres, buffer_m)} e.g. wetlands, flood."""
    site_m = proj.fwd(poly_ll)
    gross_ac = acres(site_m)
    inner = site_m.buffer(-params.setback_m) if params.setback_m > 0 else site_m
    setback_ac = gross_ac - acres(inner)
    steep_m = steep_m if steep_m is not None and not steep_m.is_empty else Polygon()
    steep_in = inner.intersection(steep_m) if not steep_m.is_empty else Polygon()
    buildable = inner.difference(steep_m.buffer(2)) if not steep_m.is_empty else inner
    buildable = buildable.buffer(0)
    env_acres = {}
    for label, (g, buf) in (exclusions_m or {}).items():
        if g is None or g.is_empty:
            env_acres[label] = 0.0
            continue
        gb = g.buffer(buf) if buf else g
        env_acres[label] = acres(buildable.intersection(gb))
        buildable = buildable.difference(gb).buffer(0)

    keep_ac = 0.0
    if params.keepouts_lonlat:
        ko = shapely.union_all([proj.fwd(polygon_from_lonlat(k)) for k in params.keepouts_lonlat
                                if k and len(k) >= 3]).buffer(0)
        keep_ac = acres(buildable.intersection(ko))
        buildable = buildable.difference(ko).buffer(0)
    env_acres["keep-out (user)"] = keep_ac
    layout_notes: list[str] = []

    # BESS + project substation pad (always place a substation pad; BESS adds to it)
    mwh = params.bess_mwh if params.bess_enabled else 0.0
    pad_ac = bess_footprint_acres(mwh)
    side = math.sqrt(pad_ac * M2_PER_ACRE)
    if params.bess_polygon_lonlat and len(params.bess_polygon_lonlat) >= 3:
        drawn = proj.fwd(polygon_from_lonlat(params.bess_polygon_lonlat))
        pad = drawn.intersection(site_m).buffer(0)
        if pad.is_empty:
            pad = None
            layout_notes.append("The drawn BESS yard is outside the parcel; it was ignored.")
        else:
            lost = acres(drawn) - acres(pad.intersection(buildable))
            if lost > 0.05 * acres(drawn):
                layout_notes.append(f"{lost:,.1f} ac of the drawn BESS yard sits on setback / excluded "
                                    "ground; check the location.")
            if acres(pad) < 0.9 * pad_ac:
                layout_notes.append(f"BESS yard is {acres(pad):,.1f} ac; about {pad_ac:,.1f} ac is needed "
                                    f"for {mwh:,.0f} MWh plus the project substation.")
            pad_ac = acres(pad)
    else:
        anchor = None
        if params.bess_lonlat:
            anchor = Point(*proj.to_m.transform(*params.bess_lonlat))
        elif params.poi_lonlat:
            anchor = Point(*proj.to_m.transform(*params.poi_lonlat))
        pad = _place_bess(buildable, side, anchor)
    if pad is not None:
        buildable = buildable.difference(pad.buffer(10)).buffer(0)

    tracker = params.technology.lower().startswith("single")
    if tracker:
        collector_w = MODULE_LENGTH_M                     # 1P
        mods_per_m = 1 / (MODULE_WIDTH_M + MODULE_GAP_M)
    else:
        collector_w = 2 * MODULE_LENGTH_M                 # 2P
        mods_per_m = 2 / (MODULE_WIDTH_M + MODULE_GAP_M)
    pitch = collector_w / max(params.gcr, 0.05)

    lat = poly_ll.centroid.y
    rows_m: list[LineString] = []
    blocks_out: list[dict] = []
    if params.blocks:
        for i, b in enumerate(params.blocks):
            coords = b.get("polygon_lonlat")
            if not coords or len(coords) < 3:
                continue
            name = b.get("name") or f"Block {i + 1}"
            drawn = proj.fwd(polygon_from_lonlat(coords))
            area = drawn.intersection(buildable).buffer(0)
            az = b.get("azimuth_deg")
            auto = az is None or (isinstance(az, float) and math.isnan(az))
            if auto:
                az = best_azimuth(area, tracker, pitch, collector_w, params.min_row_m, lat)
            brows = _scan_rows(area, _row_bearing(tracker, float(az)), pitch, collector_w, params.min_row_m)
            blen = sum(r.length for r in brows)
            bmods = int(blen * mods_per_m * params.packing_factor)
            trimmed = acres(drawn) - acres(area)
            if acres(drawn) > 0 and trimmed > 0.10 * acres(drawn):
                layout_notes.append(f"{name}: {trimmed:,.1f} of {acres(drawn):,.1f} ac falls on setback / "
                                    "excluded ground (slope, wetlands, flood, keep-out, BESS) and was trimmed.")
            blocks_out.append({"name": name, "azimuth_deg": float(az), "auto": auto,
                               "drawn_acres": acres(drawn), "usable_acres": acres(area),
                               "rows": len(brows), "row_length_km": blen / 1000, "modules": bmods,
                               "mwdc": bmods * params.module_w / 1e6,
                               "orientation_factor": orientation_factor(tracker, float(az), lat),
                               "polygon_lonlat": [list(p) for p in proj.inv(drawn).exterior.coords]})
            rows_m.extend(brows)
    else:
        az = params.azimuth_deg
        auto = az is None or (isinstance(az, float) and math.isnan(az))
        if auto:
            az = default_azimuth(tracker, lat)
        rows_m = _scan_rows(buildable, _row_bearing(tracker, float(az)), pitch, collector_w, params.min_row_m)
        blen = sum(r.length for r in rows_m)
        blocks_out.append({"name": "Whole site", "azimuth_deg": float(az), "auto": False,
                           "drawn_acres": acres(buildable), "usable_acres": acres(buildable),
                           "rows": len(rows_m), "row_length_km": blen / 1000,
                           "modules": int(blen * mods_per_m * params.packing_factor),
                           "mwdc": int(blen * mods_per_m * params.packing_factor) * params.module_w / 1e6,
                           "orientation_factor": orientation_factor(tracker, float(az), lat),
                           "polygon_lonlat": None})

    total_len = sum(r.length for r in rows_m)
    modules_full = int(total_len * mods_per_m * params.packing_factor)
    mwdc_full = modules_full * params.module_w / 1e6

    # optional cap: keep rows closest to the pad until target reached
    if params.target_mwac and params.target_mwac > 0 and mwdc_full > 0:
        target_dc = params.target_mwac * params.dc_ac_ratio
        if target_dc < mwdc_full:
            ref = pad.centroid if pad is not None else buildable.centroid
            rows_m.sort(key=lambda r: r.distance(ref))
            kept, acc = [], 0.0
            for r in rows_m:
                if acc >= target_dc:
                    break
                kept.append(r)
                acc += r.length * mods_per_m * params.packing_factor * params.module_w / 1e6
            rows_m = kept
            total_len = sum(r.length for r in rows_m)
            modules_full = int(total_len * mods_per_m * params.packing_factor)
            mwdc_full = modules_full * params.module_w / 1e6

    mwdc = mwdc_full
    mwac = mwdc / params.dc_ac_ratio if params.dc_ac_ratio else mwdc
    used_ac = 0.0
    if rows_m:
        used_ac = acres(shapely.union_all([r.buffer(pitch / 2, cap_style="flat") for r in rows_m])
                        .intersection(site_m))
    buildable_ac = acres(buildable)

    rows_ll = [[list(p) for p in proj.inv(r).coords] for r in rows_m]
    excluded = site_m.difference(buildable).buffer(0)
    stats = {
        "gross_acres": gross_ac,
        "setback_acres": setback_ac,
        "excluded_steep_acres": acres(steep_in) if not steep_in.is_empty else 0.0,
        "excluded_env_acres": env_acres,
        "buildable_acres": buildable_ac,
        "array_acres": used_ac,
        "bess_pad_acres": pad_ac if pad is not None else 0.0,
        "technology": params.technology,
        "gcr": params.gcr,
        "row_pitch_m": pitch,
        "collector_width_m": collector_w,
        "tilt_deg": 0.0 if tracker else params.tilt_deg,
        "num_rows": len(rows_m),
        "row_length_km": total_len / 1000,
        "modules": modules_full,
        "module_w": params.module_w,
        "mwdc": mwdc,
        "mwac": mwac,
        "dc_ac_ratio": params.dc_ac_ratio,
        "acres_per_mwdc": gross_ac / mwdc if mwdc else float("nan"),
        "acres_per_mwac": gross_ac / mwac if mwac else float("nan"),
        "rule_of_thumb_mwac": gross_ac / 5.0,
        "blocks": blocks_out,
        "user_blocks": bool(params.blocks),
        # MWdc-weighted energy factor for row headings off the ideal (applied to production)
        "orientation_factor": (sum(b["mwdc"] * b["orientation_factor"] for b in blocks_out)
                               / sum(b["mwdc"] for b in blocks_out)
                               if sum(b["mwdc"] for b in blocks_out) > 0 else 1.0),
        "layout_notes": layout_notes,
    }
    return LayoutResult(
        rows_ll=rows_ll,
        buildable_ll=proj.inv(buildable) if not buildable.is_empty else None,
        excluded_ll=proj.inv(excluded) if not excluded.is_empty else None,
        bess_ll=proj.inv(pad) if pad is not None else None,
        bess_center=tuple(proj.inv(pad.centroid).coords[0]) if pad is not None else None,
        stats=stats,
    )


def geojson(geom) -> dict | None:
    return mapping(geom) if geom is not None and not geom.is_empty else None
