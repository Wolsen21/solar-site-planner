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
from shapely.geometry import LineString, MultiLineString, MultiPolygon, Point, Polygon, box, mapping
from shapely import affinity
from shapely.ops import nearest_points, transform

from . import engineering as eng_mod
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

    @staticmethod
    def _apply(tr, geom):
        def f(xy):
            x, y = tr.transform(xy[:, 0], xy[:, 1])
            return np.column_stack([x, y])
        return shapely.transform(geom, f)

    def fwd(self, geom):
        return self._apply(self.to_m, geom)

    def inv(self, geom):
        return self._apply(self.to_ll, geom)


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
    detailed: bool = True              # engineering objects: trackers, roads, power blocks, yard, gen-tie
    road_width_m: float = 6.0
    spine_spacing_m: float = 320.0
    max_axis_slope_pct: float = 10.0
    inverter_mwac: float = 4.0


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
    eng: dict | None = None            # engineering objects in lon/lat (see core.engineering)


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
                steep_m=None, exclusions_m: dict | None = None, terrain_res=None) -> LayoutResult:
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
    ko = None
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
    ep = eng_mod.EngParams(tracker=tracker, road_width_m=params.road_width_m,
                           spine_spacing_m=params.spine_spacing_m,
                           max_axis_slope_pct=params.max_axis_slope_pct,
                           inverter_mwac=params.inverter_mwac, dc_ac_ratio=params.dc_ac_ratio,
                           module_w=params.module_w)
    elev_fn = None
    if terrain_res is not None and getattr(terrain_res, "ok", False):
        def elev_fn(x, y):
            lon, lat_ = proj.to_ll.transform(np.asarray(x), np.asarray(y))
            return terrain_res.elevation_at(lon, lat_)
    road_lines: list = []
    units: list[dict] = []
    dropped_units: list[dict] = []

    def _fill(area, az):
        """Rows (and, in detailed mode, roads + whole trackers) on one area at heading az."""
        bearing = _row_bearing(tracker, float(az))
        if not params.detailed:
            rows = _scan_rows(area, bearing, pitch, collector_w, params.min_row_m)
            mods = int(sum(r.length for r in rows) * mods_per_m * params.packing_factor)
            return rows, mods, [], []
        lines, road_poly = eng_mod.road_network(area, bearing, ep)
        rows = _scan_rows(area.difference(road_poly) if not road_poly.is_empty else area,
                          bearing, pitch, collector_w, params.min_row_m)
        us = eng_mod.place_units(rows, ep)
        us, dr = eng_mod.axis_slope_filter(us, elev_fn, ep)
        return [u["geom"] for u in us], sum(u["modules"] for u in us), lines, (us, dr)

    def _block(name, drawn, area, az, auto):
        rows, mods, lines, ud = _fill(area, az)
        road_lines.extend(lines)
        if ud:
            base = 1 + max((u["belt"] for u in units + dropped_units), default=0)
            for u in ud[0] + ud[1]:
                u["block_name"] = name
                u["belt"] = base + u.get("row", 0)
            units.extend(ud[0])
            dropped_units.extend(ud[1])
        return rows, {"name": name, "azimuth_deg": float(az), "auto": auto,
                      "drawn_acres": acres(drawn), "usable_acres": acres(area),
                      "rows": len(rows), "row_length_km": sum(r.length for r in rows) / 1000,
                      "modules": mods, "mwdc": mods * params.module_w / 1e6,
                      "orientation_factor": orientation_factor(tracker, float(az), lat),
                      "polygon_lonlat": ([list(p) for p in proj.inv(drawn).exterior.coords]
                                         if isinstance(drawn, Polygon) and drawn is not buildable else None)}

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
            trimmed = acres(drawn) - acres(area)
            if acres(drawn) > 0 and trimmed > 0.10 * acres(drawn):
                layout_notes.append(f"{name}: {trimmed:,.1f} of {acres(drawn):,.1f} ac falls on setback / "
                                    "excluded ground (slope, wetlands, flood, keep-out, BESS) and was trimmed.")
            brows, info = _block(name, drawn, area, az, auto)
            blocks_out.append(info)
            rows_m.extend(brows)
    else:
        az = params.azimuth_deg
        auto = az is None or (isinstance(az, float) and math.isnan(az))
        if auto:
            az = default_azimuth(tracker, lat)
        rows_m, info = _block("Whole site", buildable, buildable, az, False)
        blocks_out.append(info)

    if params.detailed:
        modules_full = sum(u["modules"] for u in units)
    else:
        modules_full = int(sum(r.length for r in rows_m) * mods_per_m * params.packing_factor)
    mwdc_full = modules_full * params.module_w / 1e6

    # optional cap: keep rows / trackers closest to the pad until target reached
    if params.target_mwac and params.target_mwac > 0 and mwdc_full > 0:
        target_dc = params.target_mwac * params.dc_ac_ratio
        if target_dc < mwdc_full:
            ref = pad.centroid if pad is not None else buildable.centroid
            if params.detailed:
                units.sort(key=lambda u: u["geom"].distance(ref))
                kept, acc = [], 0.0
                for u in units:
                    if acc >= target_dc:
                        break
                    kept.append(u)
                    acc += u["modules"] * params.module_w / 1e6
                units = kept
                rows_m = [u["geom"] for u in units]
                modules_full = sum(u["modules"] for u in units)
            else:
                rows_m.sort(key=lambda r: r.distance(ref))
                kept, acc = [], 0.0
                for r in rows_m:
                    if acc >= target_dc:
                        break
                    kept.append(r)
                    acc += r.length * mods_per_m * params.packing_factor * params.module_w / 1e6
                rows_m = kept
                modules_full = int(sum(r.length for r in rows_m) * mods_per_m * params.packing_factor)
            mwdc_full = modules_full * params.module_w / 1e6
    total_len = sum(r.length for r in rows_m)

    mwdc = mwdc_full
    mwac = mwdc / params.dc_ac_ratio if params.dc_ac_ratio else mwdc
    used_ac = 0.0
    if rows_m:
        used_ac = acres(shapely.union_all([r.buffer(pitch / 2, cap_style="flat") for r in rows_m])
                        .intersection(site_m))
    buildable_ac = acres(buildable)

    rows_ll = [[list(p) for p in proj.inv(r).coords] for r in rows_m]
    eng = _engineering(params, ep, proj, units, dropped_units, road_lines, pad, ko,
                       exclusions_m or {}, steep_m, mwh, site_m, collector_w) if params.detailed else None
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
        "detailed": bool(params.detailed),
        "quantities": (eng or {}).get("quantities", {}),
    }
    if eng:
        layout_notes.extend(eng.pop("notes", []))
    return LayoutResult(
        rows_ll=rows_ll,
        buildable_ll=proj.inv(buildable) if not buildable.is_empty else None,
        excluded_ll=proj.inv(excluded) if not excluded.is_empty else None,
        bess_ll=proj.inv(pad) if pad is not None else None,
        bess_center=tuple(proj.inv(pad.centroid).coords[0]) if pad is not None else None,
        stats=stats,
        eng=eng,
    )


def _engineering(params, ep, proj, units, dropped, road_lines, pad, ko, exclusions_m, steep_m,
                 mwh, site_m, collector_w=2.4) -> dict:
    """Power blocks, BESS yard, substation, access road, routed gen-tie, fence, quantities."""
    notes = []
    blocks = eng_mod.power_blocks(units, road_lines, ep)
    yard = eng_mod.bess_yard(pad, mwh, params.bess_mw if params.bess_enabled else 0.0, ep) if pad is not None else None
    sub = (yard or {}).get("substation") or pad
    sub_pt = sub.centroid if sub is not None else None
    access = None
    if sub_pt is not None and road_lines:
        roads_ml = MultiLineString(road_lines)
        q = nearest_points(roads_ml, sub_pt)[0]
        if q.distance(sub_pt) > 1:
            access = LineString([sub_pt, q])
    gentie, gentie_straight = None, None
    if sub_pt is not None and params.poi_lonlat:
        end = Point(*proj.to_m.transform(*params.poi_lonlat))
        gentie_straight = sub_pt.distance(end)
        pens = []
        for label, (g, buf) in exclusions_m.items():
            if g is not None and not g.is_empty:
                pens.append((g.buffer(buf) if buf else g, 20.0 if "wet" in label else 8.0))
        if steep_m is not None and not steep_m.is_empty:
            pens.append((steep_m, 4.0))
        try:
            gentie = eng_mod.route_gentie(sub_pt, end, avoid=ko, penalties=pens)
        except Exception:  # noqa: BLE001
            gentie = None
        if gentie is None:
            gentie = LineString([sub_pt, end])
            notes.append("Gen-tie routing found no path around the keep-outs; shown as a straight line.")
    mv_m = sum((abs(b["skid"].x - sub_pt.x) + abs(b["skid"].y - sub_pt.y)) * 1.1 for b in blocks) if sub_pt else 0.0
    road_len = sum(l.length for l in road_lines) + (access.length if access is not None else 0.0)
    fence = eng_mod.fence_line(units, [pad] if pad is not None else [])
    fence_len = sum(g.exterior.length for g in getattr(fence, "geoms", [fence])
                    if isinstance(g, Polygon)) if fence is not None else 0.0
    if dropped:
        notes.append(f"{len(dropped)} tracker/table position(s) dropped: ground grade along the axis above "
                     f"{params.max_axis_slope_pct:.0f}%.")
    if yard and yard["containers_fit"] < yard["containers_needed"]:
        notes.append(f"BESS yard fits {yard['containers_fit']} of {yard['containers_needed']} containers "
                     f"({yard['mwh_fit']:,.0f} of {mwh:,.0f} MWh): enlarge or move the yard.")
    ll = lambda g: [[round(x, 7), round(y, 7)] for x, y in proj.inv(g).coords]  # noqa: E731

    def pl(g):
        """Polygon -> exterior ring [[lon, lat], ...] (largest part for a MultiPolygon)."""
        if g is None or g.is_empty:
            return None
        if not isinstance(g, Polygon):
            g = max(getattr(g, "geoms", [g]), key=lambda x: x.area)
        return ll(g.exterior)

    half_w = collector_w / 2
    q = {
        "units": len(units), "unit_label": "trackers" if ep.tracker else "tables",
        "modules": int(sum(u["modules"] for u in units)),
        "piles": int(sum(eng_mod.pile_count(u, ep) for u in units)),
        "dropped_units_slope": len(dropped),
        "power_blocks": len(blocks), "inverter_mwac": ep.inverter_mwac,
        "road_km": road_len / 1000, "road_acres": road_len * ep.road_width_m / 4046.86,
        "fence_km": fence_len / 1000,
        "dc_cable_km": sum(b["dc_cable_m"] for b in blocks) / 1000,
        "mv_cable_km": mv_m / 1000,
        "bess_containers": (yard or {}).get("containers_fit", 0),
        "bess_pcs": len((yard or {}).get("pcs", [])),
        "gentie_mi_routed": gentie.length / 1609.344 if gentie is not None else None,
        "gentie_mi_straight": gentie_straight / 1609.344 if gentie_straight else None,
    }
    fences = [g for g in getattr(fence, "geoms", [fence]) if isinstance(g, Polygon)] if fence is not None else []
    # belts: a continuous run of trackers / tables on one row segment (the editor's unit of selection)
    by_belt: dict = {}
    for u in units:
        by_belt.setdefault(u.get("belt"), []).append(u)
    belts = []
    for bid, us in sorted(by_belt.items(), key=lambda kv: (kv[0] is None, kv[0] or 0)):
        pts = [c for u in us for c in (u["geom"].coords[0], u["geom"].coords[-1])]
        ax = LineString([pts[0], pts[-1]]) if len(us) > 1 else us[0]["geom"]
        ends = sorted(pts, key=lambda c: (c[0] - pts[0][0]) * (ax.coords[-1][0] - ax.coords[0][0])
                      + (c[1] - pts[0][1]) * (ax.coords[-1][1] - ax.coords[0][1]))
        line = LineString([ends[0], ends[-1]])
        belts.append({"id": bid, "block": us[0].get("block_name"), "units": len(us),
                      "modules": int(sum(u["modules"] for u in us)),
                      "mwdc": sum(u["modules"] for u in us) * ep.module_w / 1e6,
                      "length_m": round(line.length, 1), "line_lonlat": ll(line),
                      "polygon_lonlat": pl(line.buffer(half_w, cap_style="flat"))})
    # JSON-serialisable, lon/lat everywhere (also the contract for the interactive map editor)
    return {
        "belts": belts,
        "trackers": [{"id": i + 1, "block": u.get("block_name"), "belt": u.get("belt"),
                      "power_block": (u["block"] + 1) if u.get("block") is not None else None,
                      "modules": int(u["modules"]), "length_m": round(float(u["length_m"]), 2),
                      "line_lonlat": ll(u["geom"]),
                      "polygon_lonlat": pl(u["geom"].buffer(half_w, cap_style="flat"))}
                     for i, u in enumerate(units)],
        "power_blocks": [{"id": b["id"], "mwdc": b["mwdc"], "mwac": ep.inverter_mwac, "units": b["units"],
                          "inverter_lonlat": list(proj.inv(b["skid"]).coords[0]),
                          "polygon_lonlat": pl(b["hull"])} for b in blocks],
        "roads": [{"line_lonlat": ll(l), "width_m": ep.road_width_m, "kind": "internal"} for l in road_lines]
                 + ([{"line_lonlat": ll(access), "width_m": ep.road_width_m, "kind": "access"}]
                    if access is not None else []),
        "substation": ({"polygon_lonlat": pl(sub), "acres": ep.substation_acres}
                       if (yard and yard.get("substation") is not None) else None),
        "bess": ([{"kind": "container", "mwh": ep.container_mwh, "polygon_lonlat": pl(g)}
                  for g in (yard or {}).get("containers", [])]
                 + [{"kind": "pcs", "polygon_lonlat": pl(g)} for g in (yard or {}).get("pcs", [])]),
        "gentie": ({"line_lonlat": ll(gentie), "kv": None,
                    "miles": q["gentie_mi_routed"], "straight_miles": q["gentie_mi_straight"]}
                   if gentie is not None else None),
        "fence": {"polygons_lonlat": [ll(g.exterior) for g in fences]} if fences else None,
        "dropped": [{"line_lonlat": ll(u["geom"]), "modules": int(u["modules"])} for u in dropped],
        "quantities": q,
        "notes": notes,
    }


def layout_objects(e: dict | None) -> dict | None:
    """Compact engineering objects for reports (roads, yard, substation, gen-tie, skids; no trackers)."""
    if not e:
        return None
    return {"roads": e["roads"], "bess": e["bess"], "substation": e["substation"], "gentie": e["gentie"],
            "skids": [b["inverter_lonlat"] for b in e["power_blocks"]]}


def geojson(geom) -> dict | None:
    return mapping(geom) if geom is not None and not geom.is_empty else None
