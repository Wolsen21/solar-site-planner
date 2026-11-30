"""3D site view with pydeck (deck.gl), no API keys.

* Terrain mesh: deck.gl TerrainLayer fed by the same AWS Terrarium elevation tiles used for
  slope, draped with Esri World Imagery.
* PV rows: one quad per ~40 m table segment, sitting on the sampled terrain. Fixed-tilt
  tables are tilted toward the equator; trackers are drawn at a chosen rotation angle.
* BESS: extruded container blocks on the pad, plus a project substation block.
* Gen-tie: a 3D path on ~25 m poles from the pad to the POI.

Elevations can be exaggerated (vertical_exaggeration) to make flat sites readable.
"""
from __future__ import annotations

import math

import numpy as np
import pydeck as pdk
from shapely.geometry import LineString, Point, box
from shapely.ops import substring

TERRAIN_TILES = "https://s3.amazonaws.com/elevation-tiles-prod/terrarium/{z}/{x}/{y}.png"
IMAGERY = "https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}"
DECODER = {"rScaler": 256, "gScaler": 1, "bScaler": 1 / 256, "offset": -32768}


def _segments(line_m: LineString, seg_len: float):
    n = max(1, int(math.ceil(line_m.length / seg_len)))
    step = line_m.length / n
    for i in range(n):
        yield substring(line_m, i * step, min((i + 1) * step, line_m.length) - 0.5)


def ground_mesh(terr, bounds, exaggeration=1.0, n=90, margin=0.25):
    """Offline ground: grid of quads from the DEM, shaded by slope/aspect (hillshade-like)."""
    if terr is None or terr.dem is None:
        return []
    x0, y0, x1, y1 = bounds
    dx, dy = (x1 - x0) * margin, (y1 - y0) * margin
    xs = np.linspace(x0 - dx, x1 + dx, n + 1)
    ys = np.linspace(y0 - dy, y1 + dy, n + 1)
    X, Y = np.meshgrid(xs, ys)
    Z = terr.elevation_at(X.ravel(), Y.ravel()).reshape(X.shape)
    # hillshade from sun at az 315, alt 45
    gy, gx = np.gradient(Z, (ys[1] - ys[0]) * 111_000, (xs[1] - xs[0]) * 111_000 * math.cos(math.radians(Y.mean())))
    slope = np.arctan(np.hypot(gx, gy) * exaggeration)
    aspect = np.arctan2(-gx, gy)
    az, alt = math.radians(315), math.radians(45)
    shade = np.clip(np.sin(alt) * np.cos(slope) + np.cos(alt) * np.sin(slope) * np.cos(az - aspect), 0, 1)
    zmin, zmax = float(Z.min()), float(Z.max()) or 1.0
    quads = []
    for i in range(n):
        for j in range(n):
            t = (Z[i, j] - zmin) / max(zmax - zmin, 1e-6)
            sh = 0.55 + 0.45 * shade[i, j]
            col = [int((110 + 70 * t) * sh), int((140 + 40 * t) * sh), int((80 + 30 * t) * sh), 255]
            quads.append({"polygon": [[xs[j], ys[i], Z[i, j] * exaggeration],
                                      [xs[j + 1], ys[i], Z[i, j + 1] * exaggeration],
                                      [xs[j + 1], ys[i + 1], Z[i + 1, j + 1] * exaggeration],
                                      [xs[j], ys[i + 1], Z[i + 1, j] * exaggeration]], "color": col})
    return quads


def build_deck(project: dict, layout, terr, proj, *, tracker_angle_deg: float = 20.0,
               exaggeration: float = 1.0, max_segments: int = 25_000,
               show_terrain: bool = True, ground: str = "satellite") -> pdk.Deck:
    """ground: 'satellite' (TerrainLayer: AWS elevation + Esri imagery, needs internet + unpkg
    worker) or 'mesh' (offline DEM grid computed here)."""
    d = project["design"]
    tracker = d["technology"].lower().startswith("single")
    collector_w = 2.38 if tracker else 4.76
    tilt = abs(tracker_angle_deg) if tracker else float(d.get("tilt_deg") or 25)
    hub_h = 2.2 if tracker else 1.0      # torque tube / lower edge height, m
    lat0 = project["location"]["lat"]
    equator_sign = 1 if lat0 >= 0 else -1  # fixed tables face south in N hemisphere

    def z_at(lon, lat):
        return terr.elevation_at(lon, lat) if terr is not None else np.zeros(np.size(lon))

    # ---------------- PV table quads
    quads = []
    seg_len = 40.0
    rows_m = [LineString([proj.to_m.transform(*p) for p in r]) for r in layout.rows_ll]
    total_segs = sum(max(1, int(math.ceil(r.length / seg_len))) for r in rows_m)
    if total_segs > max_segments:            # keep the browser responsive on huge sites
        seg_len *= total_segs / max_segments
    half = collector_w / 2 * math.cos(math.radians(tilt))
    dz = collector_w / 2 * math.sin(math.radians(tilt))
    for r in rows_m:
        for seg in _segments(r, seg_len):
            (x0, y0), (x1, y1) = seg.coords[0], seg.coords[-1]
            if tracker:   # N-S axis; panel tilts toward east (morning) by tracker_angle
                pts = [(x0 - half, y0, +dz), (x0 + half, y0, -dz), (x1 + half, y1, -dz), (x1 - half, y1, +dz)]
                pts = [(x, y, z * (1 if tracker_angle_deg >= 0 else -1)) for x, y, z in pts]
            else:         # E-W rows; low edge toward the equator
                s = equator_sign
                pts = [(x0, y0 - s * half, -dz), (x1, y1 - s * half, -dz), (x1, y1 + s * half, +dz), (x0, y0 + s * half, +dz)]
            ll = [proj.to_ll.transform(x, y) for x, y, _ in pts]
            gz_seg = z_at([p[0] for p in ll], [p[1] for p in ll])
            gmean = float(np.mean(gz_seg))
            poly = [[round(lon, 6), round(lat, 6), round((gmean + hub_h + dz + z) * exaggeration, 2)]
                    for (lon, lat), (_, _, z) in zip(ll, pts)]
            quads.append({"polygon": poly})

    layers = []
    if show_terrain and ground == "mesh":
        x0, y0, x1, y1 = (min(p[0] for p in project["site"]["polygon_lonlat"]),
                          min(p[1] for p in project["site"]["polygon_lonlat"]),
                          max(p[0] for p in project["site"]["polygon_lonlat"]),
                          max(p[1] for p in project["site"]["polygon_lonlat"]))
        layers.append(pdk.Layer("SolidPolygonLayer", data=ground_mesh(terr, (x0, y0, x1, y1), exaggeration),
                                get_polygon="polygon", get_fill_color="color", _full3d=True))
    elif show_terrain:
        dec = {k: v * exaggeration for k, v in DECODER.items()}
        layers.append(pdk.Layer(
            "TerrainLayer", elevation_decoder=dec, elevation_data=TERRAIN_TILES,
            texture=IMAGERY, wireframe=False, max_zoom=15, min_zoom=0))
    layers.append(pdk.Layer(
        "SolidPolygonLayer", data=quads, get_polygon="polygon", extruded=False,
        get_fill_color=[22, 45, 110, 255], pickable=False, _full3d=True))

    # ---------------- BESS containers + substation
    blocks = []
    st = project.get("storage", {})
    if layout.bess_ll is not None:
        pad_m = proj.fwd(layout.bess_ll)
        minx, miny, maxx, maxy = pad_m.bounds
        gz = float(np.mean(z_at([layout.bess_center[0]], [layout.bess_center[1]])))
        # substation block in the corner nearest the POI
        sub = box(minx + 5, miny + 5, minx + 45, miny + 35)
        blocks.append({"polygon": [list(proj.to_ll.transform(x, y)) for x, y in sub.exterior.coords],
                       "h": 8, "base": gz, "color": [120, 120, 130, 255], "name": "Project substation"})
        if st.get("enabled") and st.get("mwh", 0) > 0:
            n_cont = int(math.ceil(st["mwh"] / 5.0))      # ~5 MWh per 20-ft container
            cw, cl, gap = 2.5, 6.1, 3.0
            x, y = minx + 55, miny + 5
            for _ in range(n_cont):
                if x + cl > maxx - 5:
                    x, y = minx + 55, y + cw + gap
                if y + cw > maxy - 5:
                    break
                c = box(x, y, x + cl, y + cw)
                blocks.append({"polygon": [list(proj.to_ll.transform(a, b)) for a, b in c.exterior.coords],
                               "h": 2.9, "base": gz, "color": [235, 235, 235, 255], "name": "BESS container"})
                x += cl + gap
    for b in blocks:
        b["polygon"] = [[lon, lat, b["base"] * exaggeration] for lon, lat in b["polygon"]]
    if blocks:
        layers.append(pdk.Layer(
            "PolygonLayer", data=blocks, get_polygon="polygon", extruded=True,
            get_elevation="h", elevation_scale=exaggeration, get_fill_color="color",
            get_line_color=[60, 60, 60], pickable=True, auto_highlight=True))

    # ---------------- gen-tie on poles
    ic = project.get("interconnection", {})
    if ic.get("lat") is not None and layout.bess_center:
        a = proj.to_m.transform(*layout.bess_center)
        b = proj.to_m.transform(ic["lon"], ic["lat"])
        ln = LineString([a, b])
        n = max(2, int(ln.length / 150) + 1)
        pts = [ln.interpolate(i / (n - 1), normalized=True) for i in range(n)]
        ll = [proj.to_ll.transform(p.x, p.y) for p in pts]
        zs = z_at([p[0] for p in ll], [p[1] for p in ll])
        path = [[lon, lat, (float(z) + 25) * exaggeration] for (lon, lat), z in zip(ll, zs)]
        poles = [{"path": [[lon, lat, float(z) * exaggeration], [lon, lat, (float(z) + 25) * exaggeration]]}
                 for (lon, lat), z in zip(ll, zs)]
        layers.append(pdk.Layer("PathLayer", data=[{"path": path}], get_path="path",
                                get_color=[255, 149, 0], width_min_pixels=2, get_width=2))
        layers.append(pdk.Layer("PathLayer", data=poles, get_path="path",
                                get_color=[90, 70, 50], width_min_pixels=2, get_width=1))

    # ---------------- site boundary
    poly = project["site"]["polygon_lonlat"]
    bz = z_at([p[0] for p in poly], [p[1] for p in poly])
    layers.append(pdk.Layer("PathLayer",
                            data=[{"path": [[p[0], p[1], (float(z) + 1) * exaggeration] for p, z in zip(poly, bz)]}],
                            get_path="path", get_color=[255, 204, 0], width_min_pixels=3))

    lon_c, lat_c = project["location"]["lon"], project["location"]["lat"]
    span_km = math.sqrt(max(project["site"].get("gross_acres", 100), 1) * 4046.86) / 1000
    zoom = max(11.5, min(17, 15.2 - math.log2(max(span_km, 0.2))))
    view = pdk.ViewState(latitude=lat_c, longitude=lon_c, zoom=zoom, pitch=55, bearing=-25)
    return pdk.Deck(layers=layers, initial_view_state=view, map_style=None,
                    tooltip={"text": "{name}"})
