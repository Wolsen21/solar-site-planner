"""Screening-grade engineering objects for the site layout (all geometry in metres, UTM).

Turns buildable areas and row centre-lines into the things an engineer would place:

* **Roads**: a perimeter access road inside each buildable area plus spine roads that cut
  across the rows every ``spine_spacing_m``; rows are cut back for the road width.
* **Trackers / tables**: whole units placed along each row (1P tracker of 3 strings, or 2P
  fixed table), shorter units fill row ends. Units whose ground slope along the axis exceeds
  the limit are dropped (tracker motors / table posts have a grade tolerance).
* **Power blocks**: trackers grouped (k-means on position) into blocks of ~``inverter_mwac``
  with an inverter / MV skid snapped to the nearest road.
* **BESS yard**: project substation footprint + rows of battery containers with PCS skids.
* **Gen-tie**: least-cost route (8-neighbour Dijkstra on a grid) from the substation to the
  POI that avoids keep-outs and penalises wetlands, flood zones and steep ground.
* **Quantities**: modules, trackers, piles, road / fence / cable lengths for capex checks.

This is a layout for screening and capex estimates, not a construction design (no grading,
drainage, string sizing, voltage drop or protection studies).
"""
from __future__ import annotations

import heapq
import math
from dataclasses import dataclass

import numpy as np
import shapely
from shapely import affinity
from shapely.geometry import LineString, MultiLineString, Point, Polygon, box
from shapely.ops import nearest_points, substring

MODULE_PITCH_M = 1.154            # module width + gap along a 1P tracker / 2P table row


@dataclass
class EngParams:
    tracker: bool = True
    modules_per_string: int = 28
    strings_per_tracker: int = 3      # 1P tracker = 3 strings (84 modules, ~99 m)
    strings_per_table: int = 1        # 2P fixed table = 2 x 28 modules (1 string per row)
    unit_gap_m: float = 1.0           # gap between units along a row
    road_width_m: float = 6.0
    spine_spacing_m: float = 320.0    # spine road every N metres across the rows
    perimeter_road: bool = True
    max_axis_slope_pct: float = 10.0  # ground grade along the tracker axis / table
    inverter_mwac: float = 4.0        # MWac per power block (inverter / MV skid)
    dc_ac_ratio: float = 1.30
    module_w: int = 600
    container_mwh: float = 5.0        # 20-ft LFP container
    substation_acres: float = 1.5


def _unit_lengths(p: EngParams) -> list[tuple[float, int]]:
    """(length m, modules) for the full unit and the shorter fill units, longest first."""
    mps = p.modules_per_string
    if p.tracker:
        sizes = [p.strings_per_tracker, 2, 1] if p.strings_per_tracker > 2 else [p.strings_per_tracker, 1]
        return [(s * mps * MODULE_PITCH_M + 2.0, s * mps) for s in dict.fromkeys(sizes)]
    # 2P fixed table: modules = 2 x 28 per table; length = 28 module widths
    return [(mps * MODULE_PITCH_M, 2 * mps * p.strings_per_table)]


# ----------------------------------------------------------------------------------- roads
def road_network(area, bearing: float, p: EngParams):
    """Perimeter + spine road centre-lines inside ``area``; returns (lines, road polygon)."""
    lines = []
    for part in getattr(area, "geoms", [area]):
        if not isinstance(part, Polygon) or part.area < 40_000:      # < ~10 ac: no internal roads
            continue
        if p.perimeter_road:
            inner = part.buffer(-p.road_width_m / 2)
            for g in getattr(inner, "geoms", [inner]):
                if isinstance(g, Polygon) and not g.is_empty:
                    lines.append(g.exterior)
        c = part.centroid
        rot = affinity.rotate(part, bearing, origin=c)          # rows vertical in this frame
        minx, miny, maxx, maxy = rot.bounds
        n = int((maxy - miny) // p.spine_spacing_m)
        if n >= 1:
            off = (maxy - miny - n * p.spine_spacing_m) / 2 + p.spine_spacing_m / 2
            for k in range(n):
                y = miny + off + k * p.spine_spacing_m
                if y >= maxy:
                    break
                seg = LineString([(minx - 1, y), (maxx + 1, y)]).intersection(rot)
                for g in getattr(seg, "geoms", [seg]):
                    if isinstance(g, LineString) and g.length > 50:
                        lines.append(affinity.rotate(g, -bearing, origin=c))
    if not lines:
        return [], Polygon()
    poly = shapely.union_all([LineString(l.coords).buffer(p.road_width_m / 2 + 1.0, cap_style="flat")
                              for l in lines]).buffer(0)
    return [LineString(l.coords) for l in lines], poly


# ----------------------------------------------------------------------------------- trackers
def place_units(rows: list, p: EngParams) -> list[dict]:
    """Chop row centre-lines into whole trackers / tables."""
    sizes = _unit_lengths(p)
    out = []
    for ri, row in enumerate(rows):
        L, pos = row.length, 0.0
        while True:
            placed = False
            for ln, mods in sizes:
                if pos + ln <= L + 1e-6:
                    seg = substring(row, pos, pos + ln)
                    out.append({"geom": seg, "modules": mods, "length_m": ln, "row": ri})
                    pos += ln + p.unit_gap_m
                    placed = True
                    break
            if not placed:
                break
    return out


def axis_slope_filter(units: list[dict], elev_fn, p: EngParams) -> tuple[list, list]:
    """Split units into (kept, dropped) by end-to-end ground grade along the axis."""
    if elev_fn is None or not units:
        return units, []
    a = np.array([u["geom"].coords[0] for u in units])
    b = np.array([u["geom"].coords[-1] for u in units])
    za, zb = elev_fn(a[:, 0], a[:, 1]), elev_fn(b[:, 0], b[:, 1])
    grade = np.abs(zb - za) / np.array([u["length_m"] for u in units]) * 100
    kept, dropped = [], []
    for u, g in zip(units, grade):
        u["axis_grade_pct"] = float(g)
        (kept if g <= p.max_axis_slope_pct else dropped).append(u)
    return kept, dropped


def pile_count(u: dict, p: EngParams) -> int:
    return int(math.ceil(u["length_m"] / 7.5)) + 1 if p.tracker else int(math.ceil(u["length_m"] / 6.0)) + 1


# ----------------------------------------------------------------------------------- power blocks
def power_blocks(units: list[dict], road_lines: list, p: EngParams, seed: int = 7):
    """k-means the units into ~inverter_mwac blocks; skid snapped to the nearest road."""
    if not units:
        return []
    dc_block = p.inverter_mwac * p.dc_ac_ratio
    mw = np.array([u["modules"] * p.module_w / 1e6 for u in units])
    k = max(1, int(round(mw.sum() / dc_block)))
    xy = np.array([u["geom"].interpolate(0.5, normalized=True).coords[0] for u in units])
    rng = np.random.default_rng(seed)
    cent = xy[rng.choice(len(xy), size=min(k, len(xy)), replace=False)]
    for _ in range(15):
        d = ((xy[:, None, :] - cent[None, :, :]) ** 2).sum(-1)
        lab = d.argmin(1)
        new = np.array([np.average(xy[lab == j], axis=0, weights=mw[lab == j]) if (lab == j).any()
                        else cent[j] for j in range(len(cent))])
        if np.allclose(new, cent, atol=0.5):
            break
        cent = new
    roads = MultiLineString(road_lines) if road_lines else None
    blocks = []
    for j in range(len(cent)):
        idx = np.where(lab == j)[0]
        if not len(idx):
            continue
        c = Point(cent[j])
        skid = nearest_points(roads, c)[0] if roads is not None else c
        for i in idx:
            units[i]["block"] = len(blocks)
        hull = shapely.union_all([units[i]["geom"].buffer(4) for i in idx]).convex_hull
        blocks.append({"id": len(blocks) + 1, "skid": skid, "hull": hull,
                       "mwdc": float(mw[idx].sum()), "units": int(len(idx)),
                       "dc_cable_m": float(sum(Point(xy[i]).distance(skid) for i in idx) * 1.25)})
    return blocks


# ----------------------------------------------------------------------------------- BESS yard
def bess_yard(pad: Polygon, mwh: float, mw: float, p: EngParams):
    """Substation at one end of the pad, battery container rows with PCS in the rest."""
    if pad is None or pad.is_empty:
        return None
    rect = pad.minimum_rotated_rectangle
    coords = list(rect.exterior.coords)
    e1 = (coords[1][0] - coords[0][0], coords[1][1] - coords[0][1])
    ang = math.degrees(math.atan2(e1[1], e1[0]))
    c = pad.centroid
    flat = affinity.rotate(pad, -ang, origin=c)
    minx, miny, maxx, maxy = flat.bounds
    sub_len = min((maxx - minx) * 0.45, p.substation_acres * 4046.86 / max(maxy - miny, 1))
    sub = box(minx, miny, minx + sub_len, maxy).intersection(flat)
    batt_area = box(minx + sub_len + 8, miny + 4, maxx - 4, maxy - 4).intersection(flat)
    n_need = int(math.ceil(mwh / p.container_mwh)) if mwh > 0 else 0
    containers, pcs = [], []
    cw, cl, gap, aisle = 2.44, 6.06, 3.0, 7.0
    if n_need and not batt_area.is_empty:
        bx0, by0, bx1, by1 = batt_area.bounds
        y = by0 + 1
        while y + cw <= by1 and len(containers) < n_need:
            x = bx0 + 1
            k = 0
            while x + cl <= bx1 and len(containers) < n_need:
                g = box(x, y, x + cl, y + cw)
                if batt_area.contains(g):
                    containers.append(g)
                    k += 1
                    if k % 2 == 0:                       # PCS skid after every 2 containers
                        pcs.append(box(x + cl + 0.8, y, x + cl + 3.2, y + cw))
                        x += 3.2 + gap
                x += cl + gap
            y += cw + aisle
    rot = lambda g: affinity.rotate(g, ang, origin=c)  # noqa: E731
    return {"substation": rot(sub) if not sub.is_empty else None,
            "containers": [rot(g) for g in containers], "pcs": [rot(g) for g in pcs],
            "containers_needed": n_need, "containers_fit": len(containers),
            "mwh_fit": len(containers) * p.container_mwh}


# ----------------------------------------------------------------------------------- gen-tie
def route_gentie(start: Point, end: Point, avoid=None, penalties: list | None = None,
                 max_cells: int = 70_000) -> LineString | None:
    """Least-cost 8-neighbour path from start to end on a square grid.

    avoid: geometry that cannot be crossed (keep-outs). penalties: [(geometry, multiplier)],
    e.g. wetlands x20, flood x8, steep x4. Returns a simplified LineString (metres)."""
    dist = start.distance(end)
    if dist < 1:
        return LineString([start, end])
    pad = max(400.0, 0.25 * dist)
    x0, y0 = min(start.x, end.x) - pad, min(start.y, end.y) - pad
    x1, y1 = max(start.x, end.x) + pad, max(start.y, end.y) + pad
    cell = max(10.0, math.sqrt((x1 - x0) * (y1 - y0) / max_cells))
    nx, ny = int((x1 - x0) / cell) + 1, int((y1 - y0) / cell) + 1
    gx = x0 + (np.arange(nx) + 0.5) * cell
    gy = y0 + (np.arange(ny) + 0.5) * cell
    X, Y = np.meshgrid(gx, gy)
    cost = np.ones((ny, nx))
    for g, mult in penalties or []:
        if g is not None and not g.is_empty:
            cost[shapely.contains_xy(g, X, Y)] *= mult
    if avoid is not None and not avoid.is_empty:
        cost[shapely.contains_xy(avoid, X, Y)] = np.inf
    si = (int((start.y - y0) / cell), int((start.x - x0) / cell))
    ei = (int((end.y - y0) / cell), int((end.x - x0) / cell))
    cost[si] = cost[ei] = 1.0
    best = np.full((ny, nx), np.inf)
    prev = -np.ones((ny, nx), dtype=np.int64)
    best[si] = 0.0
    pq = [(0.0, si)]
    nb = [(-1, -1), (-1, 0), (-1, 1), (0, -1), (0, 1), (1, -1), (1, 0), (1, 1)]
    while pq:
        d, (r, c) = heapq.heappop(pq)
        if (r, c) == ei:
            break
        if d > best[r, c]:
            continue
        for dr, dc in nb:
            rr, cc = r + dr, c + dc
            if 0 <= rr < ny and 0 <= cc < nx and cost[rr, cc] < np.inf:
                step = (1.41421356 if dr and dc else 1.0) * cell * 0.5 * (cost[r, c] + cost[rr, cc])
                nd = d + step
                if nd < best[rr, cc]:
                    best[rr, cc] = nd
                    prev[rr, cc] = r * nx + c
                    heapq.heappush(pq, (nd, (rr, cc)))
    if not np.isfinite(best[ei]):
        return None
    path, cur = [], ei[0] * nx + ei[1]
    while cur >= 0:
        r, c = divmod(int(cur), nx)
        path.append((gx[c], gy[r]))
        if (r, c) == si:
            break
        cur = prev[r, c]
    path = [(end.x, end.y)] + path[1:-1] + [(start.x, start.y)]
    return LineString(path[::-1]).simplify(cell * 0.75)


# ----------------------------------------------------------------------------------- fence
def fence_line(units: list[dict], extra: list, margin: float = 12.0):
    geoms = [u["geom"].buffer(margin) for u in units] + [g.buffer(margin) for g in extra if g is not None]
    if not geoms:
        return None
    return shapely.union_all(geoms).buffer(25).buffer(-25).simplify(3)
