"""Engineering layout objects: trackers, roads, power blocks, BESS yard, gen-tie, quantities."""
import json

import pytest
from shapely.geometry import LineString, Point, Polygon, box

from core import engineering as eng
from core import site

POLY = [[-119.8691, 36.1892], [-119.8553, 36.1892], [-119.8553, 36.1680],
        [-119.8640, 36.1680], [-119.8691, 36.1730], [-119.8691, 36.1892]]
POI = (-119.884, 36.196)


def _lay(**kw):
    p = site.polygon_from_lonlat(POLY)
    pr = site.Projector.for_point(p.centroid.x, p.centroid.y)
    kw.setdefault("poi_lonlat", POI)
    return site.layout_rows(p, pr, site.LayoutParams(bess_enabled=True, bess_mw=50, bess_mwh=200, **kw))


@pytest.fixture(scope="module")
def tracker():
    return _lay()


def test_unit_lengths_whole_trackers_and_tables():
    t = eng._unit_lengths(eng.EngParams(tracker=True))
    assert t[0][1] == 84 and 90 < t[0][0] < 105 and [m for _, m in t] == [84, 56, 28]
    f = eng._unit_lengths(eng.EngParams(tracker=False))
    assert f == [(f[0][0], 56)]


def test_place_units_only_whole_units_inside_rows():
    p = eng.EngParams()
    rows = [LineString([(0, 0), (0, 250)]), LineString([(10, 0), (10, 20)])]
    us = eng.place_units(rows, p)
    assert all(u["modules"] in (84, 56, 28) for u in us)
    assert sum(u["length_m"] for u in us if u["geom"].distance(rows[0]) < 1e-6) <= 250
    assert not any(u["geom"].distance(rows[1]) < 1e-6 for u in us)   # 20 m row fits no unit


def test_axis_slope_filter_drops_steep_units():
    p = eng.EngParams(max_axis_slope_pct=10)
    us = [{"geom": LineString([(0, 0), (0, 100)]), "modules": 84, "length_m": 100}]
    kept, dropped = eng.axis_slope_filter(us, lambda x, y: y * 0.15, p)
    assert not kept and len(dropped) == 1
    kept, dropped = eng.axis_slope_filter(us, lambda x, y: y * 0.05, p)
    assert len(kept) == 1 and not dropped


def test_gentie_routes_around_keepout():
    a, b = Point(0, 0), Point(1000, 0)
    wall = box(450, -300, 550, 300)
    g = eng.route_gentie(a, b, avoid=wall)
    assert g.length > 1000 and not g.crosses(wall.buffer(-5))
    assert g.coords[0] == pytest.approx((0, 0), abs=1) and g.coords[-1] == pytest.approx((1000, 0), abs=1)


def test_bess_yard_containers_and_substation():
    pad = box(0, 0, 200, 150)
    y = eng.bess_yard(pad, 200, 50, eng.EngParams())
    assert y["containers_needed"] == 40 and y["containers_fit"] == 40
    assert y["substation"].within(pad.buffer(1)) and y["pcs"]
    assert all(c.within(pad.buffer(1)) and not c.intersects(y["substation"]) for c in y["containers"])


def test_detailed_layout_objects_and_quantities(tracker):
    s, e = tracker.stats, tracker.eng
    q = s["quantities"]
    assert s["detailed"] and q["units"] == len(e["trackers"]) and q["modules"] == s["modules"]
    assert 150 < s["mwdc"] < 200
    assert q["piles"] > q["units"] * 10 and q["road_km"] > 5 and q["fence_km"] > 3
    # power blocks ~ inverter_mwac x dc/ac each, every tracker assigned
    assert q["power_blocks"] == pytest.approx(s["mwdc"] / (4 * 1.3), abs=2)
    assert all(t["power_block"] for t in e["trackers"])
    assert sum(b["mwdc"] for b in e["power_blocks"]) == pytest.approx(s["mwdc"], rel=1e-6)
    # yard, substation, gen-tie (routed >= straight)
    assert q["bess_containers"] == 40 and e["substation"]["polygon_lonlat"]
    assert e["gentie"]["miles"] >= e["gentie"]["straight_miles"] * 0.999
    assert e["gentie"]["line_lonlat"][-1] == pytest.approx(list(POI), abs=1e-4)


def test_eng_is_json_lonlat(tracker):
    e = tracker.eng
    json.dumps(e)
    lon, lat = e["trackers"][0]["line_lonlat"][0]
    assert -120 < lon < -119.8 and 36.1 < lat < 36.2
    assert len(e["trackers"][0]["polygon_lonlat"]) >= 4 and e["roads"][0]["width_m"] == 6


def test_fixed_tilt_tables_and_target_cap(tracker):
    fx = _lay(technology="fixed")
    assert fx.stats["quantities"]["unit_label"] == "tables" and fx.stats["mwdc"] > 100
    capped = _lay(target_mwac=50)
    assert capped.stats["mwac"] == pytest.approx(50, rel=0.03)
    assert capped.stats["quantities"]["units"] < tracker.stats["quantities"]["units"]


def test_simple_mode_has_no_engineering():
    s = _lay(detailed=False)
    assert s.eng is None and not s.stats["detailed"] and s.stats["quantities"] == {}


def test_belts_group_trackers_with_counts(tracker):
    e = tracker.eng
    belts = e["belts"]
    assert belts and len(belts) < len(e["trackers"])
    assert sum(b["units"] for b in belts) == len(e["trackers"])
    assert sum(b["modules"] for b in belts) == tracker.stats["modules"]
    assert len({b["id"] for b in belts}) == len(belts)
    ids = {b["id"] for b in belts}
    assert all(t["belt"] in ids for t in e["trackers"])
    b = max(belts, key=lambda x: x["units"])
    assert b["units"] > 1 and b["length_m"] > 2 * 90 and len(b["polygon_lonlat"]) >= 4
