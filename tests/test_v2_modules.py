"""Offline tests for environment parsing, POI ranking, PVGIS parsing hooks and 3D scene build."""
import json

from shapely.geometry import Polygon

from core import environment as env
from core import interconnect as ic
from core import resource
from core.schema import sample_project


def test_esri_rings_and_osm_parse():
    outer = [[0, 0], [0, 1], [1, 1], [1, 0], [0, 0]]            # clockwise = exterior (Esri)
    hole = [[0.2, 0.2], [0.8, 0.2], [0.8, 0.8], [0.2, 0.8], [0.2, 0.2]]
    g = env._esri_rings_to_geom([outer, hole])
    assert abs(g.area - (1 - 0.36)) < 1e-9
    js = {"elements": [{"type": "way", "tags": {"natural": "wetland"},
                        "geometry": [{"lon": 0, "lat": 0}, {"lon": 0, "lat": 1}, {"lon": 1, "lat": 1},
                                     {"lon": 0, "lat": 0}]}]}
    g2, rows = env.parse_osm_polys(js)
    assert g2.area > 0 and rows[0]["type"] == "wetland"


def test_is_us():
    assert env.is_us(36.3, -119.8)
    assert not env.is_us(37.39, -5.98)


def test_rank_pois_prefers_cheaper_adequate_voltage():
    grid = {"substations": [
        {"name": "Big 230", "kind": "substation", "voltage_kv": 230.0, "lat": 0, "lon": 0, "distance_mi": 3.0},
        {"name": "Small 69", "kind": "substation", "voltage_kv": 69.0, "lat": 0, "lon": 0, "distance_mi": 1.0}],
        "lines": []}
    t = ic.rank_pois(grid, 200.0)
    assert t.iloc[0]["name"] == "Big 230"
    assert (t["fits"] == "over").sum() == 1
    t2 = ic.rank_pois(grid, 20.0)
    assert t2.iloc[0]["name"] == "Small 69"


def test_fallback_global_and_southern_hemisphere():
    r = resource.fallback_production(-33.9, 18.4, "Fixed tilt", 1.3)
    assert 1400 < r["specific_yield_kwh_kwp"] < 2100
    m = r["monthly_kwh_per_kwp"]
    assert m[0] > m[6]  # January is summer in the south


def test_view3d_builds_without_terrain():
    from core import site, view3d
    p = sample_project()
    poly = site.polygon_from_lonlat(p["site"]["polygon_lonlat"])
    pr = site.Projector.for_point(poly.centroid.x, poly.centroid.y)
    lay = site.layout_rows(poly, pr, site.LayoutParams(bess_mwh=120, poi_lonlat=(-119.78, 36.33)))
    p["design"]["mwdc"] = lay.stats["mwdc"]
    deck = view3d.build_deck(p, lay, None, pr, show_terrain=False)
    js = json.loads(deck.to_json())
    assert len(js["layers"]) >= 3
