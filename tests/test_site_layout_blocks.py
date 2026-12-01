"""User placement: array blocks with per-block headings, BESS yard, keep-outs (no network)."""
import pytest

from core import site

POLY = [[-119.8691, 36.1892], [-119.8553, 36.1892], [-119.8553, 36.1680],
        [-119.8640, 36.1680], [-119.8691, 36.1730], [-119.8691, 36.1892]]
NORTH = [[-119.868, 36.188], [-119.856, 36.188], [-119.856, 36.180], [-119.868, 36.180]]
SOUTH = [[-119.866, 36.178], [-119.857, 36.178], [-119.857, 36.170], [-119.866, 36.170]]


def _lay(**kw):
    p = site.polygon_from_lonlat(POLY)
    pr = site.Projector.for_point(p.centroid.x, p.centroid.y)
    return site.layout_rows(p, pr, site.LayoutParams(bess_mwh=200, **kw))


def test_whole_site_default_heading_matches_rule_of_thumb_scale():
    s = _lay().stats
    assert s["blocks"][0]["name"] == "Whole site" and s["orientation_factor"] == 1.0
    assert 150 < s["mwdc"] < 200


def test_rotated_rows_and_penalty():
    base, rot = _lay().stats, _lay(azimuth_deg=20.0).stats
    assert rot["orientation_factor"] < 1.0
    assert rot["num_rows"] != base["num_rows"]
    assert rot["mwdc"] == pytest.approx(base["mwdc"], rel=0.05)


def test_blocks_limit_layout_and_take_own_heading():
    s = _lay(blocks=[{"name": "N", "polygon_lonlat": NORTH, "azimuth_deg": None},
                     {"name": "S", "polygon_lonlat": SOUTH, "azimuth_deg": 15.0}]).stats
    full = _lay().stats
    assert s["user_blocks"] and s["mwdc"] < full["mwdc"]
    b = {x["name"]: x for x in s["blocks"]}
    assert b["S"]["azimuth_deg"] == 15.0 and not b["S"]["auto"]
    assert b["N"]["auto"] and -30 <= b["N"]["azimuth_deg"] <= 30
    assert s["mwdc"] == pytest.approx(b["N"]["mwdc"] + b["S"]["mwdc"], rel=1e-4)


def test_keepout_and_bess_yard():
    ko = [[-119.866, 36.186], [-119.858, 36.186], [-119.858, 36.176], [-119.866, 36.176]]
    s = _lay(keepouts_lonlat=[ko]).stats
    assert s["excluded_env_acres"]["keep-out (user)"] > 50
    assert s["mwdc"] < _lay().stats["mwdc"]
    yard = [[-119.8600, 36.1745], [-119.8575, 36.1745], [-119.8575, 36.1725], [-119.8600, 36.1725]]
    lay = _lay(bess_polygon_lonlat=yard)
    assert lay.stats["bess_pad_acres"] > 3 and lay.bess_ll is not None


def test_fixed_tilt_auto_heading_faces_south_on_square_block():
    s = _lay(technology="Fixed tilt", gcr=0.45,
             blocks=[{"name": "B", "polygon_lonlat": SOUTH, "azimuth_deg": None}]).stats
    assert 150 <= s["blocks"][0]["azimuth_deg"] <= 210
