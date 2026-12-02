"""Site editor component: data packing and edit round trip (no browser)."""
import json

from components import site_editor as se
from core import site

POLY = [[-119.8691, 36.1892], [-119.8553, 36.1892], [-119.8553, 36.1680],
        [-119.8640, 36.1680], [-119.8691, 36.1730], [-119.8691, 36.1892]]
BLOCK = {"name": "Block 1", "azimuth_deg": None,
         "polygon_lonlat": [[-119.868, 36.188], [-119.862, 36.188], [-119.862, 36.183], [-119.868, 36.183]]}


def _layout(blocks=None, keepouts=None):
    p = site.polygon_from_lonlat(POLY)
    pr = site.Projector.for_point(p.centroid.x, p.centroid.y)
    lp = site.LayoutParams(bess_mw=50, bess_mwh=200, blocks=blocks, keepouts_lonlat=keepouts)
    return site.layout_rows(p, pr, lp), pr


def test_editor_data_has_engineering_layers():
    lay, _ = _layout([dict(BLOCK)])
    d = se.editor_data(POLY, [dict(BLOCK)], [], None, lay, bess_mw=50, bess_mwh=200)
    json.dumps(d)                                     # must be JSON-serialisable for the component
    belts = d["trackers"]["features"]
    assert belts, "engineered trackers are sent as row belts"
    assert sum(f["properties"]["trackers"] for f in belts) == len(lay.eng["trackers"])
    assert sum(f["properties"]["modules"] for f in belts) == sum(t["modules"] for t in lay.eng["trackers"])
    assert len(belts) < len(lay.eng["trackers"])
    kinds = {f["properties"]["kind"] for f in d["eng"]["features"]}
    assert {"road", "substation", "bess"} <= kinds
    assert d["blocks"][0]["stats"]["mwdc"] > 0
    assert d["blocks"][0]["polygon_lonlat"][0] == d["blocks"][0]["polygon_lonlat"][-1]
    assert d["stats"]["mwdc"] == lay.stats["mwdc"]


def test_rev_changes_only_with_design():
    lay, _ = _layout()
    a = se.editor_data(POLY, [], [], None, lay)
    b = se.editor_data(POLY, [], [], None, lay)
    c = se.editor_data(POLY, [dict(BLOCK)], [], None, lay)
    assert a["rev"] == b["rev"] != c["rev"]


def test_apply_edit_round_trip_and_brush():
    lay, pr = _layout()
    moved = [[x + 0.001, y] for x, y in BLOCK["polygon_lonlat"]]
    ev = {"nonce": "t", "seq": 1, "parcel": POLY,
          "blocks": [{"name": "Block 1", "polygon_lonlat": moved, "azimuth_deg": 15}],
          "keepouts": [], "bess_poly": None,
          "strokes": [{"line_lonlat": [[-119.865, 36.185], [-119.864, 36.184]], "radius_m": 10}]}
    d = se.apply_edit(ev, pr)
    assert d["blocks"][0]["azimuth_deg"] == 15.0
    assert len(d["keepouts"]) == 1 and len(d["keepouts"][0]) >= 4
    # the edit feeds straight back into the layout engine
    lay2, _ = _layout(d["blocks"], d["keepouts"])
    assert lay2.stats["blocks"][0]["azimuth_deg"] == 15.0
    assert lay2.stats["mwdc"] > 0


def test_frontend_is_bundled():
    import os
    fe = os.path.join(os.path.dirname(se.__file__), "frontend")
    for f in ("index.html", "editor.js", "editor.css", "maplibre-gl.js", "maplibre-gl.css"):
        assert os.path.exists(os.path.join(fe, f)), f
    html = open(os.path.join(fe, "index.html")).read()
    assert "http" not in html.split("<body>")[0], "no CDN assets in the page head"
