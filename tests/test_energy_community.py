"""Offline tests for core.energy_community (bundled 2024 NETL lists)."""
from __future__ import annotations

import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from core import energy_community as ec  # noqa: E402


def test_bundled_counts():
    sa = ec._stat_area()
    assert sum(r["status"] == "EC" for r in sa.values()) == 901
    assert sum(r["status"] == "FFE_ONLY" for r in sa.values()) == 1048
    coal = ec._coal_tracts()
    assert len(coal) == 4325
    assert sum(r["mine_closure"] for r in coal.values()) == 777
    assert sum(r["generator_closure"] for r in coal.values()) == 311


def test_county_point_in_polygon():
    c = ec.county_for_point(36.07, -119.8)
    assert c["GEOID"] == "06031"  # Kings County, CA (demo site)
    assert ec.county_for_point(51.5, -0.12) is None


def test_demo_site_not_energy_community():
    r = ec.bundled_lookup(36.07, -119.8)
    assert r["status"] == "No"
    assert "Brownfield" in r["notes"]


def test_statistical_area_likely():
    r = ec.bundled_lookup(29.76, -95.37)  # Harris County, TX on 2024 list
    assert r["status"] == "Likely"
    assert "Statistical area" in r["categories"]


def test_coal_tract_yes_and_county_likely():
    r = ec.bundled_lookup(38.0, -81.8, tract="54005958400")  # Boone County, WV tract
    assert r["status"] == "Yes"
    assert "Coal closure" in r["categories"]
    r2 = ec.bundled_lookup(44.29, -105.5)  # Campbell County, WY, tract unresolved
    assert r2["status"] == "Likely"
    assert any(c.startswith("Coal closure") for c in r2["categories"])


def test_outside_us_unknown():
    assert ec.bundled_lookup(51.5, -0.12)["status"] == "Unknown"


def test_lookup_offline_falls_back(monkeypatch):
    monkeypatch.setattr(ec, "live_lookup", lambda *a, **k: None)
    monkeypatch.setattr(ec, "census_tract_for_point", lambda *a, **k: None)
    r = ec.lookup(29.76, -95.37)
    assert r["status"] in {"Yes", "Likely", "No", "Unknown"}
    assert set(r) >= {"status", "categories", "notes", "source"}
    assert "bundled" in r["source"]
