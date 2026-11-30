"""Offline tests for core.merchant (bundled STEO + LBNL data)."""
from __future__ import annotations

import math
import os
import sys

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from core import merchant as m  # noqa: E402


def test_hub_for_location():
    assert m.hub_for_location(36.07, -119.8, "CA") == ("CAISO", "SP15")
    assert m.hub_for_location(31.9, -102.1, "TX") == ("ERCOT", "HB_WEST")
    assert m.hub_for_location(40.4, -80.0, "PA")[0] == "PJM"
    assert m.hub_for_location(51.5, -0.1, None) == (None, None)
    assert m.hub_for_location(51.5, -0.1, "XX") == (None, None)


def test_history_columns_and_values():
    h = m.history("ERCOT", "HB_NORTH")
    assert list(h.columns) == ["year", "avg_lmp", "solar_capture_ratio",
                               "solar_capture_price", "source"]
    row = h[h["year"] == 2025].iloc[0]
    assert row["avg_lmp"] == pytest.approx(37.33)
    assert m.history("ERCOT", "HB_WEST").empty
    assert len(m.history("CAISO", "SP15", include_forecast=True)) == 3


def test_build_curve_recent_avg_and_proxy():
    curve, meta = m.build_curve("ERCOT", "HB_WEST", 2027, 5, escalator_pct=2.0,
                                capture_ratio=0.8, return_meta=True)
    assert len(curve) == 5
    assert "proxy" in meta["reference"]
    assert curve[0] == pytest.approx(37.33 * 0.8 * 1.02 ** 2, abs=0.01)
    assert all(b > a for a, b in zip(curve, curve[1:]))


def test_build_curve_steo_and_default_ratio():
    curve, meta = m.build_curve("PJM", "WESTERN_HUB", 2026, 3, method="steo", return_meta=True)
    cr = meta["capture_ratio"]
    assert 0 < cr <= 1
    assert curve[0] == pytest.approx(87.97 * cr, abs=0.01)
    assert curve[1] == pytest.approx(90.00 * cr, abs=0.01)


def test_default_capture_ratio_caps():
    cr, note = m.default_capture_ratio("SPP")
    assert cr == 1.0 and "capped" in note
    cr2, _ = m.default_capture_ratio("WEST")
    assert cr2 == pytest.approx(0.82)


def test_no_data_raises():
    with pytest.raises(ValueError):
        m.build_curve("NOPE", "X", 2027, 3)


def test_daily_spread_from_hourly():
    import pandas as pd
    t = pd.date_range("2024-01-01", periods=48, freq="h")
    df = pd.DataFrame({"time": t, "lmp": [float(i % 24) for i in range(48)]})
    out = m.daily_spread_from_hourly(df)
    assert out["avg_tb4_spread"].iloc[0] == pytest.approx(20.0)
    assert m.bess_spread_history("ERCOT").empty
