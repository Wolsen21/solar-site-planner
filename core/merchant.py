"""Merchant price history and solar capture-price curves for the finance model.

Bundled data (data/merchant/, sources and caveats in SOURCE.md there):
* hub_prices_annual.csv: annual average wholesale prices ($/MWh) at the 11 hubs EIA tracks in
  the Short-Term Energy Outlook (STEO, Nov 2026, Table 7a): 2025 actual, 2026 estimate, 2027
  forecast. Earlier years (2015-2024) could not be fetched from this sandbox; run
  ``fetch_gridstatus_annual`` or ``eia_ice_annual`` on a networked machine and save the result
  with ``save_history`` to extend the file.
* solar_value_lbnl.csv: solar market value ($/MWh) and value factors stated in the text of
  LBNL "Utility-Scale Solar" 2025 and 2026 editions (national, CAISO, ERCOT, SPP, all ISOs).

Capture ratio = solar-weighted average price / time-weighted average price. Without a user
value, ``default_capture_ratio`` uses the latest LBNL value factor for the ISO (capped at 1.0,
because SPP's >100% comes from capacity value), else the LBNL national value factor.
"""
from __future__ import annotations

import math
import os
from functools import lru_cache

import pandas as pd

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(ROOT, "data", "merchant")
HUB_FILE = os.path.join(DATA_DIR, "hub_prices_annual.csv")
LBNL_FILE = os.path.join(DATA_DIR, "solar_value_lbnl.csv")

SOURCES = {
    "EIA_STEO_NOV2026_T7A": "EIA Short-Term Energy Outlook, Nov 2026, Table 7a (wholesale "
                            "electricity prices), https://www.eia.gov/outlooks/steo/tables/pdf/7atab.pdf",
    "LBNL_USS_2025_SLIDES": "LBNL Utility-Scale Solar 2025 Edition slides (2024 data)",
    "LBNL_USS_2026_SLIDES": "LBNL Utility-Scale Solar 2026 Edition slides (2025 data)",
    "gridstatus": "ISO data via the gridstatus package (fetched locally)",
    "EIA_ICE": "EIA wholesale electricity market data (ICE), fetched locally",
}

# Hub registry. lat/lon are approximate representative points (hub/zone centroid, chosen by
# hand) used only to pick the nearest hub inside a multi-hub ISO. gridstatus location names are
# given where known; "steo" marks hubs that have bundled STEO prices.
HUBS = {
    "CAISO": {"SP15": (34.3, -117.8, "TH_SP15_GEN-APND", True),
              "NP15": (38.6, -121.5, "TH_NP15_GEN-APND", False)},
    "ERCOT": {"HB_NORTH": (32.8, -97.0, "HB_NORTH", True),
              "HB_WEST": (31.8, -101.5, "HB_WEST", False),
              "HB_SOUTH": (28.5, -98.0, "HB_SOUTH", False),
              "HB_HOUSTON": (29.8, -95.4, "HB_HOUSTON", False)},
    "PJM": {"WESTERN_HUB": (40.0, -78.5, "WESTERN HUB", True),
            "DOMINION": (37.5, -77.8, "DOMINION HUB", False),
            "AEP_DAYTON": (39.8, -83.5, "AEP-DAYTON HUB", False)},
    "MISO": {"INDIANA_HUB": (39.8, -86.2, "INDIANA.HUB", False),
             "ILLINOIS_HUB": (40.0, -89.2, "ILLINOIS.HUB", True),
             "MINNESOTA_HUB": (45.5, -94.0, "MINN.HUB", False),
             "ARKANSAS_HUB": (34.8, -92.3, "ARKANSAS.HUB", False),
             "LOUISIANA_HUB": (31.0, -92.0, "LOUISIANA.HUB", False)},
    "SPP": {"SPP_NORTH_HUB": (40.5, -97.5, "SPPNORTH_HUB", False),
            "SPP_SOUTH_HUB": (35.0, -97.5, "SPPSOUTH_HUB", True)},
    "NYISO": {"ZONE_A_WEST": (42.9, -78.8, "WEST", False),
              "ZONE_G_HUDSON_VL": (41.6, -73.9, "HUD VL", True),
              "ZONE_J_NYC": (40.7, -74.0, "N.Y.C.", False)},
    "ISONE": {".H.INTERNAL_HUB": (42.3, -71.8, ".H.INTERNAL_HUB", True)},
    "WEST": {"MID_C": (46.5, -120.5, None, True),
             "PALO_VERDE": (33.4, -112.9, None, True)},
    "SOUTHEAST": {"INTO_SOUTHERN": (33.0, -86.5, None, True)},
    "FLORIDA": {"FRCC": (28.5, -81.8, None, True)},
}

# State -> market, as a first approximation (balancing areas cross state lines; check the
# utility). Multi-market states are listed with their dominant market and resolved by nearest hub
# among the candidates below.
STATE_MARKETS = {
    "CA": ["CAISO"], "TX": ["ERCOT", "SPP", "MISO"], "OK": ["SPP"], "KS": ["SPP"],
    "NE": ["SPP"], "NM": ["WEST", "SPP"], "SD": ["SPP", "MISO"], "ND": ["MISO", "SPP"],
    "MN": ["MISO"], "IA": ["MISO"], "WI": ["MISO"], "MI": ["MISO"], "IL": ["MISO", "PJM"],
    "IN": ["MISO"], "MO": ["MISO", "SPP"], "AR": ["MISO"], "LA": ["MISO"], "MS": ["MISO"],
    "OH": ["PJM"], "PA": ["PJM"], "NJ": ["PJM"], "MD": ["PJM"], "DE": ["PJM"], "DC": ["PJM"],
    "VA": ["PJM"], "WV": ["PJM"], "KY": ["PJM", "MISO"], "NC": ["SOUTHEAST", "PJM"],
    "NY": ["NYISO"], "MA": ["ISONE"], "CT": ["ISONE"], "RI": ["ISONE"], "NH": ["ISONE"],
    "VT": ["ISONE"], "ME": ["ISONE"], "WA": ["WEST"], "OR": ["WEST"], "ID": ["WEST"],
    "MT": ["WEST", "MISO"], "WY": ["WEST", "SPP"], "NV": ["WEST", "CAISO"], "UT": ["WEST"],
    "AZ": ["WEST"], "CO": ["WEST", "SPP"], "GA": ["SOUTHEAST"], "AL": ["SOUTHEAST"],
    "SC": ["SOUTHEAST"], "TN": ["SOUTHEAST"], "FL": ["FLORIDA"],
}
ISO_FALLBACK_HUB = {"CAISO": "SP15", "ERCOT": "HB_NORTH", "PJM": "WESTERN_HUB",
                    "MISO": "ILLINOIS_HUB", "SPP": "SPP_SOUTH_HUB", "NYISO": "ZONE_G_HUDSON_VL",
                    "ISONE": ".H.INTERNAL_HUB", "WEST": "PALO_VERDE", "SOUTHEAST": "INTO_SOUTHERN",
                    "FLORIDA": "FRCC"}
# Region keys in solar_value_lbnl.csv for each market.
LBNL_REGION = {"CAISO": "CAISO", "ERCOT": "ERCOT", "SPP": "SPP", "MISO": "MISO", "PJM": "PJM",
               "NYISO": "NYISO", "ISONE": "ISONE"}


def _dist2(lat, lon, lat2, lon2) -> float:
    k = math.cos(math.radians((lat + lat2) / 2))
    return ((lon - lon2) * k) ** 2 + (lat - lat2) ** 2


def hub_for_location(lat: float, lon: float, state: str | None) -> tuple[str | None, str | None]:
    """(iso, hub) for a site. State picks the candidate markets; nearest hub wins.

    Returns (None, None) outside the US or when the state is unknown.
    """
    st = (state or "").strip().upper()
    if len(st) != 2 or st not in STATE_MARKETS:
        return None, None
    best, bestd = (None, None), float("inf")
    markets = STATE_MARKETS[st]
    for rank, iso in enumerate(markets):
        for hub, (hlat, hlon, _gs, _steo) in HUBS[iso].items():
            # prefer the state's dominant market: penalize secondary markets
            d = _dist2(lat, lon, hlat, hlon) * (1.0 if rank == 0 else 2.5)
            if d < bestd:
                best, bestd = (iso, hub), d
    return best


# --------------------------------------------------------------------------------- data
@lru_cache(maxsize=1)
def _hub_table() -> pd.DataFrame:
    df = pd.read_csv(HUB_FILE, dtype={"hub": str, "iso": str})
    return df


@lru_cache(maxsize=1)
def lbnl_solar_value() -> pd.DataFrame:
    return pd.read_csv(LBNL_FILE)


def _lbnl_vf(region: str, year: int | None = None) -> tuple[float, int] | None:
    df = lbnl_solar_value()
    d = df[(df["region"] == region) & (df["metric"] == "value_factor")]
    if year is not None:
        d = d[d["year"] == year]
    if d.empty:
        return None
    r = d.sort_values("year").iloc[-1]
    return float(r["value"]), int(r["year"])


def default_capture_ratio(iso: str | None) -> tuple[float, str]:
    """(capture ratio, explanation) from LBNL stated value factors."""
    reg = LBNL_REGION.get(iso or "")
    if reg:
        v = _lbnl_vf(reg)
        if v:
            cr = min(v[0], 1.0)
            return cr, (f"LBNL {v[1]} {reg} solar value factor {v[0]:.2f}"
                        + (" (capped at 1.0)" if v[0] > 1 else ""))
    v = _lbnl_vf("US")
    return v[0], f"LBNL {v[1]} US-average solar value factor (no ISO-specific value bundled)"


def history(iso: str, hub: str, include_forecast: bool = False) -> pd.DataFrame:
    """Annual history for a hub: DataFrame[year, avg_lmp, solar_capture_ratio,
    solar_capture_price, source] (empty if no bundled data for that hub)."""
    df = _hub_table()
    d = df[(df["iso"] == iso) & (df["hub"] == hub)].copy()
    if not include_forecast:
        d = d[d["value_type"] == "actual"]
    cols = ["year", "avg_lmp", "solar_capture_ratio", "solar_capture_price", "source"]
    if d.empty:
        return pd.DataFrame(columns=cols)
    reg = LBNL_REGION.get(iso)
    crs = []
    for y in d["year"]:
        v = _lbnl_vf(reg, int(y)) if reg else None
        crs.append(min(v[0], 1.0) if v else float("nan"))
    d["solar_capture_ratio"] = crs
    d["solar_capture_price"] = d["avg_lmp"] * d["solar_capture_ratio"]
    d["source"] = d["source_id"].map(lambda s: SOURCES.get(s, s)) + " [" + d["value_type"] + "]"
    return d.sort_values("year")[cols].reset_index(drop=True)


def _reference_series(iso: str, hub: str) -> tuple[pd.DataFrame, str, str]:
    """(history, hub used, note): the hub itself, else the ISO's STEO hub as a proxy."""
    h = history(iso, hub)
    if not h.empty:
        return h, hub, f"{iso} {hub}"
    fb = ISO_FALLBACK_HUB.get(iso)
    if fb and fb != hub:
        h = history(iso, fb)
        if not h.empty:
            return h, fb, f"{iso} {fb} (proxy for {hub}: no bundled history)"
    return h, hub, ""


def build_curve(iso: str, hub: str, start_year: int, n_years: int, method: str = "recent_avg",
                lookback: int = 3, escalator_pct: float = 2.0,
                capture_ratio: float | None = None, return_meta: bool = False):
    """Solar capture-price curve ($/MWh) for ``n_years`` starting at ``start_year``.

    method:
      * "recent_avg": average of the last ``lookback`` actual years (fewer if fewer exist),
        escalated at ``escalator_pct``/yr from the midpoint of those years to each year.
      * "last": last actual year, escalated the same way.
      * "steo": STEO forecast for years it covers, then escalated from the last STEO year.
    The hub price is multiplied by ``capture_ratio`` (default: ``default_capture_ratio``).
    Falls back to the ISO's STEO hub when the hub has no bundled history. Raises ValueError if
    no data exist for the ISO.
    """
    h, used_hub, ref = _reference_series(iso, hub)
    if h.empty:
        raise ValueError(f"No bundled price history for {iso} {hub}")
    if capture_ratio is None:
        capture_ratio, cr_note = default_capture_ratio(iso)
    else:
        cr_note = "user input"
    g = 1 + escalator_pct / 100.0
    base_years: dict[int, float] = {}
    if method == "steo":
        full = history(iso, used_hub, include_forecast=True)
        base_years = dict(zip(full["year"].astype(int), full["avg_lmp"].astype(float)))
        last_y = max(base_years)
        anchor_y, anchor_p = last_y, base_years[last_y]
    else:
        hh = h.tail(1 if method == "last" else max(1, int(lookback)))
        anchor_p = float(hh["avg_lmp"].mean())
        anchor_y = float(hh["year"].mean())
    curve = []
    for i in range(int(n_years)):
        y = int(start_year) + i
        p = base_years.get(y, anchor_p * g ** (y - anchor_y))
        curve.append(round(p * capture_ratio, 2))
    if return_meta:
        return curve, {"reference": ref, "anchor_year": anchor_y, "anchor_price": anchor_p,
                       "capture_ratio": capture_ratio, "capture_ratio_source": cr_note,
                       "method": method}
    return curve


def bess_spread_history(iso: str) -> pd.DataFrame:
    """Average daily top-4 minus bottom-4 hour spread by year. No published series could be
    fetched for bundling, so this returns an empty frame; compute it locally from hourly
    prices with ``daily_spread_from_hourly``."""
    return pd.DataFrame(columns=["year", "avg_tb4_spread", "source"])


def daily_spread_from_hourly(df: pd.DataFrame, time_col: str = "time", price_col: str = "lmp",
                             n: int = 4) -> pd.DataFrame:
    """Annual average of daily (mean of top-n hours - mean of bottom-n hours) from hourly data."""
    d = df[[time_col, price_col]].copy()
    d[time_col] = pd.to_datetime(d[time_col])
    d["date"] = d[time_col].dt.date
    spread = d.groupby("date")[price_col].apply(
        lambda s: s.nlargest(n).mean() - s.nsmallest(n).mean())
    out = spread.groupby(pd.to_datetime(spread.index).year).mean()
    return pd.DataFrame({"year": out.index, "avg_tb4_spread": out.values,
                         "source": "computed from hourly prices"})


# --------------------------------------------------------------------- optional live fetch
_GS_ISO = {"CAISO": "CAISO", "ERCOT": "Ercot", "PJM": "PJM", "MISO": "MISO", "SPP": "SPP",
           "NYISO": "NYISO", "ISONE": "ISONE"}


def fetch_gridstatus_annual(iso: str, location: str | None = None, years=None,
                            market: str = "DAY_AHEAD_HOURLY") -> pd.DataFrame:
    """Annual average LMP (and daily TB4 spread) for one hub via ``gridstatus``.

    Runs on a machine with internet access and ``pip install gridstatus``. Some ISOs need API
    keys in env vars (e.g. PJM_API_KEY). ``location`` defaults to the gridstatus name in HUBS
    for the ISO's fallback hub; a HUBS key (e.g. "HB_WEST") is also accepted. Returns
    DataFrame[iso, hub, year, avg_lmp, avg_tb4_spread, price_basis, value_type, source_id];
    years that fail are skipped. Raises RuntimeError if gridstatus is missing.
    """
    try:
        import gridstatus  # type: ignore
    except Exception as e:  # noqa: BLE001
        raise RuntimeError("gridstatus is not installed: pip install gridstatus") from e
    if iso not in _GS_ISO:
        raise ValueError(f"gridstatus does not cover {iso}")
    hub_key = location if location in HUBS.get(iso, {}) else None
    if hub_key is None and location is None:
        hub_key = ISO_FALLBACK_HUB[iso]
    gs_loc = HUBS[iso][hub_key][2] if hub_key else location
    years = list(years or range(2015, pd.Timestamp.today().year))
    client = getattr(gridstatus, _GS_ISO[iso])()
    rows = []
    for y in years:
        try:
            df = client.get_lmp(start=f"{y}-01-01", end=f"{y + 1}-01-01", market=market,
                                locations=[gs_loc])
            if df is None or df.empty:
                continue
            tcol = "Interval Start" if "Interval Start" in df.columns else df.columns[0]
            if "Location" in df.columns:
                df = df[df["Location"] == gs_loc]
            sp = daily_spread_from_hourly(df, tcol, "LMP")
            rows.append({"iso": iso, "hub": hub_key or gs_loc, "year": y,
                         "avg_lmp": round(float(df["LMP"].mean()), 2),
                         "avg_tb4_spread": round(float(sp["avg_tb4_spread"].mean()), 2),
                         "price_basis": f"gridstatus {market} time-weighted average",
                         "value_type": "actual", "source_id": "gridstatus"})
        except Exception:  # noqa: BLE001  - one bad year shouldn't kill the run
            continue
    return pd.DataFrame(rows)


def eia_ice_annual(xlsx_paths_or_urls, peak_only: bool = True) -> pd.DataFrame:
    """Annual average of EIA's ICE daily on-peak index prices per hub.

    Pass local paths or URLs of the yearly files listed at
    https://www.eia.gov/electricity/wholesale/ (e.g. .../archive/ice_electric-2024final.xlsx).
    Columns are matched loosely ("Price hub", "Trade date", "Wtd avg price $/MWh").
    Returns DataFrame[hub_ice, year, avg_price, n_days].
    """
    frames = []
    for p in xlsx_paths_or_urls:
        try:
            df = pd.read_excel(p)
        except Exception:  # noqa: BLE001
            continue
        cols = {c.lower().strip(): c for c in df.columns}
        hub_c = next((cols[c] for c in cols if "hub" in c), None)
        date_c = next((cols[c] for c in cols if "trade date" in c), None)
        price_c = next((cols[c] for c in cols if "wtd avg" in c), None)
        if not (hub_c and date_c and price_c):
            continue
        frames.append(pd.DataFrame({"hub_ice": df[hub_c], "date": pd.to_datetime(df[date_c]),
                                    "price": pd.to_numeric(df[price_c], errors="coerce")}))
    if not frames:
        return pd.DataFrame(columns=["hub_ice", "year", "avg_price", "n_days"])
    d = pd.concat(frames).dropna()
    d["year"] = d["date"].dt.year
    out = d.groupby(["hub_ice", "year"])["price"].agg(["mean", "count"]).reset_index()
    return out.rename(columns={"mean": "avg_price", "count": "n_days"})


def save_history(rows: pd.DataFrame) -> None:
    """Merge fetched rows (hub_prices_annual.csv schema) into the bundled CSV."""
    cur = pd.read_csv(HUB_FILE, dtype={"hub": str, "iso": str})
    keep = ["iso", "hub", "year", "avg_lmp", "price_basis", "value_type", "source_id"]
    new = rows[keep]
    merged = pd.concat([cur, new]).drop_duplicates(["iso", "hub", "year", "source_id"],
                                                    keep="last")
    merged.sort_values(["iso", "hub", "year"]).to_csv(HUB_FILE, index=False)
    _hub_table.cache_clear()
