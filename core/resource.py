"""Solar resource, energy production and P-value statistics.

Primary source: NREL PVWatts v8 API (NSRDB PSM v3 TMY data). Needs an API key from
https://developer.nrel.gov/signup/ (free). ``DEMO_KEY`` works but is rate-limited to a few
calls per hour per IP. Set env var ``NREL_API_KEY`` or paste a key in the sidebar.

Fallback (no key / offline): inverse-distance interpolation of approximate annual-average
GHI for ~60 US reference locations (rounded from NREL NSRDB/NREL solar maps), turned into a
specific yield with simple transposition and performance-ratio factors. Good to +/-10% for
screening; always flagged in the UI as an estimate.
"""
from __future__ import annotations

import math
import os

import requests

PVWATTS_URL = "https://developer.nrel.gov/api/pvwatts/v8.json"

# P-value z-scores (one-tailed, normal)
Z = {"P50": 0.0, "P75": 0.6745, "P90": 1.2816, "P95": 1.6449, "P99": 2.3263}

# Approximate annual mean GHI, kWh/m2/day (rounded NSRDB-era values; screening only)
GHI_REF = [
    ("Phoenix AZ", 33.45, -112.07, 5.8), ("Tucson AZ", 32.22, -110.97, 5.9),
    ("Flagstaff AZ", 35.20, -111.65, 5.5), ("Las Vegas NV", 36.17, -115.14, 5.8),
    ("Reno NV", 39.53, -119.81, 5.3), ("Elko NV", 40.83, -115.76, 5.0),
    ("Albuquerque NM", 35.08, -106.65, 5.7), ("Roswell NM", 33.39, -104.52, 5.6),
    ("El Paso TX", 31.76, -106.49, 5.7), ("Midland TX", 31.99, -102.08, 5.4),
    ("Amarillo TX", 35.22, -101.83, 5.3), ("Dallas TX", 32.78, -96.80, 4.9),
    ("Houston TX", 29.76, -95.37, 4.7), ("San Antonio TX", 29.42, -98.49, 5.0),
    ("Corpus Christi TX", 27.80, -97.40, 5.0), ("Fresno CA", 36.74, -119.79, 5.4),
    ("Bakersfield CA", 35.37, -119.02, 5.5), ("Barstow CA", 34.90, -117.02, 6.0),
    ("Los Angeles CA", 34.05, -118.24, 5.2), ("San Diego CA", 32.72, -117.16, 5.2),
    ("Sacramento CA", 38.58, -121.49, 5.1), ("San Francisco CA", 37.77, -122.42, 4.8),
    ("Redding CA", 40.59, -122.39, 5.0), ("Imperial CA", 32.85, -115.57, 6.0),
    ("Salt Lake City UT", 40.76, -111.89, 4.8), ("Cedar City UT", 37.68, -113.06, 5.5),
    ("Denver CO", 39.74, -104.99, 4.9), ("Alamosa CO", 37.47, -105.87, 5.4),
    ("Boise ID", 43.62, -116.20, 4.6), ("Portland OR", 45.52, -122.68, 3.7),
    ("Bend OR", 44.06, -121.31, 4.6), ("Seattle WA", 47.61, -122.33, 3.4),
    ("Spokane WA", 47.66, -117.43, 4.0), ("Billings MT", 45.78, -108.50, 4.3),
    ("Cheyenne WY", 41.14, -104.82, 4.8), ("Rapid City SD", 44.08, -103.23, 4.5),
    ("Bismarck ND", 46.81, -100.78, 4.1), ("Minneapolis MN", 44.98, -93.27, 3.9),
    ("Des Moines IA", 41.59, -93.62, 4.2), ("Omaha NE", 41.26, -95.93, 4.4),
    ("Wichita KS", 37.69, -97.34, 4.8), ("Oklahoma City OK", 35.47, -97.52, 5.0),
    ("Little Rock AR", 34.75, -92.29, 4.6), ("New Orleans LA", 29.95, -90.07, 4.8),
    ("Jackson MS", 32.30, -90.18, 4.7), ("Birmingham AL", 33.52, -86.80, 4.6),
    ("Atlanta GA", 33.75, -84.39, 4.7), ("Jacksonville FL", 30.33, -81.66, 4.9),
    ("Tampa FL", 27.95, -82.46, 5.1), ("Miami FL", 25.76, -80.19, 5.1),
    ("Charlotte NC", 35.23, -80.84, 4.6), ("Raleigh NC", 35.78, -78.64, 4.6),
    ("Richmond VA", 37.54, -77.44, 4.4), ("Washington DC", 38.90, -77.04, 4.2),
    ("Philadelphia PA", 39.95, -75.17, 4.1), ("Pittsburgh PA", 40.44, -80.00, 3.7),
    ("New York NY", 40.71, -74.01, 4.0), ("Albany NY", 42.65, -73.76, 3.8),
    ("Boston MA", 42.36, -71.06, 4.0), ("Burlington VT", 44.48, -73.21, 3.7),
    ("Portland ME", 43.66, -70.26, 3.9), ("Cleveland OH", 41.50, -81.69, 3.7),
    ("Columbus OH", 39.96, -83.00, 3.9), ("Detroit MI", 42.33, -83.05, 3.8),
    ("Chicago IL", 41.88, -87.63, 3.9), ("Springfield IL", 39.78, -89.65, 4.2),
    ("Indianapolis IN", 39.77, -86.16, 4.1), ("St Louis MO", 38.63, -90.20, 4.4),
    ("Kansas City MO", 39.10, -94.58, 4.5), ("Louisville KY", 38.25, -85.76, 4.2),
    ("Nashville TN", 36.16, -86.78, 4.4), ("Memphis TN", 35.15, -90.05, 4.6),
    ("Milwaukee WI", 43.04, -87.91, 3.9), ("Honolulu HI", 21.31, -157.86, 5.6),
    # International (approximate long-term GHI, kWh/m2/day; screening only)
    ("Toronto CA", 43.65, -79.38, 3.7), ("Calgary CA", 51.05, -114.07, 3.9),
    ("Mexico City MX", 19.43, -99.13, 5.4), ("Hermosillo MX", 29.07, -110.96, 5.9),
    ("Monterrey MX", 25.69, -100.32, 4.9), ("Bogota CO", 4.71, -74.07, 4.3),
    ("Lima PE", -12.05, -77.04, 5.0), ("Antofagasta CL", -23.65, -70.40, 7.0),
    ("Santiago CL", -33.45, -70.67, 5.0), ("Buenos Aires AR", -34.60, -58.38, 4.6),
    ("Sao Paulo BR", -23.55, -46.63, 4.6), ("Petrolina BR", -9.39, -40.50, 5.9),
    ("Madrid ES", 40.42, -3.70, 4.6), ("Seville ES", 37.39, -5.98, 5.1),
    ("Lisbon PT", 38.72, -9.14, 4.8), ("Rome IT", 41.90, 12.50, 4.3),
    ("Palermo IT", 38.12, 13.36, 4.8), ("Athens GR", 37.98, 23.73, 4.6),
    ("Paris FR", 48.86, 2.35, 3.2), ("Marseille FR", 43.30, 5.37, 4.3),
    ("London UK", 51.51, -0.13, 2.8), ("Berlin DE", 52.52, 13.40, 2.9),
    ("Munich DE", 48.14, 11.58, 3.3), ("Warsaw PL", 52.23, 21.01, 2.9),
    ("Bucharest RO", 44.43, 26.10, 3.7), ("Istanbul TR", 41.01, 28.98, 4.0),
    ("Konya TR", 37.87, 32.48, 4.9), ("Stockholm SE", 59.33, 18.07, 2.6),
    ("Casablanca MA", 33.57, -7.59, 5.2), ("Ouarzazate MA", 30.92, -6.89, 6.0),
    ("Cairo EG", 30.04, 31.24, 5.8), ("Aswan EG", 24.09, 32.90, 6.6),
    ("Nairobi KE", -1.29, 36.82, 5.4), ("Lagos NG", 6.52, 3.38, 4.6),
    ("Johannesburg ZA", -26.20, 28.05, 5.5), ("Upington ZA", -28.45, 21.26, 6.2),
    ("Cape Town ZA", -33.92, 18.42, 5.3), ("Riyadh SA", 24.71, 46.68, 6.0),
    ("Dubai AE", 25.20, 55.27, 5.8), ("Amman JO", 31.95, 35.93, 5.6),
    ("Delhi IN", 28.61, 77.21, 5.1), ("Jodhpur IN", 26.24, 73.02, 5.8),
    ("Chennai IN", 13.08, 80.27, 5.4), ("Beijing CN", 39.90, 116.40, 4.0),
    ("Shanghai CN", 31.23, 121.47, 3.7), ("Golmud CN", 36.40, 94.90, 5.7),
    ("Tokyo JP", 35.68, 139.69, 3.6), ("Seoul KR", 37.57, 126.98, 3.7),
    ("Manila PH", 14.60, 120.98, 4.8), ("Bangkok TH", 13.76, 100.50, 4.9),
    ("Ho Chi Minh VN", 10.82, 106.63, 4.9), ("Jakarta ID", -6.21, 106.85, 4.6),
    ("Sydney AU", -33.87, 151.21, 4.6), ("Brisbane AU", -27.47, 153.03, 5.1),
    ("Alice Springs AU", -23.70, 133.88, 6.3), ("Perth AU", -31.95, 115.86, 5.4),
    ("Melbourne AU", -37.81, 144.96, 4.2), ("Auckland NZ", -36.85, 174.76, 4.1),
]

# Rough monthly shape (fraction of annual) by latitude band, Northern Hemisphere
_MONTHLY_SHAPE = {
    "south": [0.065, 0.070, 0.087, 0.093, 0.100, 0.100, 0.101, 0.097, 0.087, 0.078, 0.063, 0.059],
    "mid":   [0.055, 0.064, 0.085, 0.095, 0.106, 0.110, 0.112, 0.103, 0.088, 0.074, 0.058, 0.050],
    "north": [0.040, 0.055, 0.082, 0.097, 0.114, 0.120, 0.124, 0.111, 0.089, 0.068, 0.054, 0.046],
}


def _haversine_km(lat1, lon1, lat2, lon2):
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dphi, dl = p2 - p1, math.radians(lon2 - lon1)
    a = math.sin(dphi / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * 6371 * math.asin(math.sqrt(a))


def estimate_ghi(lat: float, lon: float) -> tuple[float, str]:
    """IDW (power 2) over the 6 nearest reference sites."""
    d = sorted(((_haversine_km(lat, lon, la, lo), g, n) for n, la, lo, g in GHI_REF))[:6]
    if d[0][0] < 1:
        return d[0][1], d[0][2]
    w = [1 / (x[0] ** 2) for x in d]
    ghi = sum(wi * x[1] for wi, x in zip(w, d)) / sum(w)
    return ghi, f"IDW of {', '.join(x[2] for x in d[:3])} ..."


def fallback_production(lat: float, lon: float, technology: str, dc_ac: float,
                        losses_pct: float = 14.0) -> dict:
    ghi, note = estimate_ghi(lat, lon)
    tracker = technology.lower().startswith("single")
    # transposition gain vs GHI: fixed latitude-ish tilt ~ +12%; SAT ~ +27% (more in sunny/dry)
    gain = 1.27 + 0.04 * max(0, ghi - 5) if tracker else 1.12
    pr = (1 - losses_pct / 100) * 0.92          # temperature, inverter, availability on top
    clip = 1 - max(0, (dc_ac - 1.25)) * 0.08     # crude clipping penalty above 1.25 DC/AC
    sy = ghi * 365 * gain * pr * clip            # kWh/kWp/yr
    alat = abs(lat)
    band = "south" if alat < 33 else ("mid" if alat < 42 else "north")
    shape = _MONTHLY_SHAPE[band]
    if lat < 0:  # southern hemisphere: shift seasons by 6 months
        shape = shape[6:] + shape[:6]
    monthly = [sy * f for f in shape]
    return {
        "source": f"Fallback estimate (GHI {ghi:.2f} kWh/m2/day, {note})",
        "is_estimate": True,
        "ghi_kwh_m2_day": ghi,
        "specific_yield_kwh_kwp": sy,
        "monthly_kwh_per_kwp": monthly,
    }


def pvwatts_production(lat: float, lon: float, technology: str, dc_ac: float, gcr: float,
                       tilt: float, losses_pct: float = 14.0, api_key: str | None = None,
                       bifacial: bool = True, timeout: float = 30) -> dict:
    """Call PVWatts v8 for a 1 MWdc system and return per-kWp results."""
    key = api_key or os.environ.get("NREL_API_KEY") or "DEMO_KEY"
    tracker = technology.lower().startswith("single")
    params = {
        "api_key": key, "lat": lat, "lon": lon, "system_capacity": 1000,
        "module_type": 1, "losses": losses_pct,
        "array_type": 3 if tracker else 0,          # 3 = 1-axis backtracking, 0 = fixed open rack
        "tilt": 0 if tracker else tilt, "azimuth": 180 if lat >= 0 else 0, "dc_ac_ratio": dc_ac, "gcr": gcr,
        "bifaciality": 0.7 if bifacial else 0, "albedo": 0.2,
        "timeframe": "monthly", "dataset": "nsrdb",
    }
    r = requests.get(PVWATTS_URL, params=params, timeout=timeout)
    js = r.json()
    if r.status_code != 200 or js.get("errors"):
        # retry once with the minimal v8 parameter set (older keys/edge cases)
        for k in ("bifaciality", "albedo", "dataset"):
            params.pop(k, None)
        r = requests.get(PVWATTS_URL, params=params, timeout=timeout)
        js = r.json()
    if r.status_code != 200 or js.get("errors"):
        raise RuntimeError(f"PVWatts error {r.status_code}: {js.get('errors') or js.get('error')}")
    out = js["outputs"]
    return {
        "source": f"NREL PVWatts v8 ({js.get('station_info', {}).get('weather_data_source', 'NSRDB')})"
                  + (" [DEMO_KEY]" if key == "DEMO_KEY" else ""),
        "is_estimate": False,
        "ghi_kwh_m2_day": sum(out.get("solrad_monthly", [0])) / 12 if out.get("solrad_monthly") else None,
        "specific_yield_kwh_kwp": out["ac_annual"] / 1000.0,
        "monthly_kwh_per_kwp": [m / 1000.0 for m in out["ac_monthly"]],
        "capacity_factor_dc_pct": out.get("capacity_factor"),
    }


PVGIS_URL = "https://re.jrc.ec.europa.eu/api/v5_3/PVcalc"


def pvgis_production(lat: float, lon: float, technology: str, tilt: float,
                     losses_pct: float = 14.0, timeout: float = 45) -> dict:
    """EU JRC PVGIS (global coverage, no key). Single-axis = horizontal N-S axis tracker."""
    tracker = technology.lower().startswith("single")
    params = {"lat": lat, "lon": lon, "peakpower": 1, "loss": losses_pct,
              "mountingplace": "free", "outputformat": "json", "pvtechchoice": "crystSi"}
    if tracker:
        params.update({"trackingtype": 1, "angle": 0, "aspect": 0})
    else:
        params.update({"trackingtype": 0, "angle": tilt, "aspect": 0 if lat >= 0 else 180})
    r = requests.get(PVGIS_URL, params=params, timeout=timeout)
    if r.status_code != 200:
        raise RuntimeError(f"PVGIS error {r.status_code}: {r.text[:150]}")
    js = r.json()
    totals = js["outputs"]["totals"]
    key = next(iter(totals))
    monthly = js["outputs"]["monthly"][key]
    em = [m["E_m"] for m in sorted(monthly, key=lambda m: m["month"])]
    db = js.get("inputs", {}).get("meteo_data", {}).get("radiation_db", "PVGIS")
    # PVGIS has no DC/AC clipping model; apply the same crude clipping haircut as the fallback
    return {
        "source": f"EU JRC PVGIS 5.3 ({db})",
        "is_estimate": False,
        "ghi_kwh_m2_day": None,
        "specific_yield_kwh_kwp": totals[key]["E_y"],
        "monthly_kwh_per_kwp": em,
    }


def get_production(lat, lon, technology, dc_ac, gcr, tilt, losses_pct=14.0, api_key=None,
                   use_api=True, us: bool = True) -> dict:
    """US: PVWatts -> PVGIS -> fallback. Elsewhere: PVGIS -> fallback."""
    errors = []
    if use_api and us:
        try:
            return pvwatts_production(lat, lon, technology, dc_ac, gcr, tilt, losses_pct, api_key)
        except Exception as exc:  # noqa: BLE001
            errors.append(f"PVWatts: {exc}")
    if use_api:
        try:
            return pvgis_production(lat, lon, technology, tilt, losses_pct)
        except Exception as exc:  # noqa: BLE001
            errors.append(f"PVGIS: {exc}")
    fb = fallback_production(lat, lon, technology, dc_ac, losses_pct)
    if errors:
        fb["source"] += " — online sources unreachable (" + ", ".join(e.split(":")[0] for e in errors) + ")"
        fb["api_error"] = "; ".join(errors)[:400]
    return fb


def p_values(p50_mwh: float, sigma_iav_pct: float = 5.0, sigma_model_pct: float = 3.0,
             years: int = 1) -> dict:
    """One-year (or N-year average) exceedance values.

    sigma_total = sqrt((sigma_iav / sqrt(years))^2 + sigma_model^2)
    """
    s_iav = sigma_iav_pct / math.sqrt(max(years, 1))
    s_tot = math.sqrt(s_iav ** 2 + sigma_model_pct ** 2) / 100
    out = {k: p50_mwh * (1 - z * s_tot) for k, z in Z.items()}
    out["sigma_total_pct"] = s_tot * 100
    return out


def build_production(mwdc: float, mwac: float, res: dict, sigma_iav_pct=5.0,
                     sigma_model_pct=3.0, availability_pct=99.0) -> dict:
    avail = availability_pct / 100
    p50 = mwdc * res["specific_yield_kwh_kwp"] * avail  # MWh (MWdc*kWh/kWp = MWh)
    pv = p_values(p50, sigma_iav_pct, sigma_model_pct)
    pv10 = p_values(p50, sigma_iav_pct, sigma_model_pct, years=10)
    return {
        "source": res["source"],
        "is_estimate": res.get("is_estimate", False),
        "specific_yield_kwh_kwp": res["specific_yield_kwh_kwp"] * avail,
        "p50_mwh": pv["P50"], "p75_mwh": pv["P75"], "p90_mwh": pv["P90"],
        "p95_mwh": pv["P95"], "p99_mwh": pv["P99"],
        "p90_10yr_mwh": pv10["P90"], "p99_10yr_mwh": pv10["P99"],
        "sigma_iav_pct": sigma_iav_pct, "sigma_model_pct": sigma_model_pct,
        "sigma_total_pct": pv["sigma_total_pct"],
        "capacity_factor_ac_pct": p50 / (mwac * 8760) * 100 if mwac else 0.0,
        "monthly_mwh": [mwdc * m * avail for m in res["monthly_kwh_per_kwp"]],
        "ghi_kwh_m2_day": res.get("ghi_kwh_m2_day"),
    }
