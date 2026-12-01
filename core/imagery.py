"""Satellite / aerial basemaps for the CIM deck, site plan renders and the app.

Providers, tried in order (first that works wins):

* ``google``    Google Maps Static API, satellite map type. Only used when a key is supplied
                (``GOOGLE_MAPS_API_KEY`` env var / Streamlit secret / argument). Your key, your
                Google Maps Platform terms; attribution "Imagery (c) Google" is stamped on the image.
* ``esri``      Esri World Imagery tiles (no key). Attribution "Esri, Maxar, Earthstar
                Geographics" is stamped on the image. Default for the app.
* ``sentinel2`` Copernicus Sentinel-2 L2A true colour (10 m) from the public AWS Open Data
                bucket. Coarser, but open data and global. Needs the optional ``rasterio`` and
                ``mgrs`` packages; silently skipped without them.

Everything is returned in Web Mercator (EPSG:3857) so overlays (site boundary, layout rows,
gen-tie, POI) can be drawn with :meth:`Basemap.to_px`.
"""
from __future__ import annotations

import io
import json
import math
import os
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import date
from functools import lru_cache

import requests
from PIL import Image

R = 6378137.0
UA = {"User-Agent": "solar-site-planner/1.0 (screening tool)"}
ESRI_URL = "https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}"
GOOGLE_URL = "https://maps.googleapis.com/maps/api/staticmap"
S2_BUCKET = "https://sentinel-cogs.s3.us-west-2.amazonaws.com"
ATTRIB = {
    "google": "Imagery © Google",
    "esri": "Imagery © Esri, Maxar, Earthstar Geographics",
    "sentinel2": "Contains modified Copernicus Sentinel-2 data",
}


def merc(lon: float, lat: float) -> tuple[float, float]:
    lat = max(min(lat, 85.0), -85.0)
    return R * math.radians(lon), R * math.log(math.tan(math.pi / 4 + math.radians(lat) / 2))


def unmerc(x: float, y: float) -> tuple[float, float]:
    return math.degrees(x / R), math.degrees(2 * math.atan(math.exp(y / R)) - math.pi / 2)


@dataclass
class Basemap:
    img: Image.Image
    bounds: tuple[float, float, float, float]      # x0, y0, x1, y1 (EPSG:3857 m)
    source: str
    attribution: str
    note: str = ""
    meta: dict = field(default_factory=dict)

    def to_px(self, lon: float, lat: float) -> tuple[float, float]:
        x, y = merc(lon, lat)
        x0, y0, x1, y1 = self.bounds
        w, h = self.img.size
        return (x - x0) / (x1 - x0) * w, (y1 - y) / (y1 - y0) * h

    @property
    def ground_width_m(self) -> float:
        x0, y0, x1, y1 = self.bounds
        lat = unmerc(0, (y0 + y1) / 2)[1]
        return (x1 - x0) * math.cos(math.radians(lat))


def view_bounds(lon: float, lat: float, half_width_m: float, aspect: float = 1.0):
    """Mercator bounds centred on (lon, lat), ``half_width_m`` ground metres east-west,
    height = width / aspect."""
    cx, cy = merc(lon, lat)
    k = 1 / max(math.cos(math.radians(lat)), 0.05)
    hw = half_width_m * k
    hh = hw / aspect
    return cx - hw, cy - hh, cx + hw, cy + hh


def bounds_for_polygon(poly_lonlat, pad: float = 0.25, aspect: float = 1.0, min_half_m: float = 600):
    xs, ys = zip(*(merc(p[0], p[1]) for p in poly_lonlat))
    cx, cy = (min(xs) + max(xs)) / 2, (min(ys) + max(ys)) / 2
    w, h = (max(xs) - min(xs)) * (1 + 2 * pad), (max(ys) - min(ys)) * (1 + 2 * pad)
    lat = unmerc(cx, cy)[1]
    w = max(w, 2 * min_half_m / max(math.cos(math.radians(lat)), 0.05))
    if w / h < aspect:
        w = h * aspect
    else:
        h = w / aspect
    return cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2


def _crop_resize(mosaic: Image.Image, mb, bounds, px_w: int) -> Image.Image:
    """Crop mosaic (with mercator bounds ``mb``) to ``bounds`` and resize to px_w wide."""
    W, H = mosaic.size
    x0, y0, x1, y1 = bounds
    mx0, my0, mx1, my1 = mb
    left = (x0 - mx0) / (mx1 - mx0) * W
    right = (x1 - mx0) / (mx1 - mx0) * W
    top = (my1 - y1) / (my1 - my0) * H
    bot = (my1 - y0) / (my1 - my0) * H
    out_h = int(round(px_w * (y1 - y0) / (x1 - x0)))
    return mosaic.crop((int(left), int(top), int(math.ceil(right)), int(math.ceil(bot)))).resize(
        (px_w, out_h), Image.LANCZOS)


# ------------------------------------------------------------------------------------ Esri
def _esri(bounds, px_w: int, timeout: float) -> Basemap:
    x0, y0, x1, y1 = bounds
    world = 2 * math.pi * R
    res = (x1 - x0) / px_w
    z = int(min(18, max(1, math.ceil(math.log2(world / (256 * res))))))
    while True:
        n = 2 ** z
        tx0, tx1 = int((x0 + world / 2) / world * n), int((x1 + world / 2) / world * n)
        ty0, ty1 = int((world / 2 - y1) / world * n), int((world / 2 - y0) / world * n)
        if (tx1 - tx0 + 1) * (ty1 - ty0 + 1) <= 64 or z <= 1:
            break
        z -= 1
    tiles = [(tx, ty) for ty in range(ty0, ty1 + 1) for tx in range(tx0, tx1 + 1)]

    def get(t):
        r = requests.get(ESRI_URL.format(z=z, x=t[0], y=t[1]), headers=UA, timeout=timeout)
        r.raise_for_status()
        return t, Image.open(io.BytesIO(r.content)).convert("RGB")

    mosaic = Image.new("RGB", ((tx1 - tx0 + 1) * 256, (ty1 - ty0 + 1) * 256))
    with ThreadPoolExecutor(8) as ex:
        for (tx, ty), im in ex.map(get, tiles):
            mosaic.paste(im, ((tx - tx0) * 256, (ty - ty0) * 256))
    ts = world / n
    mb = (tx0 * ts - world / 2, world / 2 - (ty1 + 1) * ts, (tx1 + 1) * ts - world / 2, world / 2 - ty0 * ts)
    return Basemap(_crop_resize(mosaic, mb, bounds, px_w), bounds, "esri", ATTRIB["esri"], meta={"zoom": z})


# ---------------------------------------------------------------------------------- Google
def _google(bounds, px_w: int, key: str, timeout: float) -> Basemap:
    x0, y0, x1, y1 = bounds
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    world = 2 * math.pi * R
    # 640 logical px max per side at scale=2 (1280 real px); pick the largest zoom that fits
    span = max(x1 - x0, (y1 - y0))
    z = int(max(1, min(20, math.floor(math.log2(world * 600 / (256 * span))))))
    lon, lat = unmerc(cx, cy)
    r = requests.get(GOOGLE_URL, params={"center": f"{lat:.6f},{lon:.6f}", "zoom": z, "size": "640x640",
                                          "scale": 2, "maptype": "satellite", "key": key},
                     headers=UA, timeout=timeout)
    if r.status_code != 200 or not r.headers.get("content-type", "").startswith("image"):
        raise RuntimeError(f"Google Static Maps {r.status_code}: {r.text[:120]}")
    im = Image.open(io.BytesIO(r.content)).convert("RGB")
    res = world / (256 * 2 ** z) / 2                     # mercator m per real pixel (scale=2)
    W, H = im.size
    mb = (cx - W / 2 * res, cy - H / 2 * res, cx + W / 2 * res, cy + H / 2 * res)
    # Google's logo strip sits in the bottom ~25 px; keep it (attribution) by not over-cropping
    return Basemap(_crop_resize(im, mb, bounds, px_w), bounds, "google", ATTRIB["google"], meta={"zoom": z})


# ------------------------------------------------------------------------------ Sentinel-2
def _s2_scene(lon: float, lat: float, timeout: float, max_months: int = 18) -> tuple[str, dict]:
    return _s2_scene_cached(round(lon, 2), round(lat, 2), timeout, max_months)


@lru_cache(maxsize=32)
def _s2_scene_cached(lon: float, lat: float, timeout: float, max_months: int) -> tuple[str, dict]:
    import mgrs  # optional
    code = mgrs.MGRS().toMGRS(lat, lon, MGRSPrecision=0)
    zone, band, sq = code[:-3], code[-3], code[-2:]
    best = None
    today = date.today()
    for back in range(1, max_months + 1):
        y, m = today.year, today.month - back
        while m <= 0:
            y, m = y - 1, m + 12
        prefix = f"sentinel-s2-l2a-cogs/{int(zone)}/{band}/{sq}/{y}/{m}/"
        r = requests.get(f"{S2_BUCKET}/?list-type=2&prefix={prefix}&delimiter=/", headers=UA, timeout=timeout)
        r.raise_for_status()
        import re
        for scene in re.findall(r"<Prefix>([^<]*_L2A/)</Prefix>", r.text):
            sid = scene.rstrip("/").split("/")[-1]
            try:
                item = requests.get(f"{S2_BUCKET}/{scene}{sid}.json", headers=UA, timeout=timeout).json()
            except Exception:  # noqa: BLE001
                continue
            pr = item.get("properties", {})
            bb = item.get("bbox") or [0, 0, 0, 0]
            if not (bb[0] + 0.05 < lon < bb[2] - 0.05 and bb[1] + 0.05 < lat < bb[3] - 0.05):
                continue
            cc = float(pr.get("eo:cloud_cover", 100))
            nd = float(pr.get("s2:nodata_pixel_percentage", 0) or 0)
            score = cc + nd / 10
            if best is None or score < best[0]:
                best = (score, f"{S2_BUCKET}/{scene}TCI.tif", {"scene": sid, "cloud_cover_pct": cc,
                                                                "date": pr.get("datetime", "")[:10]})
        if best and best[0] < 1.0:
            break
    if not best:
        raise RuntimeError("no clear Sentinel-2 scene found")
    return best[1], best[2]


def _sentinel2(bounds, px_w: int, timeout: float) -> Basemap:
    import numpy as np
    import rasterio  # optional
    from rasterio.enums import Resampling
    from rasterio.vrt import WarpedVRT
    from rasterio.windows import from_bounds

    lon, lat = unmerc((bounds[0] + bounds[2]) / 2, (bounds[1] + bounds[3]) / 2)
    url, meta = _s2_scene(lon, lat, timeout)
    out_h = int(round(px_w * (bounds[3] - bounds[1]) / (bounds[2] - bounds[0])))
    with rasterio.Env(GDAL_DISABLE_READDIR_ON_OPEN="EMPTY_DIR", CPL_VSIL_CURL_ALLOWED_EXTENSIONS=".tif"):
        with rasterio.open(url) as src, WarpedVRT(src, crs="EPSG:3857", resampling=Resampling.bilinear) as vrt:
            win = from_bounds(*bounds, transform=vrt.transform)
            arr = vrt.read(indexes=[1, 2, 3], window=win, out_shape=(3, out_h, px_w),
                           resampling=Resampling.cubic)
    arr = arr.astype("float32")
    # gentle contrast stretch (TCI is already 8-bit true colour, often a little flat)
    lo, hi = np.percentile(arr[arr > 0], [1, 99.5]) if (arr > 0).any() else (0, 255)
    arr = np.clip((arr - lo) / max(hi - lo, 1) * 255 * 1.0, 0, 255) ** 1.0
    im = Image.fromarray(np.moveaxis(arr.astype("uint8"), 0, -1), "RGB")
    note = f"Sentinel-2 {meta['date']} ({meta['cloud_cover_pct']:.1f}% cloud)"
    return Basemap(im, bounds, "sentinel2", ATTRIB["sentinel2"], note=note, meta=meta)


# --------------------------------------------------------------------------------- public
def google_key() -> str | None:
    k = os.environ.get("GOOGLE_MAPS_API_KEY")
    if k:
        return k
    try:
        import streamlit as st
        return st.secrets.get("GOOGLE_MAPS_API_KEY") or None
    except Exception:  # noqa: BLE001
        return None


def fetch_basemap(bounds, px_w: int = 1600, providers=("google", "esri", "sentinel2"),
                  key: str | None = None, timeout: float = 12) -> Basemap | None:
    """First provider that returns an image for ``bounds`` (EPSG:3857), or None."""
    errors = []
    for p in providers:
        try:
            if p == "google":
                k = key or google_key()
                if not k:
                    continue
                return _google(bounds, px_w, k, timeout)
            if p == "esri":
                return _esri(bounds, px_w, timeout)
            if p == "sentinel2":
                return _sentinel2(bounds, px_w, max(timeout, 30))
        except Exception as exc:  # noqa: BLE001
            errors.append(f"{p}: {str(exc)[:80]}")
    fetch_basemap.last_errors = errors
    return None


fetch_basemap.last_errors = []


def cache_key(bounds, px_w, providers) -> str:
    return json.dumps([round(b) for b in bounds] + [px_w, list(providers)])
