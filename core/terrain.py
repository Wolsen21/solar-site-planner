"""Elevation and slope from AWS Terrain Tiles (Terrarium encoding).

Source: https://registry.opendata.aws/terrain-tiles/  (no API key). In the US the tiles are
built from USGS 3DEP / NED (~10 m) resampled to the web-mercator tile grid. At zoom 14 the
pixel size is ~9.5 m x cos(latitude), which is plenty for a screening-level slope map.

Elevation (m) = R * 256 + G + B / 256 - 32768
"""
from __future__ import annotations

import io
import math
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass

import numpy as np
import requests
from PIL import Image

TILE_URL = "https://s3.amazonaws.com/elevation-tiles-prod/terrarium/{z}/{x}/{y}.png"
TILE_SIZE = 256
HEADERS = {"User-Agent": "solar-site-planner/0.1 (screening tool)"}


def lonlat_to_tile(lon: float, lat: float, z: int) -> tuple[float, float]:
    n = 2 ** z
    x = (lon + 180.0) / 360.0 * n
    lat_r = math.radians(lat)
    y = (1.0 - math.asinh(math.tan(lat_r)) / math.pi) / 2.0 * n
    return x, y


def tile_to_lonlat(x: float, y: float, z: int) -> tuple[float, float]:
    n = 2 ** z
    lon = x / n * 360.0 - 180.0
    lat = math.degrees(math.atan(math.sinh(math.pi * (1 - 2 * y / n))))
    return lon, lat


def _fetch_tile(z: int, x: int, y: int, session: requests.Session) -> np.ndarray:
    r = session.get(TILE_URL.format(z=z, x=x, y=y), headers=HEADERS, timeout=30)
    r.raise_for_status()
    img = np.asarray(Image.open(io.BytesIO(r.content)).convert("RGB"), dtype=np.float64)
    return img[..., 0] * 256.0 + img[..., 1] + img[..., 2] / 256.0 - 32768.0


@dataclass
class DEM:
    elev: np.ndarray        # (rows, cols) metres
    z: int
    x0: int                 # tile-pixel origin (global pixel coords at zoom z)
    y0: int
    pixel_m: float          # ground pixel size in metres (at site latitude)

    def pixel_lonlat(self, col: np.ndarray, row: np.ndarray):
        """Lon/lat of pixel centres (vectorised)."""
        n = 2 ** self.z * TILE_SIZE
        gx = self.x0 + col + 0.5
        gy = self.y0 + row + 0.5
        lon = gx / n * 360.0 - 180.0
        lat = np.degrees(np.arctan(np.sinh(np.pi * (1 - 2 * gy / n))))
        return lon, lat

    def lonlat_to_pixel(self, lon, lat):
        n = 2 ** self.z * TILE_SIZE
        lon = np.asarray(lon, dtype=float)
        lat = np.radians(np.asarray(lat, dtype=float))
        gx = (lon + 180.0) / 360.0 * n
        gy = (1.0 - np.arcsinh(np.tan(lat)) / np.pi) / 2.0 * n
        return gx - self.x0 - 0.5, gy - self.y0 - 0.5


def choose_zoom(bounds: tuple[float, float, float, float], max_tiles: int = 36) -> int:
    lon_min, lat_min, lon_max, lat_max = bounds
    for z in (14, 13, 12, 11, 10):
        x1, y1 = lonlat_to_tile(lon_min, lat_max, z)
        x2, y2 = lonlat_to_tile(lon_max, lat_min, z)
        if (int(x2) - int(x1) + 1) * (int(y2) - int(y1) + 1) <= max_tiles:
            return z
    return 10


def fetch_dem(bounds: tuple[float, float, float, float], z: int | None = None,
              pad_deg: float = 0.002) -> DEM:
    """Download and mosaic Terrarium tiles covering bounds (lon_min, lat_min, lon_max, lat_max)."""
    lon_min, lat_min, lon_max, lat_max = bounds
    lon_min -= pad_deg; lat_min -= pad_deg; lon_max += pad_deg; lat_max += pad_deg
    z = z or choose_zoom((lon_min, lat_min, lon_max, lat_max))
    tx1, ty1 = (int(v) for v in lonlat_to_tile(lon_min, lat_max, z))
    tx2, ty2 = (int(v) for v in lonlat_to_tile(lon_max, lat_min, z))
    xs, ys = range(tx1, tx2 + 1), range(ty1, ty2 + 1)
    mosaic = np.zeros((len(ys) * TILE_SIZE, len(xs) * TILE_SIZE))
    with requests.Session() as s, ThreadPoolExecutor(max_workers=8) as pool:
        jobs = {(i, j): pool.submit(_fetch_tile, z, x, y, s)
                for j, y in enumerate(ys) for i, x in enumerate(xs)}
        for (i, j), fut in jobs.items():
            mosaic[j * TILE_SIZE:(j + 1) * TILE_SIZE, i * TILE_SIZE:(i + 1) * TILE_SIZE] = fut.result()
    lat_c = (lat_min + lat_max) / 2
    pixel_m = 2 * math.pi * 6378137.0 * math.cos(math.radians(lat_c)) / (2 ** z * TILE_SIZE)
    return DEM(elev=mosaic, z=z, x0=tx1 * TILE_SIZE, y0=ty1 * TILE_SIZE, pixel_m=pixel_m)


def slope_aspect(dem: DEM, smooth: bool = True) -> tuple[np.ndarray, np.ndarray]:
    """Return (slope_pct, aspect_deg) arrays. Aspect: 0 = north-facing, 180 = south-facing."""
    e = dem.elev
    if smooth:  # 3x3 mean filter: terrarium tiles have quantisation noise on flat ground
        p = np.pad(e, 1, mode="edge")
        e = sum(p[i:i + e.shape[0], j:j + e.shape[1]] for i in range(3) for j in range(3)) / 9.0
    dz_dy, dz_dx = np.gradient(e, dem.pixel_m)   # rows increase southward
    slope_pct = np.hypot(dz_dx, dz_dy) * 100.0
    # downslope direction: -grad. Row axis points south, so north component = +dz_dy
    aspect = (np.degrees(np.arctan2(-dz_dx, dz_dy)) + 360.0) % 360.0
    return slope_pct, aspect
