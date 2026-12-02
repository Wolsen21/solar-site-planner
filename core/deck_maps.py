"""Aerial map renders for the CIM deck: cover image, regional context map and site plan.

Each function takes a :class:`core.imagery.Basemap` (satellite image in Web Mercator) and
draws vector overlays with matplotlib so lines and labels are anti-aliased. When no basemap is
available the callers fall back to the vector-only site plan in ``core.cim``.
"""
from __future__ import annotations

import math

import matplotlib

matplotlib.use("Agg")
import matplotlib.patheffects as pe  # noqa: E402
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
from PIL import Image, ImageEnhance  # noqa: E402

from .imagery import Basemap  # noqa: E402

AMBER = "#F2A51A"
TEAL = "#2EC4B6"
NAVY = "#0B1F3A"
WHITE = "#FFFFFF"
HALO = [pe.withStroke(linewidth=2.6, foreground=(0, 0, 0, 0.75))]


def _g(d, *keys, default=None):
    for k in keys:
        if not isinstance(d, dict) or d.get(k) is None:
            return default
        d = d[k]
    return d


def _fig(bm: Basemap, width_in: float, dim: float = 0.0):
    w, h = bm.img.size
    img = bm.img
    if dim:
        img = ImageEnhance.Brightness(img).enhance(1 - dim)
    fig = plt.figure(figsize=(width_in, width_in * h / w), dpi=w / width_in)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.imshow(img, extent=(0, w, h, 0), interpolation="lanczos")
    ax.set_xlim(0, w)
    ax.set_ylim(h, 0)
    ax.axis("off")
    return fig, ax


def _xy(bm, pts):
    arr = np.array([bm.to_px(p[0], p[1]) for p in pts])
    return arr[:, 0], arr[:, 1]


def _scale_bar(ax, bm: Basemap, fs: float, loc="ll"):
    w, h = bm.img.size
    m_per_px = bm.ground_width_m / w
    target = bm.ground_width_m * 0.18
    mi = target / 1609.34
    nice_mi = [0.1, 0.25, 0.5, 1, 2, 5, 10, 20, 50]
    v = min(nice_mi, key=lambda x: abs(x - mi))
    px = v * 1609.34 / m_per_px
    x0, y0 = w * 0.035, h * 0.94
    ax.plot([x0, x0 + px], [y0, y0], color=WHITE, lw=2.2, solid_capstyle="butt", path_effects=HALO)
    for xx in (x0, x0 + px):
        ax.plot([xx, xx], [y0 - h * 0.012, y0 + h * 0.012], color=WHITE, lw=1.4, path_effects=HALO)
    ax.text(x0 + px / 2, y0 - h * 0.022, f"{v:g} mi", color=WHITE, fontsize=fs, ha="center", va="bottom",
            path_effects=HALO, fontweight="bold")


def _north(ax, bm, fs):
    w, h = bm.img.size
    x, y = w * 0.955, h * 0.07
    ax.annotate("", xy=(x, y - h * 0.03), xytext=(x, y + h * 0.035),
                arrowprops=dict(arrowstyle="-|>,head_width=0.35,head_length=0.7", color=WHITE, lw=1.6),
                path_effects=HALO)
    ax.text(x, y - h * 0.035, "N", color=WHITE, fontsize=fs, ha="center", va="bottom", fontweight="bold",
            path_effects=HALO)


def _attrib(ax, bm, fs):
    w, h = bm.img.size
    txt = bm.attribution + (f" · {bm.note}" if bm.note else "")
    ax.text(w * 0.995, h * 0.993, txt, color=(1, 1, 1, 0.85), fontsize=fs, ha="right", va="bottom",
            path_effects=[pe.withStroke(linewidth=1.8, foreground=(0, 0, 0, 0.6))])


def _label(ax, x, y, text, fs, color=WHITE, dx=10, dy=-10, ha="left", weight="bold"):
    ax.annotate(text, (x, y), xytext=(dx, dy), textcoords="offset points", color=color, fontsize=fs,
                ha=ha, va="center", fontweight=weight, path_effects=HALO)


def cover_image(bm: Basemap, project: dict, path: str, width_in: float = 13.333) -> str:
    """Full-bleed cover: aerial with a navy gradient from the left and a faint site outline."""
    w, h = bm.img.size
    base = ImageEnhance.Color(bm.img).enhance(0.85)
    base = ImageEnhance.Brightness(base).enhance(0.8)
    # left-to-right navy gradient (opaque -> transparent) plus a gentle bottom vignette
    xs = np.linspace(0, 1, w)
    a = np.clip(1.05 - xs * 1.35, 0, 0.93) ** 1.15
    alpha = np.tile(a, (h, 1))
    ys = np.linspace(0, 1, h)[:, None]
    alpha = np.maximum(alpha, np.clip((ys - 0.72) * 1.6, 0, 0.55))
    navy = np.array([11, 31, 58], dtype=float)
    arr = np.asarray(base, dtype=float)
    out = arr * (1 - alpha[..., None]) + navy * alpha[..., None]
    img = Image.fromarray(out.astype("uint8"))
    bm2 = Basemap(img, bm.bounds, bm.source, bm.attribution, bm.note)
    fig, ax = _fig(bm2, width_in)
    poly = _g(project, "site", "polygon_lonlat")
    if poly:
        x, y = _xy(bm2, poly)
        ax.fill(x, y, color=AMBER, alpha=0.18, lw=0)
        ax.plot(x, y, color=AMBER, lw=2.0)
    _attrib(ax, bm2, 6)
    fig.savefig(path, dpi=fig.dpi, **({"pil_kwargs": {"quality": 86}} if path.endswith(".jpg") else {}))
    plt.close(fig)
    return path


def context_map(bm: Basemap, project: dict, path: str, width_in: float = 7.0) -> str:
    """Regional map: site outline, POI candidates, selected POI and gen-tie, scale bar."""
    fig, ax = _fig(bm, width_in, dim=0.12)
    fs = 8.5
    poly = _g(project, "site", "polygon_lonlat")
    ic = _g(project, "interconnection", default={})
    site_c = None
    if poly:
        x, y = _xy(bm, poly)
        ax.fill(x, y, color=AMBER, alpha=0.35, lw=0)
        ax.plot(x, y, color=AMBER, lw=1.8)
        site_c = (x[:-1].mean(), y[:-1].mean())
    alts = _g(ic, "alternatives", default=[]) or []
    sel = (_g(ic, "lon"), _g(ic, "lat"))
    for a in alts:
        if a.get("lon") is None or (a.get("lon"), a.get("lat")) == sel:
            continue
        px, py = bm.to_px(a["lon"], a["lat"])
        ax.scatter([px], [py], s=28, marker="s" if a.get("kind") == "substation" else "D",
                   facecolor=WHITE, edgecolor=NAVY, lw=0.8, zorder=5)
        kv = a.get("voltage_kv")
        _label(ax, px, py, f"{kv:.0f} kV" if kv else "kV n/a", fs - 1.5, dx=6, dy=6, weight="normal")
    if sel[0] is not None:
        px, py = bm.to_px(*sel)
        bess = _g(project, "storage", "location_lonlat")
        start = bm.to_px(*bess) if bess else site_c
        if start:
            ax.plot([start[0], px], [start[1], py], color=TEAL, lw=1.8, ls=(0, (4, 2)), path_effects=HALO)
        ax.scatter([px], [py], s=120, marker="*", facecolor=TEAL, edgecolor=WHITE, lw=0.8, zorder=6)
        kv = _num(_g(ic, "voltage_kv"))
        _label(ax, px, py, f"POI · {kv:.0f} kV" if kv else "POI", fs, color=WHITE)
    if site_c:
        _label(ax, site_c[0], site_c[1], _g(project, "name", default="Site"), fs + 1, dx=14, dy=14)
    _scale_bar(ax, bm, fs - 1)
    _north(ax, bm, fs - 1)
    _attrib(ax, bm, 5.5)
    fig.savefig(path, dpi=fig.dpi, **({"pil_kwargs": {"quality": 86}} if path.endswith(".jpg") else {}))
    plt.close(fig)
    return path


def site_map(bm: Basemap, project: dict, path: str, rows_lonlat=None, width_in: float = 6.0,
             layout: bool = True) -> str:
    """Close-up aerial: boundary, optional array rows and BESS yard."""
    fig, ax = _fig(bm, width_in, dim=0.05 if layout else 0.0)
    fs = 8
    poly = _g(project, "site", "polygon_lonlat")
    if layout and rows_lonlat:
        # draw each row at its true table width (pitch x GCR) so the array reads like real panels
        m_per_px = bm.ground_width_m / bm.img.size[0]
        pitch = _num(_g(project, "design", "row_pitch_m")) or 6.0
        gcr = _num(_g(project, "design", "gcr")) or 0.35
        width_px = pitch * gcr / m_per_px
        lw = max(0.15, width_px * 72 / fig.dpi)
        step = 1 if pitch / m_per_px >= 1.6 else 2
        for r in rows_lonlat[::step]:
            x, y = _xy(bm, r)
            ax.plot(x, y, color="#1E3A5F", lw=lw * step ** 0.5, alpha=0.92, solid_capstyle="butt")
    if poly:
        x, y = _xy(bm, poly)
        if not layout:
            ax.fill(x, y, color=AMBER, alpha=0.12, lw=0)
        ax.plot(x, y, color=AMBER, lw=2.0, path_effects=[pe.withStroke(linewidth=3.2, foreground=(0, 0, 0, 0.5))])
    lo = _g(project, "layout_objects") if layout else None
    if lo:
        m_per_px = bm.ground_width_m / bm.img.size[0]
        for r in lo.get("roads") or []:
            x, y = _xy(bm, r["line_lonlat"])
            ax.plot(x, y, color="#C8B48A", lw=max(0.6, r.get("width_m", 6) / m_per_px * 72 / fig.dpi),
                    alpha=0.95, solid_capstyle="butt", zorder=4)
        for b in lo.get("bess") or []:
            x, y = _xy(bm, b["polygon_lonlat"])
            ax.fill(x, y, color=TEAL if b.get("kind") == "container" else WHITE, lw=0, zorder=6)
        sub = lo.get("substation")
        if sub and sub.get("polygon_lonlat"):
            x, y = _xy(bm, sub["polygon_lonlat"])
            ax.fill(x, y, color="#8E6BD8", alpha=0.9, lw=0.6, edgecolor=WHITE, zorder=6)
            _label(ax, sum(x) / len(x), sum(y) / len(y), "SUB", fs, dx=8, dy=8)
        for k in lo.get("skids") or []:
            x, y = bm.to_px(*k)
            ax.plot([x], [y], "s", ms=2.4, color=AMBER, mec="none", zorder=7)
        g = lo.get("gentie")
        if g and g.get("line_lonlat"):
            x, y = _xy(bm, g["line_lonlat"])
            ax.plot(x, y, color="#FF2D95", lw=1.8, ls=(0, (5, 3)), zorder=7)
    bess = _g(project, "storage", "location_lonlat")
    if layout and bess and _g(project, "storage", "enabled") and not (lo and lo.get("bess")):
        bx, by = bm.to_px(*bess)
        acres = _num(_g(project, "storage", "acres")) or 3.0
        side_m = math.sqrt(acres * 4046.86)
        side_px = side_m / (bm.ground_width_m / bm.img.size[0])
        ax.add_patch(plt.Rectangle((bx - side_px / 2, by - side_px / 2), side_px, side_px, facecolor=TEAL,
                                   edgecolor=WHITE, lw=0.8, zorder=6))
        _label(ax, bx, by, "BESS", fs, dx=8, dy=-8)
    _scale_bar(ax, bm, fs - 1)
    _north(ax, bm, fs - 1)
    _attrib(ax, bm, 5.5)
    fig.savefig(path, dpi=fig.dpi, **({"pil_kwargs": {"quality": 86}} if path.endswith(".jpg") else {}))
    plt.close(fig)
    return path


def _num(x):
    try:
        v = float(x)
        return v if v == v else None
    except (TypeError, ValueError):
        return None
