"""Visual identity for the Streamlit app: dark, high-contrast, energy-forward.

``inject_css()`` restyles Streamlit's widgets (type, buttons, tabs, metrics, sidebar).
``hero()`` draws the landing hero (full-bleed satellite image of utility-scale solar with a
gradient, headline, capability strip and workflow cards) before a site has been analysed,
and a compact project bar with headline KPIs afterwards.

Hero image: Copernicus Sentinel-2 true colour (open data), utility-scale solar in the
San Joaquin Valley, CA (assets/hero.jpg).
"""
from __future__ import annotations

import base64
import html
import os
from functools import lru_cache

import streamlit as st

ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
SUN = "#FFB21E"
VOLT = "#3DF5C3"


@lru_cache(maxsize=1)
def _hero_b64() -> str:
    p = os.path.join(ASSETS, "hero.jpg")
    if not os.path.exists(p):
        return ""
    with open(p, "rb") as f:
        return base64.b64encode(f.read()).decode()


CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@400;500;600;700&family=Inter:wght@400;500;600&family=JetBrains+Mono:wght@400;600&display=swap');
:root {
  --bg: #07090C; --panel: #0E1217; --panel2: #131922; --line: rgba(255,255,255,0.08);
  --ink: #E9EEF4; --mute: #8B97A8; --sun: %(sun)s; --volt: %(volt)s;
}
html, body, [class*="css"], .stApp { font-family: 'Inter', system-ui, sans-serif; }
.stApp { background: var(--bg); }
h1, h2, h3, h4 { font-family: 'Space Grotesk', 'Inter', sans-serif !important; letter-spacing: -0.02em; }
[data-testid="stHeader"] { background: rgba(7,9,12,0.6); backdrop-filter: blur(8px); }
.block-container { padding-top: 1.2rem; max-width: 1500px; }

/* start box (address search) */
.st-key-start_box { background: linear-gradient(180deg, rgba(255,178,30,.07), rgba(255,178,30,.015));
  border: 1px solid rgba(255,178,30,.35) !important; border-radius: 4px; padding: 6px 4px; }
.st-key-start_box h5 { color: var(--amber, #FFB21E); letter-spacing: .02em; }
/* sidebar */
section[data-testid="stSidebar"] { background: #0A0D12; border-right: 1px solid var(--line); }
section[data-testid="stSidebar"] h1 { font-size: 1.05rem; text-transform: uppercase; letter-spacing: .18em; }

/* buttons: sharp, uppercase, tracked */
.stButton > button, .stDownloadButton > button, [data-testid="stFormSubmitButton"] > button {
  border-radius: 2px; text-transform: uppercase; letter-spacing: .12em; font-size: .74rem; font-weight: 600;
  border: 1px solid rgba(255,255,255,0.18); background: transparent; color: var(--ink);
  transition: all .15s ease; padding: .55rem 1rem;
}
.stButton > button:hover, .stDownloadButton > button:hover { border-color: var(--sun); color: var(--sun); }
.stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"] {
  background: var(--sun); color: #0A0A0A; border-color: var(--sun);
}
.stButton > button[kind="primary"]:hover { background: #FFC44D; color: #000; }

/* tabs */
.stTabs [data-baseweb="tab-list"] { gap: 0; border-bottom: 1px solid var(--line); }
.stTabs [data-baseweb="tab"] {
  text-transform: uppercase; letter-spacing: .14em; font-size: .72rem; font-weight: 600; color: var(--mute);
  padding: .8rem 1.1rem;
}
.stTabs [aria-selected="true"] { color: var(--ink) !important; }
.stTabs [data-baseweb="tab-highlight"] { background: var(--sun); height: 2px; }

/* metrics as instrument cards */
[data-testid="stMetric"] {
  background: linear-gradient(180deg, var(--panel2), var(--panel)); border: 1px solid var(--line);
  border-left: 2px solid var(--sun); padding: .7rem .9rem; border-radius: 2px;
}
[data-testid="stMetricLabel"] p { text-transform: uppercase; letter-spacing: .12em; font-size: .68rem !important; color: var(--mute); }
[data-testid="stMetricValue"] { font-family: 'Space Grotesk', sans-serif; font-weight: 600; }
[data-testid="stExpander"] details { border: 1px solid var(--line); border-radius: 2px; background: var(--panel); }
[data-testid="stExpander"] summary p { font-weight: 600; letter-spacing: .02em; }
.stDataFrame { border: 1px solid var(--line); }
[data-baseweb="input"], [data-baseweb="select"] > div { border-radius: 2px !important; }
hr { border-color: var(--line); }

/* hero */
.ssp-hero {
  position: relative; overflow: hidden; border: 1px solid var(--line); margin: 0 0 1.4rem 0;
  min-height: 460px; display: flex; align-items: flex-end;
  background-image: linear-gradient(90deg, rgba(7,9,12,0.97) 0%%, rgba(7,9,12,0.88) 32%%, rgba(7,9,12,0.35) 70%%, rgba(7,9,12,0.15) 100%%),
                    linear-gradient(0deg, rgba(7,9,12,0.95) 0%%, rgba(7,9,12,0) 45%%),
                    url('data:image/jpeg;base64,%(img)s');
  background-size: cover; background-position: center 40%%;
}
.ssp-hero::after { /* survey grid */
  content: ""; position: absolute; inset: 0; pointer-events: none;
  background-image: linear-gradient(rgba(255,255,255,0.035) 1px, transparent 1px),
                    linear-gradient(90deg, rgba(255,255,255,0.035) 1px, transparent 1px);
  background-size: 56px 56px; mask-image: linear-gradient(90deg, black, transparent 75%%);
}
.ssp-inner { position: relative; z-index: 2; padding: 3.2rem 3rem 2.4rem 3rem; width: 100%%; }
.ssp-eyebrow { font-family: 'JetBrains Mono', monospace; font-size: .74rem; letter-spacing: .22em; color: var(--sun);
  text-transform: uppercase; display: flex; align-items: center; gap: .6rem; }
.ssp-eyebrow .dot { width: 8px; height: 8px; border-radius: 50%%; background: var(--volt); box-shadow: 0 0 12px var(--volt);
  animation: ssp-pulse 2.4s ease-in-out infinite; }
@keyframes ssp-pulse { 0%%,100%% { opacity: 1 } 50%% { opacity: .35 } }
.ssp-h1 { font-family: 'Space Grotesk', sans-serif; font-weight: 700; color: #fff; text-transform: uppercase;
  font-size: clamp(2.4rem, 5.6vw, 4.9rem); line-height: .95; letter-spacing: -0.035em; margin: 1rem 0 1rem 0; }
.ssp-h1 span { color: transparent; -webkit-text-stroke: 1.5px rgba(255,255,255,0.85); }
.ssp-sub { color: #C3CCD8; font-size: 1.06rem; max-width: 640px; line-height: 1.55; }
.ssp-strip { display: grid; grid-template-columns: repeat(4, minmax(0,1fr)); margin-top: 2.2rem;
  border-top: 1px solid rgba(255,255,255,0.14); max-width: 980px; }
.ssp-strip div { padding: .9rem 1.2rem .2rem 0; }
.ssp-strip b { display: block; font-family: 'Space Grotesk', sans-serif; font-size: 1.7rem; color: #fff; font-weight: 600; }
.ssp-strip small { font-family: 'JetBrains Mono', monospace; font-size: .66rem; letter-spacing: .14em; color: var(--mute);
  text-transform: uppercase; }
.ssp-credit { position: absolute; right: .8rem; bottom: .5rem; z-index: 2; font-size: .62rem; color: rgba(255,255,255,.45);
  font-family: 'JetBrains Mono', monospace; }
.ssp-steps { display: grid; grid-template-columns: repeat(4, minmax(0,1fr)); gap: 1px; background: var(--line);
  border: 1px solid var(--line); margin: 0 0 1.6rem 0; }
.ssp-step { background: var(--panel); padding: 1.15rem 1.2rem 1.25rem 1.2rem; }
.ssp-step .n { font-family: 'JetBrains Mono', monospace; color: var(--sun); font-size: .72rem; letter-spacing: .18em; }
.ssp-step h4 { color: #fff; margin: .45rem 0 .35rem 0; font-size: 1.05rem; text-transform: uppercase; letter-spacing: .02em; }
.ssp-step p { color: var(--mute); font-size: .86rem; margin: 0; line-height: 1.45; }
.ssp-bar { display: flex; flex-wrap: wrap; align-items: flex-end; justify-content: space-between; gap: 1rem;
  border-bottom: 1px solid var(--line); padding: 2.2rem 0 1rem 0; margin-bottom: 1rem; }
.ssp-bar h1 { font-family: 'Space Grotesk', sans-serif; text-transform: uppercase; font-size: 2.1rem; margin: .2rem 0 0 0;
  color: #fff; letter-spacing: -0.02em; }
.ssp-chips { display: flex; gap: .5rem; flex-wrap: wrap; }
.ssp-chip { border: 1px solid var(--line); background: var(--panel); padding: .45rem .75rem; border-radius: 2px; }
.ssp-chip b { font-family: 'Space Grotesk', sans-serif; color: #fff; font-size: 1.05rem; }
.ssp-chip small { display: block; font-family: 'JetBrains Mono', monospace; font-size: .6rem; letter-spacing: .14em;
  color: var(--mute); text-transform: uppercase; }
.ssp-chip.hot { border-color: var(--sun); }
.ssp-chip.hot b { color: var(--sun); }
@media (max-width: 900px) {
  .ssp-inner { padding: 2rem 1.3rem 1.6rem 1.3rem; }
  .ssp-strip, .ssp-steps { grid-template-columns: repeat(2, minmax(0,1fr)); }
  .ssp-credit { position: static; display: block; padding: 0 1.3rem .7rem 1.3rem; }
  .ssp-hero { flex-direction: column; align-items: stretch; justify-content: flex-end; }
}
</style>
"""


def inject_css() -> None:
    st.markdown(CSS % {"sun": SUN, "volt": VOLT, "img": _hero_b64()}, unsafe_allow_html=True)


STEPS = [
    ("01", "Locate", "Search any address or coordinates worldwide on satellite, terrain and street basemaps."),
    ("02", "Draw", "Trace the parcel. Setbacks, slope, wetlands and flood zones are carved out automatically."),
    ("03", "Analyze", "Tracker or fixed-tilt layout, BESS yard, P50–P99 energy and ranked points of interconnection."),
    ("04", "Export", "Live-formula Excel project-finance model and a banker-style CIM deck with site aerials."),
]


def hero(project_name: str = "") -> None:
    """Landing hero, shown until a site has been analysed."""
    st.markdown(f"""
<div class="ssp-hero"><div class="ssp-inner">
  <div class="ssp-eyebrow"><span class="dot"></span>Solar + storage · site intelligence</div>
  <div class="ssp-h1">Parcel to<br><span>term sheet.</span></div>
  <div class="ssp-sub">Draw a site on satellite imagery and get a terrain-aware layout, bankable energy cases,
  interconnection options, a live project-finance model and an investor-ready CIM — in minutes, not weeks.</div>
  <div class="ssp-strip">
    <div><b>P50–P99</b><small>Exceedance energy</small></div>
    <div><b>50-yr</b><small>Live Excel model</small></div>
    <div><b>15-slide</b><small>Banker-style CIM</small></div>
    <div><b>Global</b><small>NREL · PVGIS resource</small></div>
  </div>
</div><div class="ssp-credit">Imagery: contains modified Copernicus Sentinel-2 data</div></div>
<div class="ssp-steps">{''.join(f'<div class="ssp-step"><div class="n">{n}</div><h4>{h}</h4><p>{p}</p></div>' for n, h, p in STEPS)}</div>
""", unsafe_allow_html=True)


def project_bar(project_name: str, place: str, chips: list[tuple[str, str]]) -> None:
    """Compact header once a site has been analysed: name, place and KPI chips."""
    chips_html = "".join(
        f'<div class="ssp-chip{" hot" if i == len(chips) - 1 else ""}"><small>{html.escape(k)}</small>'
        f'<b>{html.escape(v)}</b></div>' for i, (k, v) in enumerate(chips))
    st.markdown(f"""
<div class="ssp-bar"><div><div class="ssp-eyebrow"><span class="dot"></span>{html.escape(place or 'Site analysed')}</div>
<h1>{html.escape(project_name)}</h1></div><div class="ssp-chips">{chips_html}</div></div>
""", unsafe_allow_html=True)
