# Solar + Storage Site Planner (v1 draft)

Draw a site on a satellite map, and the app screens it (acreage, slope, setbacks), lays out
fixed-tilt or single-axis-tracker PV rows plus a BESS/substation pad, estimates production
with P50/P75/P90/P99, finds the nearest substation / transmission line, runs a project-finance
model, and exports:

* **Excel finance model** with live formulas (blue = inputs). Covers capex, construction loan
  with IDC, term debt sculpted to DSCR on P50 and P99, PPA vs merchant (with an editable
  merchant price curve row), BESS tolling or arbitrage revenue, ITC (transfer or self-use) and
  MACRS, annual cash flows, project and equity IRR. The P-case dropdown is on `Summary!B4`.
* **CIM deck**: a 9-slide landscape PowerPoint (cover, teaser, site, energy, interconnection,
  financing, cash flows, risks, assumptions) with editable native charts. A portrait PDF and a
  Word version are also available.
* **Layout GeoJSON** (opens in Google Earth Pro / QGIS) and a project JSON.

**v2 adds:**
* Basic and Advanced option panels on the main page.
* A tax structure choice before you generate the model: ITC or PTC, monetized by transfer,
  a tax equity partnership flip, or self-use. There is also a "None" incentive regime for
  non-US projects, with straight-line depreciation.
* Energy community lookup and domestic content (+10) adders.
* Wetland and FEMA flood-zone exclusions.
* A ranked interconnection picker with voltage-based gen-tie, POI and upgrade-risk costs.
* A 3D view.
* Historical merchant prices that you can turn into a merchant curve.

**v3/v4 adds:**
* The CIM as a landscape PowerPoint deck.
* OpCo term loan, HoldCo back-leverage, or both.
* Construction loan term conversion, an ITC bridge loan and equity funding timing (including LC-backed).
* Separate contracted and merchant DSCRs and discount rates, plus a lender merchant haircut.
* DSRA and O&M reserves, a cash sweep and a lock-up test.
* LLCR, PLCR, P90/P99 DSCRs, terminal value and decommissioning.
* An IRR sensitivity grid.
* Worldwide locations: production comes from PVGIS when PVWatts doesn't cover the site.

Example outputs are in `examples/`, for a ~890-acre demo site in Kings County, CA.

## Run it

You need Python 3.10+ (3.11–3.13 tested).

```bash
cd solar-site-planner
python3 -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py               # opens http://localhost:8501
```

Or double-click `run.command` (macOS) or `run.bat` (Windows). The first run sets up the venv.

Optional: get a free NREL API key at <https://developer.nrel.gov/signup/>, then either
`export NREL_API_KEY=...` before launching or paste it in the sidebar. Without a key, the app
uses NREL's `DEMO_KEY`, which is rate limited to a few calls per hour. After that it falls back
to an offline estimate.

## Workflow

1. Search an address or `lat, lon` in the sidebar, or use the 🔍 on the map. You can also
   click **Load demo site**.
2. Draw a polygon or rectangle with the map's draw tools, any shape. Drop a 📍 marker if you
   want to pin the BESS/substation pad location.
3. Set the layout, storage, production and interconnection inputs in the sidebar, then click
   **Run analysis**.
4. Review the Layout, Production, Interconnection and Finance tabs. Finance inputs update
   live; re-run the analysis after changing layout or site inputs.
5. On the **Exports** tab, build and download the Excel model, CIM PDF and CIM Word file.

### Interactive site editor

The site map defaults to the **Interactive editor** (switch to **Classic draw** above the map for the
old folium tools). It is a custom Streamlit component on MapLibre GL, bundled in
`components/site_editor/frontend/`, so it needs no CDN.

- **Select** (V): click a block, keep-out or BESS yard, drag to move, drag the orange handle to
  rotate (rows rotate with it), drag the white corner handles to reshape, and drag the faint
  mid-edge handles to add a corner. Arrow keys nudge by 1 m (10 m with Shift).
- **Snap** (on by default) snaps to other shapes' corners and edges, to 5° steps, and to the
  parcel's edge bearings when rotating.
- **Block / Rect** (B / R) add array blocks, **Keep-out** (K) draws a keep-out polygon and
  **Paint** (P) brushes keep-outs.
- Trackers are shown as continuous row "belts" (trackers end to end on one axis), not single
  objects. Click a row to see its tracker and module counts, kWdc, length and power block. Use
  **Remove row** to drop it, which adds a keep-out over the row so the layout engine leaves it empty.
  Rows move and rotate with their block.
- **3D** (3) tilts the map with AWS terrain, extruded trackers, BESS containers and substation.
- The inspector shows each block's area, MWdc, rows and heading yield factor, and has a
  heading slider plus **Auto heading**, **Align to edge**, **Duplicate** and **Delete**.
- Undo and redo with Ctrl+Z and Ctrl+Shift+Z.

Each finished edit goes back to Python as block polygons, headings, keep-outs and the BESS yard.
The app re-runs `core.site.layout_rows` from cached terrain and screens and sends the new trackers.
While you drag, the block's trackers move with it as a preview. If map tiles are blocked on your
network, tick **Use downloaded site image** to use a single satellite image instead.

## Data sources

| What | Source | Key? |
|---|---|---|
| Satellite / terrain basemaps | Esri World Imagery, Esri Hillshade, OpenTopoMap, OSM | no |
| Geocoding | OSM Nominatim (and the map's built-in geocoder) | no |
| Elevation / slope | AWS Terrain Tiles (Terrarium; USGS 3DEP/NED in the US) | no |
| Solar production | NREL PVWatts v8 (NSRDB TMY), bifacial, backtracking for trackers | free key recommended |
| Production fallback | Built-in table of ~75 US GHI reference points (approximate) | no |
| Substations / lines | OSM via the Overpass API, then HIFLD transmission lines as a fallback | no |
| Production outside the US | EU JRC PVGIS 5.3 | no |
| Wetlands | USFWS National Wetlands Inventory; OSM wetland/water polygons elsewhere | no |
| Flood zones | FEMA NFHL (Special Flood Hazard Areas), US only | no |
| Energy communities | see `data/energy_community/SOURCE.md` | no |
| Merchant history | see `data/merchant/SOURCE.md`; optional live `gridstatus` fetch | no |
| 3D view | deck.gl TerrainLayer (AWS elevation + Esri imagery), or an offline DEM mesh | no |
| Queue context | ISO/utility queue snapshots from `Wolsen21/QueueDashboard` (`data/queue/`) | no |

## Key assumptions (also printed in the app, the Excel model and the CIM)

* **P-values.** P-values are normal one-year values: Pxx = P50 × (1 − z·σ). Total σ is
  √(IAV² + model²). The defaults are IAV 5% and model 3%, so σ ≈ 5.8%. The z-scores are
  P75 0.674, P90 1.282 and P99 2.326. 10-year P90/P99 values are also shown.
* **Layout.** Trackers run north-south in 1-in-portrait; fixed tilt runs east-west in
  2-in-portrait. Pitch = collector width / GCR. A packing factor (default 88%) allows for roads
  and pads. There is a 30 m perimeter setback. Slopes above the limit are excluded, and for
  fixed tilt so are north-facing slopes above a lower limit. Trees are assumed cleared.
  Wetlands (NWI / OSM) and FEMA flood zones are screened when the services respond; parcel
  lines are **not** screened.
* **Engineering layout** (default on; Advanced → Layout). Inside each buildable block it lays
  a perimeter road and spine roads every ~320 m, then places whole trackers (1P, 3 × 28 modules,
  ~99 m, with 2- and 1-string fill units) or 2P fixed tables of 56 modules. A tracker or table
  is dropped where the ground grade along it exceeds the axis-slope limit (10% by default).
  Trackers are grouped into ~4 MWac power blocks around inverter/MV skids on the roads. The BESS
  yard holds the project substation, 5 MWh 20-ft containers and PCS units. The gen-tie is routed
  from the substation to the POI on a least-cost grid that avoids keep-outs and penalises
  wetlands, flood zones and steep ground; that routed length feeds the model. Quantities
  (trackers, modules, piles, roads, fence, DC/MV cable, containers) show on the Layout tab and
  go into the Layout GeoJSON. All of this is screening-grade, not civil or electrical design.
  `LayoutResult.eng` holds every object in lon/lat as JSON.
* **BESS + substation pad.** The pad is ~0.012 ac/MWh plus 1.5 ac. It goes next to the POI,
  or wherever you drop a marker.
* **Interconnection.** The POI is the nearest mapped substation ≥ the minimum kV, or a line tap
  if a line is less than half the distance. Distance is the routed gen-tie when the engineering
  layout is on, otherwise straight-line. Hosting capacity and
  upgrade costs are not studied; the upgrade cost is a screening estimate to confirm.
* **Finance.** Inputs are 2025-26 US utility-scale benchmarks, each with a typical range and
  source on the Excel Inputs sheet (and in the app's input help). Deal terms (PPA, toll, land,
  interconnection, tax-equity flip year / DRO, construction start) are flagged yellow as
  project-specific. Debt is the lesser of the P50 and P99 DSCR-sculpted amounts and the gearing cap.
  Tax credits (ITC/PTC) can be sold by transfer, used in a tax equity flip, or self-used; the
  depreciable basis is reduced by 50% of the ITC and depreciation is 5-yr MACRS (straight-line
  for the "None" regime). Optional OpCo debt and/or HoldCo back-leverage, DSRA and O&M reserves,
  cash sweep, lock-up test and terminal value are all set under Advanced options.

## Project layout

```
app.py                 Streamlit UI
core/schema.py         shared project dict + default finance inputs + assumption notes
core/terrain.py        terrain tiles -> DEM -> slope/aspect
core/site.py           projection, buildable area, blocks, row layout, BESS pad
core/engineering.py    trackers/tables, roads, power blocks, BESS yard, gen-tie routing, fence
core/resource.py       PVWatts + fallback + P-values
core/interconnect.py   geocoding, Overpass/HIFLD grid search, queue context
core/finance.py        Python finance model (mirrors the Excel model)
core/excel_model.py    live-formula Excel workbook builder
core/cim.py            CIM PDF / Word + site plan image
components/site_editor interactive MapLibre site editor (Streamlit component, JS bundled)
tests/                 pytest suite (python -m pytest -q)
data/queue/            interconnection queue snapshots
examples/              sample Excel / CIM outputs
```

## Known limitations / next steps

* The 3D view is a schematic (tables, containers, poles on the terrain), not a photoreal
  render. If "Satellite terrain" shows blank (it needs unpkg.com plus the tile servers), switch
  the Ground setting to "Elevation mesh".
* The engineering layout has no string/cable sizing, voltage drop, grading or drainage design,
  and objects can't yet be dragged on the map (an editor is in progress).
* Slope screening is 10–20 m DEM based. Get a survey before design.
* Tax equity flip: yield-based (or fixed-year) flip, 704(b) capital accounts with book = tax,
  50% ITC capital-account reduction, DRO plus the TE's share of minimum gain from OpCo debt,
  loss reallocation / QIO with chargeback, optional buyout at the flip. Sizing re-runs the
  pre-flip stream with the capital-account limits (no circular references). Not modelled:
  separate tax vs book capital accounts, outside basis, Section 704(c) and the ITC recapture
  schedule; post-flip minimum-gain chargeback is approximated by the QIO floor.
* PV credit eligibility follows a simple OBBBA (2025) test (construction started by 7/4/2026, or
  in service by end-2027). Confirm with tax counsel.
* Interconnection costs are voltage-class rules of thumb, not study results.
* Flood screening is US-only. Wetland screening outside the US relies on OSM and is incomplete.
