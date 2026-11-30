# Merchant price data: sources and vintage

## hub_prices_annual.csv
Source: EIA Short-Term Energy Outlook, November 2026, Table 7a "U.S. Electricity Industry
Overview", section "Wholesale electricity prices (dollars per megawatthour)",
https://www.eia.gov/outlooks/steo/tables/pdf/7atab.pdf. Fetched 2026-11-30. The values are
annual and printed in the table, not read from a chart.

* 2025 is tagged `actual`. 2026 is tagged `estimate`: STEO shades estimates, and in November
  2026 the year is about 10 months actual. 2027 is tagged `forecast`.
* The price basis is not defined in the table. Its notes say the historical wholesale prices
  come from "regional transmission organizations and independent system operators". EIA's
  Today in Energy article of 2026-02-02 (https://www.eia.gov/todayinenergy/detail.php?id=67106)
  calls the 2025 hub prices **day-ahead**. Whether these are all-hours or on-peak averages is
  not stated.
* The hubs are those EIA uses: ERCOT North hub, CAISO SP15, ISO-NE Internal hub, NYISO Hudson
  Valley (Zone G), PJM Western hub, MISO Illinois hub, SPP South hub, SERC Into Southern, FRCC,
  Mid-Columbia and Palo Verde.

**Gaps.** No 2015-2024 history is bundled, and no data is bundled for NP15, the ERCOT
West/South/Houston hubs, PJM Dominion and AEP-Dayton, the MISO Indiana, Minnesota and
Arkansas/Louisiana hubs, SPP North, or NYISO Zones A and J. None of the sources that hold these
series could be fetched from the sandbox: EIA ICE files (blocked by robots.txt for the fetch
tool), ISO OASIS and APIs, IMM report tables (published as images), LBNL and OEDI xlsx files,
and gridstatus. `build_curve` uses the ISO's STEO hub as a proxy and says so in its metadata.
To fill the history on a networked machine, run:
```python
from core import merchant
df = merchant.fetch_gridstatus_annual("ERCOT", "HB_WEST", range(2015, 2026))
merchant.save_history(df)
```
The other option is `merchant.eia_ice_annual([...xlsx urls...])`, using the EIA ICE yearly
files listed at https://www.eia.gov/electricity/wholesale/. Those are daily on-peak bilateral
index prices, not LMP averages.

## solar_value_lbnl.csv
These are the numbers stated in the slide text (not read from charts) of two reports:
* LBNL "Utility-Scale Solar, 2025 Edition" slides (2024 data):
  https://emp.lbl.gov/sites/default/files/2025-10/Utility%20Scale%20Solar%202025%20Edition%20Slides.pdf
* LBNL "Utility-Scale Solar, 2026 Edition" slides (2025 data):
  https://eta-publications.lbl.gov/sites/default/files/2026-10/utility_scale_solar_2026_edition_slides.pdf

**Caveats.** LBNL's "market value" is energy plus capacity value. Its "value factor" compares
solar's total market value with a flat block's. Neither is a pure energy capture ratio.

`merchant.default_capture_ratio` applies the latest stated ISO value factor, capped at 1.0, to
energy hub prices. Otherwise it uses the national value factor (0.82 for 2025). This is an
**approximation**:
* CAISO's 0.30 (2024) is a total-value ratio. CAISO solar's energy-only capture ratio is probably
  higher.
* SPP's 1.68 to 1.81 is driven by capacity value, which is why it is capped.

Users should override `capture_ratio` when they have better numbers. The project-level data
(`Annual_Solar_Value_by_plant.xlsx`, and https://data.openei.org/submissions/8783) gives
energy-only values by ISO, but it could not be downloaded here.

## BESS spreads
No published top-4/bottom-4 spread series could be fetched. `bess_spread_history` returns an
empty frame. `daily_spread_from_hourly` and `fetch_gridstatus_annual`, through its
`avg_tb4_spread` column, compute the spread from hourly prices on a networked machine.
