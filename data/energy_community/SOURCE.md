# Energy community data: sources and vintage

Fetched 2026-11-30 from the DOE/NETL ArcGIS REST services, which back the energycommunities.gov
maps. The sandbox reached them through a web-fetch tool. Each list was checked against
`returnCountOnly` totals, both overall and per state for spot checks.

| File | Service (FeatureServer/0) | Records | Vintage |
|---|---|---|---|
| `statistical_area_2024.csv`, status `EC` | `Hosted/2024_MSAs_NonMSAs_that_are_Energy_Communities` | 901 counties | dataset_version 2024.1 (IRS Notice 2024-48 statistical-area list, 2023 unemployment) |
| `statistical_area_2024.csv`, status `FFE_ONLY` | `Hosted/2024_MSAs_NonMSAs_that_only_meet_the_FFE_Threshold` | 1,048 counties | 2024.1 |
| `coal_closure_tracts_2024.csv` | `Hosted/2024_Coal_Closure_Energy_Communities` | 4,325 tracts (2020 census tracts): 777 `mine_closure=Yes`, 311 `generator_closure=Yes` (33 have both), the rest adjoining only | 2024.1, last updated 2024-06-07 |
| `us_counties_2020_simplified.geojson` | Copy of `/home/user/queuedashboard/modified_counties.geojson` (TIGER 2020 counties, Connecticut's old counties). Simplified to 0.002° and rounded to 4 decimals. Properties are GEOID, NAME and STATE. | 3,234 counties | 2020 |

Base URL: https://arcgis.netl.doe.gov/server/rest/services/Hosted/

County names and states in the CSV come from the county GeoJSON. The geography IDs come from
NETL. Nothing was typed in from memory.

## Not included (gaps)
* **IRS Notice 2025-31 (June 2025) and Notice 2026-39 (June 2026).** These notices update the
  statistical-area list each year (the 2026 list uses 2025 unemployment rates). They also add
  coal-closure tracts in Appendices 2 and 3, which are meant to be combined with earlier lists.
  Treasury publishes the lists at
  https://home.treasury.gov/policy-issues/tax-policy/data-transparency/all-treasury-generated-energy-communities-data-sets
  but they could not be downloaded here. NETL's services were still at v2024.1 when fetched.
  Because of this, a statistical-area hit is reported as **Likely**. A "No" does not rule out a
  tract that was added in 2025 or 2026.
* **Brownfield category.** It is site specific and not screened.
* **Tract polygons are not bundled.** Point-to-tract resolution uses the Census geocoder at
  runtime (`census_tract_for_point`). Without it, a county that contains coal-closure tracts gives
  **Likely**.
