# Dashboard and workbook

[← Back to README](../README.md)

## Dashboard

| Hourly profile (all cities) | Delhi — observed 7 days |
|---|---|
| ![Diurnal PM2.5 profile](../media/hourly-profile.png) | ![Delhi time series](../media/timeseries-delhi.png) |

The Dashboard sheet (print-ready, one A3 landscape page — see [media/dashboard.pdf](../media/dashboard.pdf)) carries:

- **Selectors** — city in `C3`, pollutant in `C4` (the only unlocked cells besides the refresh stamp `F3`; the sheet is otherwise protected, no password — Review > Unprotect Sheet).
- **KPI tiles** — worst/cleanest city, cross-city average, hours above 150, plus the data-status flag (`F4`).
- **City summary table** with the per-city threshold (default 150) beside each city; latest AQI above threshold is flagged red *and* remains a printed number.
- **How to read this dashboard** panel (I4:L8) — selectors, observed-only rule, red-flag meaning, US AQI note, STALE meaning.
- **US AQI legend** (I11:L20) — EPA category colours with ranges and health meanings, always labelled so colour is never the only signal.
- **Findings panel** (I22:L22+) — the three conclusions above (headlines static from this build; weather line live from the selector).
- **2 charts** — selected-city series over time (date labels at each midnight) and the city ranking (dirtiest city at the top, value labels), both with units on their axes. The sections are numbered 1 to 5 so the sheet reads top to bottom.

Verified over COM in desktop Excel by switching the selector between Delhi, Mumbai, Bengaluru and (in the six-city edge test) Hyderabad, confirming correlations, day/night split and chart series all recalculated, and that locked cells refuse edits while the selectors accept them.

### Dashboard hygiene

- Colour-blind-safe sequential scales (pale blue → sand → vermillion, Okabe–Ito family) for the hour grid and PM2.5 colour scales — never red/green only, and every cell prints its number. The AQI legend necessarily uses the standard EPA colours, always paired with word + range.
- Consistent number formats (`0.0` µg/m³, `0` AQI/hours, `0.0%`, `00":00"` worst hour, `yyyy-mm-dd hh:mm` timestamps), units on chart axes and KPI tiles.
- Analysis and Dashboard are sheet-protected (no password); Config stays editable because thresholds and coordinates are inputs. On Analysis, the helper/series columns are **grouped** (outline button above column L) so they can be collapsed without being deleted.
- Print layout: Dashboard fits one A3 landscape page (`fitToWidth=1`, `fitToHeight=1`, print area `A1:L85`, repeated title rows, header/footer with source line). PDF export in `media/dashboard.pdf`.

## The workbook

`AirQuality.xlsx` — 6 sheets:

| Sheet | Contents |
|---|---|
| **README** | Start-here steps, the modelled-data caveat, a linked sheet guide, how the numbers are calculated, refresh options, data dictionary, sources and licence |
| **Dashboard** | KPI tiles, selectors, city summary with threshold flags, how-to-read panel, AQI legend, findings panel, 2 charts, hour-of-day heatmap |
| **Analysis** | `tblStats` (per-city averages/counts), 24-hour city grid, correlations + lagged correlations, city ranking, day/night and weekday profiles, category check, selected-city chart series, and a Checks block. Section titles are live formulas (`="Weather correlations — "&Dashboard!$C$3&…`) so they name the selected city, not a hard-coded one |
| **Data** | `tblAQ` — 1,080 rows × 13 columns, the hourly city panel. The table filter is preset to `IsObserved = 1` and forecast rows are hidden (greyed when the filter is cleared), so as opened the sheet ends at the latest observed hour — future-dated rows (e.g. tonight 23:00 in a 02:00 build) are never mistaken for observations. Verified in Excel: 120 forecast rows hidden, last visible row 2026-12-10 23:00, formulas still count hidden rows correctly |
| **Config** | `tblCities` (City, Lat, Lon, Threshold, Hours) and `tblAQI` (US AQI breakpoints) |
| **RefreshLog** | `tblRefreshLog` — one row per builder run (time IST, rows, observed, forecast), backed by `refresh_log.csv` |

Formula conventions used throughout:

- Every analysis formula filters `tblAQ[IsObserved] = 1`, so forecast hours never enter a result.
- `Config!tblCities[Threshold]` (150 US AQI) drives both the "hours above" counts and the Dashboard's red flag — edit it and every dependent number updates (tested at the 01:53 snapshot: Delhi 150→100 moved its count 129→170 with no other edits).
- Ranking is `LARGE` + `INDEX/MATCH` on `tblStats[AvgPM25]`; correlations and the chart series use `INDEX` windows driven by helper cells (selected city, first row, observed-hour count).
- Layout is derived from the city list: adding a city to the config regenerates the hour grid, ranking, summary and heatmap columns with no manual formula edits (tested with a sixth city — see Edge cases).
- The values workbook is the same workbook with every formula frozen to its computed result.

### Checks (Analysis!A48:C59, also computed live in Excel)

| Check | Result |
|---|---|
| Cities loaded | OK (5) |
| Rows per city (min) | 216 |
| Total rows | 1,080 |
| Observed rows | 960 |
| Forecast rows | 120 |
| Null PM2.5 among observed | 0 |
| Latest observed time | 2026-12-10 23:00 IST |
| Stale flag | OK |
| Coordinates sane (India bbox) | OK |
| Refresh age | 0.0 h |

`AirQuality.xlsx` was opened in desktop Excel, fully recalculated and audited: **0 error cells** across all sheets, 2 charts present (axis, legend and bar-order fixes in v1.0.2), both named chart ranges resolve, the RefreshLog table resolves, and `AirQuality_values.xlsx` opens with matching numbers.

### Build notes (why the formulas look the way they do)

Hand-written OOXML must match what Excel itself serialises, or Excel refuses to open the file or returns `#NAME?`. Verified one failure at a time over COM, and fixed in `src/build_workbook.py`:

- Dynamic-array functions need `_xlfn.` prefixes in XML (`_xlfn.XLOOKUP`, `_xlfn._xlws.FILTER`, `_xlfn.MAXIFS`, `LET` parameters as `_xlpm.x`); unprefixed `LET`/`FILTER`/`MAP`/`LAMBDA` make the file unopenable.
- Spill references are stored as `_xlfn.ANCHORARRAY(ref)`, never `ref#` — and this Excel build does not spill dynamic arrays at all, so the design uses classic `LARGE`/`INDEX` windows instead of `SORTBY`/`FILTER` spills.
- A worksheet-level `autoFilter` on top of a table, table structured references inside conditional-formatting formulas, a table header under a merged title cell, and `[@Col]` shorthand (must be `[[#This Row],[Col]]`) each independently make Excel refuse the file.
- The distinct-city check needs `ROUND(...,6)`: the floating-point count is `5.000000000000001`, which `= 5` evaluates FALSE.
