# Changelog

### v1.0.4 — 2026-12-10

Excel chart polish found in the Excel-exported PDF.

- **Ranking chart:** data labels printed full precision (for example 145.1032609) because the label number format was written without `sourceLinked="0"`. The builder now writes it explicitly, so labels read 145, 104, 50, 35, 23.
- **Time-series chart:** the y-axis title overlapped the tick labels; both axis titles now set `overlay` to false.
- Removed the stale `dashboard_preview.png` (it showed the 01:53 numbers); `media/dashboard.pdf`, exported from Excel, is the dashboard preview.
- Added `.gitattributes` (`* text=auto`) so line-ending differences stop showing up as whole-file diffs.
- Corrected the Delhi daily-mean range for 7 to 10 Dec (about 50 to 69 µg/m³).
- Integrated into this repo and **rebuilt live at 23:00 IST** (960 observed hours, fresh stamp): figures in this README updated to that snapshot and re-verified in desktop Excel (0 error cells, selector titles/labels, reconciliation PASS).

### v1.0.3 — 2026-12-10

Selector-labelled titles and sheet order.

- **Analysis titles follow the Dashboard selector.** The four section titles that named a city (Weather correlations, Day vs Night, By weekday, Category check) are now live formulas (`="Weather correlations — "&Dashboard!$C$3&" (selected city)"`, etc.) instead of builder text hard-coded to Delhi — verified for Delhi, Mumbai, Kolkata and Bengaluru. The Dashboard findings weather line (finding 3) is likewise a live formula (city name + current r values); headlines 1–2 remain static build findings.
- **Sheet order** is now README, Dashboard, Analysis, Data, Config, RefreshLog (sheets are created in tab order upfront in the builder).
- Rebuilt 15:52 IST from the same 15:00 observed boundary — figures unchanged; Excel verification 0 errors, print titles intact, reconciliation PASS.

### v1.0.2 — 2026-12-10

Readability and chart fixes.

- **Charts:** the Excel dashboard charts had no visible axis labels, hourly points collapsed onto a daily date axis, the legend listed timestamps and the ranking bars ran from the right without city names. Fixed: axes are shown, the time axis uses text labels at each midnight, the legend is removed, the ranking lists the dirtiest city first with value labels.
- **README sheet** rewritten as short sections (start here, read first, sheet guide with links, calculations, refresh, data dictionary, sources) with row heights that no longer clip text; the incorrect statement that `Data` is loaded by Power Query was corrected.
- **Dashboard:** numbered sections, headers with units, shorter attribution line, larger findings text. Analysis: wider first column, colour-coded check results.
- **Builder:** fixed a double-escaping bug that turned non-ASCII characters in formulas (for example `µg/m³`) into literal `&#181;` text on some openpyxl setups; added an offline rebuild mode (`AQ_FROM_CSV`).
- **README:** the finding on weather was rewritten. The old headline ("wind matters most; temperature barely moves") did not match the numbers (Delhi humidity +0.67 is stronger than wind −0.49) and generalised from one city. Added per-city correlations, the autocorrelation and 7 Dec regime-change caveats, and softened recommendations 3 and 4.
- `queries.m`: `AQ_History` now promotes CSV headers and buffers before de-duplicating so the newest snapshot wins. Not yet tested in desktop Excel.
- Integrated into this repo and **rebuilt live at 15:30 IST** (920 observed hours, fresh stamp): figures in this README were recomputed from that snapshot and re-verified in desktop Excel (0 error cells, selector-switch and reconciliation PASS).

### v1.0.1 — 2026-12-10

Timeline presentation fix (reported: at 01:53 IST the Data sheet visibly ran to Dec 10 23:00 / Dec 11 23:00).

- Verified the boundary itself was already correct in Excel: latest observed 2026-12-10 01:00, first forecast 02:00, series stops at 01:00; no analysis cell used a future hour.
- Fixed presentation so future rows cannot be mistaken for data: `tblAQ` filter preset to `IsObserved = 1`, forecast rows hidden and greyed (`$G2=0` conditional formatting) — as opened, Data ends at the latest observed hour (230 forecast rows hidden, verified over COM; counts/formulas unaffected).
- Chart series ranges (`rngTime`/`rngPM` and the line chart) now end at the build-time observed extent (row 187 = 2026-12-10 01:00) instead of the full 192-row window, so the time axis no longer extends into tonight's forecast hours.
- Rebuilt 01:53 IST; numbers unchanged (same observed boundary). Reconciliation re-run: PASS vs `snapshots/aq_20261210.csv`.

### v1.0.0 — 2026-12-10

First release.

- Live CAMS/Open-Meteo hourly panel for 5 Indian cities (7 d observed + 2 d forecast) in `AirQuality.xlsx`, plus values-only `AirQuality_values.xlsx`; all analysis filtered to observed hours, cities ranked on average PM2.5.
- Dashboard with city/pollutant selectors, KPI tiles, threshold flags, **AQI legend, "How to read" panel and Findings panel**; 2 charts; colour-blind-safe scales; sheet protection (selectors/`F3` unlocked); one-page A3 print layout; `media/dashboard.pdf` export.
- Power Query source (`queries.m`: `fnAirQuality`, `fnWeather`, `qNow`, `AQ_Hourly`, `RefreshStamp`, `AQ_History`) and COM refresh script (`refresh.ps1`) with refresh-log append.
- **RefreshLog** sheet + `refresh_log.csv` (one row per builder run).
- Checks block extended: coordinate sanity (India bbox) and refresh-age/STALE logic (`NOW()`-based, fires after offline/failed refreshes).
- City-count-parameterised layout — adding a city to the config regenerates grid/ranking/summary/heatmap with no manual formula edits.
- Edge-case suite (E1–E8) executed and documented, including offline failure, sixth city, just-after-midnight boundary, wrong coordinate, stale stamp, threshold edit, and independent reconciliation (`src/reconcile.py`, PASS vs `snapshots/aq_20261210.csv`).
- Selector GIF (`media/dashboard-selector.gif`) and chart PNGs regenerated from the live build.
- Licence clarity: MIT for code/workbook; Open-Meteo data terms (free non-commercial API, CC-BY 4.0) stated in README and workbook.

The `.xlsx` files are attached to the GitHub Release for v1.0.0 (Excel files do not diff well in git — download the release asset for a clean copy).
