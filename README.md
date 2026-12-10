# India City Air Quality Monitor

![City ranking by average PM2.5](media/city-ranking.png)

> **Data:** live hourly CAMS air-quality data (via the Open-Meteo Air Quality API) and Open-Meteo weather, for 5 Indian cities, 7 days observed + 2 days forecast, timezone Asia/Kolkata.

**Business question:** which of these cities has the dirtiest air right now and over the past week, at which hours does it peak, and which weather conditions (wind, humidity, temperature) move with it? In short: **where should clean-air attention go, and when?**

**Stack:** Python (API → Excel) · Power Query M (in-Excel refresh path) · Excel tables, formulas and charts

**Deliverables:** `AirQuality.xlsx` (live formulas) · `AirQuality_values.xlsx` (values-only snapshot) · `queries.m` (all M code) · `refresh.ps1` · [Dashboard PDF](media/dashboard.pdf) (one page, no Excel needed)

![Dashboard city selector changing the chart](media/dashboard-selector.gif)

*The city selector (`Dashboard!C3`) driving the observed PM2.5 series — the same switch that recalculates correlations, day/night and weekday blocks on Analysis.*

---

## TL;DR: the findings

1. **Kolkata is the worst city by a wide margin — and Delhi is second.** Kolkata averages **145.3 µg/m³ PM2.5** and spent **100% of its 192 observed hours above US AQI 150** this week; Delhi averages 104.4 (70.3% of hours above 150). Mumbai (50.4), Chennai (35.3) and Bengaluru (23.2) never come close; Chennai and Bengaluru recorded **zero** hours above 150.
   **So what:** clean-air attention, advisories and monitoring effort belong in Kolkata and Delhi first. A five-city average (71.7 µg/m³) hides this — it is pulled up by two cities and down by three clean ones.

2. **Pollution peaks in the evening on average, but the peak hour is city-specific.** Pooled across cities the dirtiest hour is **22:00 IST**. Per city: Delhi **08:00**, Kolkata **22:00**, Mumbai **13:00**, Bengaluru **07:00**, Chennai **23:00**.
   **So what:** a single national "rush-hour pollution" advisory would be mistimed in every city. Time city advisories to each city's own peak (Delhi mornings, Kolkata late evenings).

3. **In Delhi, PM2.5 moves with humidity and wind; temperature matters in some cities and not others.** For Delhi, PM2.5 correlates **+0.64** with relative humidity, **−0.46** with wind speed and **−0.17** with temperature. Other cities differ: Kolkata's strongest link is temperature (**−0.77**), Bengaluru's is wind (**−0.60**), and Mumbai's wind correlation is positive (**+0.19**). Delhi's wind correlation gets slightly stronger at a 12-hour lag (−0.52 versus −0.46 at 0 h).
   **So what:** low wind plus high humidity is a stagnation combination worth watching in Delhi. Treat this as a screening signal only: it is one week of hourly data (heavily autocorrelated, about 0.97 at a 1-hour lag), with a regime change on 7 Dec (Delhi's daily mean fell from about 160 to about 50 µg/m³), and it is association in modelled data, not proof of cause.

The same three findings are printed in the **Findings panel on the Dashboard** (column I) so the dashboard carries its conclusion with it. Headlines 1–2 are static text written by the builder from that build's numbers; the weather line (3) is a live formula and follows the city selector (city name + current correlation values).

---

## KPI snapshot

Snapshot: `snapshots/aq_20261210.csv` · 1,080 rows (5 cities × 216 h) · 960 observed, 120 forecast · latest observed hour 2026-12-10 23:00 IST (build 23:00 IST).

| Metric | Value |
|---|---|
| Cities tracked | 5 (Delhi, Kolkata, Mumbai, Bengaluru, Chennai) |
| Observed city-hours | 960 |
| Avg PM2.5, all cities | 71.7 µg/m³ |
| Dirtiest city (avg PM2.5) | Kolkata — 145.3 µg/m³ |
| Cleanest city (avg PM2.5) | Bengaluru — 23.2 µg/m³ |
| Observed hours above US AQI 150 | 425 of 960 (44.3%) |
| Worst latest reading | Kolkata — US AQI 196, "Unhealthy" |
| Highest single-hour PM2.5 | Delhi — 248.7 µg/m³ (2026-12-06 08:00, US AQI 258) |
| Pooled peak hour | 22:00 |

| City | Avg PM2.5 | Latest PM2.5 | Latest US AQI | Category | Hours >150 | % above | Worst hour |
|---|---|---|---|---|---|---|---|
| Kolkata | **145.3** | 184.4 | 196 | Unhealthy | 192 | 100.0% | 22:00 |
| Delhi | 104.4 | 61.2 | 152 | Unhealthy | 135 | 70.3% | 08:00 |
| Mumbai | 50.4 | 54.4 | 151 | Unhealthy | 98 | 51.0% | 13:00 |
| Chennai | 35.3 | 36.1 | 107 | Unhealthy for sensitive groups | 0 | 0.0% | 23:00 |
| Bengaluru | 23.2 | 33.5 | 86 | Moderate | 0 | 0.0% | 07:00 |

---

## The findings in detail

### 1. Kolkata has no clean hours this week; Delhi is a clear second
Every one of Kolkata's 192 observed hours exceeded US AQI 150. Delhi exceeded it in 70.3% of hours. Together they contribute **327 of the 425** observed hours above 150 (77%). The other three cities combined contribute 98 — all of them Mumbai. Chennai and Bengaluru never crossed the line at all, which makes Bengaluru the natural "control" city: 23.2 µg/m³ average, latest AQI 86 ("Moderate").

### 2. Timing is a per-city property
The pooled 22:00 peak is an average of incompatible patterns: Delhi peaks at **08:00**, Mumbai at **13:00**, Kolkata at **22:00**, Chennai at **23:00**, Bengaluru at **07:00**. Delhi also does not clear overnight: day average 97.8 µg/m³ vs night 111.1. Any intervention timed by a national clock (e.g. "evening rush") misses Delhi's morning peak and Mumbai's early-afternoon peak entirely.

### 3. In Delhi, PM2.5 moves with humidity and wind; other cities differ
Delhi correlations over the week: humidity **+0.64**, wind **−0.46**, temperature **−0.17**. Lagged wind correlations: **−0.46 (0 h), −0.45 (3 h), −0.45 (6 h), −0.52 (12 h)**. The differences between lags are small, so they are not evidence that yesterday's wind "predicts" today's air. Humidity's +0.64 together with temperature's −0.17 points at still, moist air (stagnation, particles taking up water) rather than heat itself.

The pattern is not the same everywhere (PM2.5 correlation with each variable, observed hours):

| City | Wind | Humidity | Temperature |
|---|---|---|---|
| Delhi | −0.46 | +0.64 | −0.17 |
| Kolkata | −0.44 | +0.75 | −0.77 |
| Mumbai | +0.19 | −0.20 | +0.40 |
| Bengaluru | −0.60 | +0.20 | −0.51 |
| Chennai | −0.44 | −0.28 | −0.23 |

Read these as screening signals, not a model. Hourly PM2.5 is very smooth (Delhi's lag-1 autocorrelation is about 0.97), so the 192 hours behave like far fewer independent observations, and a single event dominates the week: Delhi's daily mean PM2.5 was about 130 to 163 µg/m³ on 3 to 6 Dec and about 50 to 69 µg/m³ on 7 to 10 Dec. A longer window (the `snapshots/` history) is needed before any of these relationships can be trusted.

---

## Recommendations (and the trade-off in each)

| # | Recommendation | Evidence | Trade-off / next step |
|---|---|---|---|
| 1 | **Target Kolkata and Delhi first.** Monitoring, advisory and enforcement capacity should go to the two cities carrying 77% of above-threshold hours before the others. | Kolkata 100.0%, Delhi 70.3% of observed hours >150 | Mumbai (51.0%) is under-served if treated as "fine"; treat it as the next tier, not as clean. |
| 2 | **Time advisories per city, not centrally.** Delhi morning (08:00), Mumbai early afternoon (13:00), Kolkata late evening (22:00), Chennai late night (23:00), Bengaluru early morning (07:00). | Per-city worst hours above | Peak hours here come from 7 observed days; confirm across several weeks before hard-coding schedules. |
| 3 | **Test wind as an early-warning input before relying on it.** Wind is negatively related to PM2.5 in four of five cities, so low-wind forecasts are a candidate warning signal. | Delhi wind r −0.46 at 0 h and −0.52 at 12 h; Mumbai is the exception (+0.19) | One week is thin and the lag differences are small. Check it on several weeks of snapshot history, ideally across seasons, before operationalising. |
| 4 | **Treat humidity as a co-signal for stagnation episodes in Delhi and Kolkata.** High RH plus low wind is the combination to watch. | RH +0.64 (Delhi) and +0.75 (Kolkata); wind −0.46 and −0.44 | The sign flips in Mumbai and Chennai, and humid hours are also hazy for other reasons (fog, particle water uptake), so this flags risk without attributing it. |
| 5 | **Screen with this, decide with monitors.** Use the grid model to prioritise where and when, then confirm with CPCB station data before publishing health claims. | CAMS ~11 km modelled grid, not station readings | Station data costs money and time to obtain; the model is free and hourly but smooths local hotspots. |

Every recommendation above is a screening judgement from one 7-day window of modelled data, not an enforcement decision.

---

## Dashboard

| Hourly profile (all cities) | Delhi — observed 7 days |
|---|---|
| ![Diurnal PM2.5 profile](media/hourly-profile.png) | ![Delhi time series](media/timeseries-delhi.png) |

The Dashboard sheet (print-ready, one A3 landscape page — see [media/dashboard.pdf](media/dashboard.pdf)) carries:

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

---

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

---

## Edge cases tested

All tests run 2026-12-10 against disposable copies of the project; the shipped 5-city workbook was verified separately (above). Procedures that can be re-run are in `src/build_workbook.py` env hooks (`AQ_NOW_IST`) and `src/reconcile.py`.

| # | Edge case | Method | Result |
|---|---|---|---|
| E1 | **Internet off / API unreachable** | Copied project, pointed the builder at a dead proxy (`http://127.0.0.1:9`), ran it | **PASS** — builder exits 1 with "API fetch failed… Existing workbooks left untouched"; both `.xlsx` files byte-identical afterwards (hash-checked). In Excel, an aged refresh stamp shows **STALE** (E5) instead of silently presenting old numbers. |
| E2 | **Sixth city added** | Added Hyderabad (17.3850, 78.4867, 150) to the city config only, rebuilt the copy | **PASS** — `tblCities`/`tblAQ` grow to 6 cities × 216 h (1,296 rows), `tblStats`, ranking (Hyderabad 4th, 42.3 µg/m³), hour grid (new column, blocks shift right), dashboard summary (6th row) and city dropdown (`Config!$A$2:$A$7`) all update with **no manual formula edits**; live file recalculates with 0 errors and selecting Hyderabad recalculates its correlations. |
| E3 | **Just after midnight IST** | Rebuilt a copy with `AQ_NOW_IST="2026-12-10 00:07"` | **PASS** — max observed time 2026-12-10 00:00, first forecast 01:00; 169 observed + 47 forecast per city; Delhi hour-0 count = 8 (Dec 3–10), other hours 7; 24×6 hour grid fully populated; weekday block gains Thursday (n=26). (The shipped build at 01:48 naturally exercises the same boundary.) |
| E4 | **Deliberately wrong coordinate** | (a) Set Chennai lat to 0.0 in a copy and rebuilt; (b) set `Config!B6` to 0 in Excel on a copy | **PASS** — (a) builder refuses: "coordinate(s) outside India bounding box… Chennai (lat=0.0…)", exit 1, outputs untouched. (b) Excel Checks `Coordinates sane` flips to **BAD COORDS** (red), restoring the value flips it back to OK. Note 0,0 still *returns API data* (Gulf of Guinea) — which is why the check exists. |
| E5 | **Stale stamp (failed refresh)** | On a copy in Excel, set `RefreshStamp` back 2 days and recalculated | **PASS** — Dashboard `F4` = STALE, Analysis stale check = STALE, refresh age = 48.0 h; restoring the stamp returns OK. The age-vs-`NOW()` trigger is what fires when both stamp and data are old together. |
| E6 | **Threshold edit flows through** | On a copy in Excel, changed Delhi's threshold 150→100 | **PASS** (01:53 snapshot) — Delhi hours-above 129→170, KPI total 388→429, no other edits. |
| E7 | **Selector + protection** | COM: locked Analysis cell edit; switched Dashboard city Delhi→Mumbai→Delhi | **PASS** — locked edit blocked; unlocked `C3` accepted and correlations/day-night recalculated (Mumbai wind r = +0.20); `F3` left unlocked so a Power Query refresh can write the stamp. |
| E8 | **Independent reconciliation** | `python src/reconcile.py` — recomputes every city's avg PM2.5, hours above threshold and share above threshold from `snapshots/aq_20261210.csv` alone (stdlib csv) and diffs against `AirQuality_values.xlsx` | **PASS — verified against `snapshots/aq_20261210.csv` via `src/reconcile.py` on 2026-12-10: all 5 cities match** (e.g. Delhi avg 104.4224, above 135, share 0.7031; Kolkata 145.2672, 192, 1.0000 — exact to 4 decimals). |

Known limitation surfaced by E2: adding a city **in Excel alone** (new `tblCities` row + Power Query refresh) updates the Data layer, but the Analysis/Dashboard scaffold is generated per configured city count — run the builder after changing the city list. See Known issues.

---

## Repository structure

```
05-Automated Indian Cities Air Pollution Tracker/
├── AirQuality.xlsx            # live workbook (formulas)
├── AirQuality_values.xlsx     # values-only snapshot
├── queries.m                  # every Power Query, connection-only functions documented
├── refresh.ps1                # optional unattended refresh + CSV snapshot + log row (COM)
├── refresh_log.csv            # one row appended per builder run (feeds RefreshLog sheet)
├── requirements.txt
├── LICENSE                    # MIT (code + workbook; NOT the data — see Licence & data terms)
├── .gitignore
├── .gitattributes             # normalises line endings (text=auto)
├── src/
│   ├── build_workbook.py      # API fetch -> both workbooks -> snapshot -> media charts/GIF
│   └── reconcile.py           # independent CSV-vs-workbook reconciliation (exit 0 = match)
├── snapshots/
│   ├── aq_20261209.csv
│   └── aq_20261210.csv        # values-only CSV of tblAQ for the history layer
└── media/
    ├── city-ranking.png
    ├── hourly-profile.png
    ├── timeseries-delhi.png
    ├── dashboard-selector.gif # selector cycling through the cities
    └── dashboard.pdf          # one-page Dashboard export (A3 landscape)
```

## Reproduce

```bash
pip install -r requirements.txt
python src/build_workbook.py     # fetch APIs -> workbooks + snapshot + media + refresh log row
python src/reconcile.py          # independent check of the result (should print PASS)
```

**Offline rebuild** (no network, from an existing snapshot): `AQ_FROM_CSV=snapshots/aq_20261210.csv AQ_NOW_IST="2026-12-10 23:00" python src/build_workbook.py` rebuilds both workbooks from that CSV and pins the observed/forecast boundary. It does not write a snapshot, refresh-log row or media.

There is no API key: both endpoints are public and rate-limited, not authenticated (free tier limits in Licence & data terms). `AQ_NOW_IST="2026-12-10 00:07"` pins the observed/forecast boundary — used by edge test E3.

**In-Excel refresh (optional):** paste each block from `queries.m` into Power Query → Advanced Editor once, loading `AQ_Hourly` to `tblAQ` on Data and `RefreshStamp` to `Dashboard!F3`; `Data > Refresh All` then works natively in desktop Excel. Function queries (`fnAirQuality`, `fnWeather`) and `qNow` stay connection-only — the Formula.Firewall privacy level is set to *ignore* for this workbook (mixing the `tblCities` workbook table with web sources), a deliberate choice recorded in the README sheet.

**Unattended (optional):** `refresh.ps1` refreshes a wired workbook via COM, writes a values-only CSV to `snapshots/`, and appends a RefreshLog row (best-effort). It requires Excel installed, the PC on, the queries wired in, and background refresh turned off for the two loading queries — test it once by hand before scheduling. The RefreshLog sheet/table (`tblRefreshLog`, backed by `refresh_log.csv`) records each builder/`refresh.ps1` run so timer gaps are visible instead of inferred from a single stamp.

---

## Method and definitions

| Term | Definition |
|---|---|
| Air quality source | CAMS (Copernicus Atmosphere Monitoring Service) via Open-Meteo Air Quality API — modelled, ~11 km grid |
| Weather source | Open-Meteo Weather API (temp at 2 m, RH at 2 m, wind at 10 m) |
| Window | `past_days=7`, `forecast_days=2`; 216 hourly rows per city |
| Observed | `IsObserved = 1` if the reading hour ≤ current IST hour, else 0 (forecast, excluded) |
| AQI | **US AQI** (`us_aqi`), worst pollutant that hour — *not* India's CPCB AQI |
| Ranking | Average observed PM2.5 per city (AQI is non-linear and not additive) |
| Threshold | 150 US AQI, editable per city in `tblCities[Threshold]` |
| Lag correlation | Correlation of PM2.5 at t+L with wind at t, for L = 0, 3, 6, 12 h |
| Stale | Refresh stamp differs from latest observed hour by >3 h, **or** stamp age (`NOW() − RefreshStamp`) >3 h |
| Coordinates sane | All `tblCities` lat/lon inside India bbox lat 6–38, lon 68–98 |

## Caveats

- **Modelled, not monitored.** CAMS values are a ~11 km grid analysis/forecast, not official monitoring-station readings. They smooth local hotspots; a single grid cell stands in for each city. Verify against CPCB stations before any enforcement or health claim.
- **US AQI, not Indian AQI.** `us_aqi` uses EPA breakpoints; India's national AQI has different bands and a different pollutant set. They are not interchangeable and are never mixed here.
- **Short window.** Seven observed days is enough to see a weekly pattern for 5 cities, not enough to claim a season or a trend. The snapshot CSVs plus `AQ_History` exist to extend the window over time.
- **AQI is worst-pollutant.** The AQI can be driven by a pollutant other than PM2.5, so the AQI category and the PM2.5 ranking can disagree — the workbook ranks on PM2.5 concentration deliberately.
- **Correlation, not causation.** Weather correlations use one week of hourly values for one city at a time (the selector recomputes them). Hourly PM2.5 is highly autocorrelated, so the effective sample is much smaller than 170 hours, and one event can dominate. They move with the city chosen and even change sign (Mumbai wind is positive).
- **Refresh paths differ.** The shipped workbooks are generated by Python from the live APIs; in-Excel refresh needs `queries.m` pasted once. Neither path works in Excel for the web.

## Known issues

- **Timers only work while the file is open.** Excel's refresh-on-open / "refresh every N minutes" and `refresh.ps1` both need desktop Excel on a powered-on PC; there is no server-side schedule. The RefreshLog is the evidence trail — gaps in it are missed refreshes, by design visible.
- **CAMS values can be revised.** The model analysis for a past hour can change between fetches. Snapshots therefore dedupe newest-wins (`AQ_History`), and two refreshes of the same hour may legitimately differ slightly.
- **Adding cities needs a rebuild.** The city list lives in `src/build_workbook.py` (`CITIES`, which writes `tblCities`). Adding a row in `tblCities` + refreshing Power Query updates Data, but the Analysis/Dashboard scaffold (hour-grid columns, ranking rows) is generated for the configured count — re-run the builder after changing the list. Tested with a sixth city (E2).
- **Fixed 192-row chart window.** The selected-city series is a 192-row per-row formula block (max observed hours for `past_days=7`); the chart and `rngTime`/`rngPM` ranges end at the build-time observed extent so the time axis stops at the latest observed hour rather than running into tonight's forecast hours. Lengthening the window in `queries.m`/builder requires enlarging that block and the chart ranges; after a Power Query refresh the chart may need its range extended to the new observed extent.
- **No dynamic-array spills.** The target Excel build does not spill `FILTER`/`SORTBY` results, so ranking/correlations use classic `LARGE`/`INDEX` windows (see Build notes). On Excel 365 the classic formulas still work; they are not the shortest form.
- **Values workbook is a dated snapshot.** Its stale flag is frozen at build time by design; check its `RefreshStamp` date before quoting. The live workbook's flag is computed against `NOW()` and will (correctly) show STALE once the file is >3 h unrefreshed.
- **One grid cell per city.** Lat/lon are city-centre points at 4 decimals; within-city variation (e.g. Delhi NCR extremes) is smoothed away by the ~11 km model grid.
- **Sheet protection has no password.** It prevents accidents, not editing (Review > Unprotect Sheet). Thresholds/coordinate cells on Config are intentionally unprotected inputs.
- **Findings headlines are static.** Dashboard findings 1–2 are text written at build time, so they always describe the build week (the weather line 3 is live and follows the selector). Rebuild to refresh the headlines.
- **No comparison with station data yet.** Nothing here has been checked against CPCB station readings; the modelled-data caveat applies to every number.
- **Excel verification after rebuilds.** The shipped `.xlsx` files are generated by Python. After any rebuild, open `AirQuality.xlsx` in desktop Excel, confirm both charts show axis labels, and re-export `media/dashboard.pdf` from Excel.

## Licence & data terms

**Code and workbook: MIT** — see [LICENSE](LICENSE). You may reuse, modify and redistribute the workbook, queries and scripts under MIT.

**The data is not under MIT.** Air-quality and weather values come from Open-Meteo's APIs under *their* terms, re-read 2026-12-10 ([open-meteo.com/en/terms](https://open-meteo.com/en/terms)):

- The **free API is for non-commercial use only**, limited to **<10,000 calls/day** (5,000/hour, 600/minute). This project is non-commercial portfolio work and stays far under those limits (10 calls per build).
- Data obtained through the API is provided under **CC-BY 4.0** with attribution. Air quality attribution: **CAMS — Copernicus Atmosphere Monitoring Service**, via the Open-Meteo Air Quality API; weather via the Open-Meteo Weather API. The Dashboard and README sheet carry this line.
- Open-Meteo provides the data **without warranty** and disclaims liability for inaccuracies or losses from its use — consistent with the modelled-data caveat above.
- **Commercial use requires Open-Meteo's paid API plans**, not this MIT licence. If you fork this for a commercial product, budget for a subscription and keep the CAMS/Open-Meteo attribution.

In short: my licence covers my work; their terms govern their data. Do not redistribute the snapshot CSVs as if they were MIT-licensed data.

## Attribution

Air quality: **CAMS — Copernicus Atmosphere Monitoring Service**, accessed via the [Open-Meteo Air Quality API](https://open-meteo.com/en/docs/air-quality-api). Weather: [Open-Meteo Weather API](https://open-meteo.com/). Both require attribution under CC-BY 4.0 (see Licence & data terms); no API key is used.

## Changelog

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
