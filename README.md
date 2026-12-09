# India City Air Quality Monitor

![City ranking by average PM2.5](media/city-ranking.png)

> **Data:** live hourly CAMS air-quality data (via the Open-Meteo Air Quality API) and Open-Meteo weather, for 5 Indian cities, 7 days observed + 2 days forecast, timezone Asia/Kolkata.

**Business question:** which of these cities has the dirtiest air right now and over the past week, at which hours does it peak, and which weather conditions (wind, humidity, temperature) move with it? In short: **where should clean-air attention go, and when?**

**Stack:** Python (API → Excel) · Power Query M (in-Excel refresh path) · Excel tables, formulas and charts

**Deliverables:** `AirQuality.xlsx` (live formulas) · `AirQuality_values.xlsx` (values-only snapshot) · `queries.m` (all M code) · `refresh.ps1`

---

## TL;DR: the five findings

1. **Two cities carry almost all the pollution load.** Kolkata averages **139.8 µg/m³ PM2.5** and Delhi **119.9**, against Mumbai 51.9, Chennai 31.9 and Bengaluru 20.8. Kolkata spent **91.7%** of observed hours above US AQI 150; Delhi **79.7%**; Mumbai **58.9%**. Chennai and Bengaluru never crossed 150.
2. **The worst air is an evening problem, but "evening" differs by city.** Pooled across all cities the dirtiest hour is **22:00**. Per city the peaks are Delhi **08:00**, Kolkata **22:00**, Mumbai **17:00**, Bengaluru **07:00**, Chennai **23:00** — so a single city-wide "peak hour" policy would miss in every city.
3. **Wind is the most reliable weather signal.** Delhi's PM2.5 correlates **−0.57** with wind speed: more ventilation, less pollution. The relationship is slightly *stronger* with a **12-hour lag (−0.61)** than instantaneously, which fits pollution accumulating and then dispersing rather than dispersing as it forms.
4. **Humidity moves with pollution; temperature barely does.** Delhi PM2.5 vs relative humidity is **+0.63** (strong), vs temperature only **−0.18** (very weak). Moist, still air keeps particulates suspended.
5. **Bengaluru is the clean control.** 20.8 µg/m³ average, latest US AQI 87 ("Moderate"), zero hours above 150 — a useful comparison case for what the other four could look like.

Everything is measured on observed hours only (forecast hours are excluded everywhere), and cities are ranked on **average PM2.5 concentration**, not averaged AQI.

---

## KPI snapshot

Snapshot: `snapshots/aq_20261209.csv` · 1,080 rows (5 cities × 216 h) · 960 observed, 120 forecast · latest observed hour 2026-12-09 23:00 IST.

| Metric | Value |
|---|---|
| Cities tracked | 5 (Delhi, Kolkata, Mumbai, Bengaluru, Chennai) |
| Observed city-hours | 960 |
| Avg PM2.5, all cities | 72.8 µg/m³ |
| Dirtiest city (avg PM2.5) | Kolkata — 139.8 µg/m³ |
| Cleanest city (avg PM2.5) | Bengaluru — 20.8 µg/m³ |
| Observed hours above US AQI 150 | 442 of 960 (46.0%) |
| Worst latest reading | Kolkata — US AQI 214, "Very unhealthy" |
| Highest single-hour PM2.5 | Delhi — 218.4 µg/m³ (2026-12-02 00:00) |
| Pooled peak hour | 22:00 |

| City | Avg PM2.5 | Latest PM2.5 | Latest US AQI | Category | Hours >150 | % above | Worst hour |
|---|---|---|---|---|---|---|---|
| Kolkata | **139.8** | 160.2 | 214 | Very unhealthy | 176 | 91.7% | 22:00 |
| Delhi | 119.9 | 84.8 | 141 | Unhealthy for sensitive groups | 153 | 79.7% | 08:00 |
| Mumbai | 51.9 | 56.1 | 104 | Unhealthy for sensitive groups | 113 | 58.9% | 17:00 |
| Chennai | 31.9 | 51.8 | 112 | Unhealthy for sensitive groups | 0 | 0.0% | 23:00 |
| Bengaluru | 20.8 | 35.9 | 87 | Moderate | 0 | 0.0% | 07:00 |

---

## The findings in detail

### 1. Kolkata and Delhi dominate; the gap is not small
Kolkata's weekly average (139.8 µg/m³) is nearly **7×** Bengaluru's (20.8) and roughly 2.3× Mumbai's. In AQI terms Kolkata's latest hour was 214 ("Very unhealthy") while Bengaluru's was 87 ("Moderate"). Two of five cities account for **329 of the 442** observed hours above AQI 150.

### 2. Timing is city-specific
Delhi's dirtiest hour is the **morning (08:00)**; Mumbai's is the **evening rush (17:00)**; Kolkata peaks late at **22:00**; Chennai's is near midnight (**23:00**); Bengaluru's is early morning (**07:00**). Pooling hides all of this — the pooled peak at 22:00 is driven by Kolkata and Chennai. Delhi's day/night split is **110.8 µg/m³ (day) vs 128.9 (night)**: the city does not clean up overnight.

### 3. Wind is the lever; the 12-hour lag is the useful one
Delhi correlations: wind speed **−0.57**, relative humidity **+0.63**, temperature **−0.18**. Lagged wind correlations are **−0.57 (0 h) → −0.56 (3 h) → −0.57 (6 h) → −0.61 (12 h)**: yesterday's wind is at least as informative as this hour's. That is a hint (not proof) that ventilation forecasts could be used a day ahead.

### 4. Humidity, not heat, tracks pollution
A +0.63 correlation with relative humidity, against −0.18 with temperature, points at still, moist air trapping particulates rather than temperature itself driving concentrations. This is association on one week of one city's data, not a causal model.

### 5. Bengaluru shows what "clean" looks like here
20.8 µg/m³ average and no hours above AQI 150 over the week. It is the natural control when asking what policy or geography separates it from the other four.

---

## Recommendations (and the trade-off in each)

| # | Recommendation | Evidence | Trade-off / next step |
|---|---|---|---|
| 1 | **Target Kolkata and Delhi first.** Any monitoring, advisory or enforcement capacity should go to the two cities with 80–92% of hours above AQI 150 before the others. | Kolkata 91.7%, Delhi 79.7% of observed hours >150 | Concentrating effort leaves Mumbai (58.9%) under-served; treat Mumbai as the next tier rather than ignoring it. |
| 2 | **Time advisories per city, not centrally.** Delhi morning, Mumbai evening rush, Kolkata late evening, Chennai near midnight, Bengaluru early morning. | Per-city worst hours 08:00 / 17:00 / 22:00 / 23:00 / 07:00 | Hour-of-week patterns here come from 7 days; confirm over several weeks before hard-coding schedules. |
| 3 | **Use wind forecasts as an early-warning input.** Pair tomorrow's wind with today's PM2.5; the 12-hour lag (−0.61) is as strong as the instantaneous one. | Delhi wind r −0.57 at 0 h, −0.61 at 12 h | Correlation ≠ causation, and one week of one city is thin; validate across cities and seasons. |
| 4 | **Treat humidity as a co-signal for stagnation episodes.** High RH plus low wind is the combination to watch. | RH +0.63, wind −0.57 (Delhi) | Humid days are also hazy for other reasons (fog, hygroscopic growth), so this flags risk, it does not attribute it. |
| 5 | **Screen with this, decide with monitors.** Use the grid model to prioritise where and when, then confirm with CPCB station data before publishing health claims. | CAMS ~11 km modelled grid, not station readings | Station data costs money and time to obtain; the model is free and hourly but smooths local hotspots. |

Every recommendation above is a screening judgement from one 7-day window of modelled data, not an enforcement decision.

---

## Dashboard

| Hourly profile (all cities) | Delhi — observed 7 days |
|---|---|
| ![Diurnal PM2.5 profile](media/hourly-profile.png) | ![Delhi time series](media/timeseries-delhi.png) |

The workbook's Dashboard sheet drives the same views from formulas: a city selector (`C3`) and pollutant selector (`C4`) recalculate the selected-city correlations, day/night split, weekday profile, first-10-hour category check and the chart series. Verified over COM by switching the selector between Delhi, Mumbai and Bengaluru and confirming every dependent block recalculated.

---

## The workbook

`AirQuality.xlsx` — 5 sheets:

| Sheet | Contents |
|---|---|
| **README** | Question, sources/attribution, the modelled-data caveat, refresh instructions, assumptions, limitations, data dictionary |
| **Config** | `tblCities` (City, Lat, Lon, Threshold, Hours) and `tblAQI` (US AQI breakpoints) |
| **Data** | `tblAQ` — 1,080 rows × 13 columns, the hourly city panel |
| **Analysis** | `tblStats` (per-city averages/counts), 24-hour city grid, correlations + lagged correlations, city ranking, day/night and weekday profiles, category check, selected-city chart series, and a Checks block |
| **Dashboard** | KPI tiles, city/pollutant selectors, city summary table with threshold conditional formatting, and 2 charts |

Formula conventions used throughout:

- Every analysis formula filters `tblAQ[IsObserved] = 1`, so forecast hours never enter a result.
- `Config!tblCities[Threshold]` (150 US AQI) drives both the "hours above" counts and the Dashboard's red highlight.
- Ranking is `LARGE` + `INDEX/MATCH` on `tblStats[AvgPM25]`; correlations and the chart series use `INDEX` windows driven by helper cells (selected city, first row, observed-hour count).
- The values workbook is the same workbook with every formula frozen to its computed result.

### Checks (Analysis!A48:C57, also computed live in Excel)

| Check | Result |
|---|---|
| Cities loaded | OK (5) |
| Rows per city (min) | 216 |
| Total rows | 1,080 |
| Observed rows | 960 |
| Forecast rows | 120 |
| Null PM2.5 among observed | 0 |
| Latest observed time | 2026-12-09 23:00 IST |
| Stale flag (`RefreshStamp - latest observed > 3 h`) | OK |

`AirQuality.xlsx` was opened in desktop Excel, fully recalculated, and audited cell-by-cell: **0 error cells** across Analysis and Dashboard, 2 charts present, both named chart ranges resolve, and `AirQuality_values.xlsx` opens with matching numbers.

---

## Repository structure

```
05-Automated Indian Cities Air Pollution Tracker/
├── AirQuality.xlsx            # live workbook (formulas)
├── AirQuality_values.xlsx     # values-only snapshot
├── queries.m                  # every Power Query, connection-only functions documented
├── refresh.ps1                # optional unattended refresh + CSV snapshot (COM)
├── requirements.txt
├── src/
│   └── build_workbook.py      # API fetch -> both workbooks -> snapshot -> media charts
├── snapshots/
│   └── aq_20261209.csv        # values-only CSV of tblAQ for the history layer
└── media/
    ├── city-ranking.png
    ├── hourly-profile.png
    └── timeseries-delhi.png
```

## Reproduce

```bash
pip install -r requirements.txt
python src/build_workbook.py
```

That single command fetches both APIs, then rewrites `AirQuality.xlsx`, `AirQuality_values.xlsx`, the dated CSV snapshot and the three PNGs. There is no API key: both endpoints are public and rate-limited, not authenticated.

**In-Excel refresh (optional):** paste each block from `queries.m` into Power Query → Advanced Editor once, loading `AQ_Hourly` to `tblAQ` on Data and `RefreshStamp` to `Dashboard!F3`; `Data > Refresh All` then works natively in desktop Excel. Function queries (`fnAirQuality`, `fnWeather`) and `qNow` stay connection-only — the Formula.Firewall privacy level is set to *ignore* for this workbook (mixing the `tblCities` workbook table with web sources), a deliberate choice recorded in the README sheet.

**Unattended (optional):** `refresh.ps1` refreshes a wired workbook via COM and writes a values-only CSV to `snapshots/`. It requires Excel installed, the PC on, the queries wired in, and background refresh turned off for the two loading queries — test it once by hand before scheduling.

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

## Caveats

- **Modelled, not monitored.** CAMS values are a ~11 km grid analysis/forecast, not official monitoring-station readings. They smooth local hotspots; a single grid cell stands in for each city. Verify against CPCB stations before any enforcement or health claim.
- **US AQI, not Indian AQI.** `us_aqi` uses EPA breakpoints; India's national AQI has different bands and a different pollutant set. They are not interchangeable and are never mixed here.
- **Short window.** Seven observed days is enough to see a weekly pattern for 5 cities, not enough to claim a season or a trend. The snapshot CSVs plus `AQ_History` exist to extend the window over time.
- **AQI is worst-pollutant.** The AQI can be driven by a pollutant other than PM2.5, so the AQI category and the PM2.5 ranking can disagree — the workbook ranks on PM2.5 concentration deliberately.
- **Correlation, not causation.** Weather correlations are one week of one city at a time; the selected-city selector recomputes them, and they move with the city chosen.
- **Refresh paths differ.** The shipped workbooks are generated by Python from the live APIs; in-Excel refresh needs `queries.m` pasted once. Neither path works in Excel for the web.

## Attribution

Air quality: **CAMS — Copernicus Atmosphere Monitoring Service**, accessed via the [Open-Meteo Air Quality API](https://open-meteo.com/en/docs/air-quality-api). Weather: [Open-Meteo Weather API](https://open-meteo.com/). Both are free for non-commercial use and require attribution; this line and the Dashboard caveat satisfy it. No API key is used.

## License

MIT — see [LICENSE](LICENSE).
