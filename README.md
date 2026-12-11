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

## Documentation

| Read this | For |
|---|---|
| [docs/FINDINGS.md](docs/FINDINGS.md) | Detailed findings and the five recommendations with trade-offs |
| [docs/WORKBOOK.md](docs/WORKBOOK.md) | Dashboard layout, the six sheets, formula conventions, why the OOXML looks the way it does |
| [docs/TESTING.md](docs/TESTING.md) | Eight edge cases (API down, new city, bad coordinates, stale data…) and independent reconciliation |
| [docs/METHOD.md](docs/METHOD.md) | Definitions, caveats, known issues |
| [CHANGELOG.md](CHANGELOG.md) | Version history |

---

## Repository structure

```
excel-air-quality-monitor-india/
├── AirQuality.xlsx            # live workbook (formulas)
├── AirQuality_values.xlsx     # values-only snapshot
├── CHANGELOG.md
├── queries.m                  # every Power Query, connection-only functions documented
├── refresh.ps1                # optional unattended refresh + CSV snapshot + log row (COM)
├── refresh_log.csv            # one row appended per builder run (feeds RefreshLog sheet)
├── requirements.txt
├── LICENSE                    # MIT (code + workbook; NOT the data — see Licence & data terms)
├── .gitignore
├── .gitattributes             # normalises line endings (text=auto)
├── docs/
│   ├── FINDINGS.md            # detailed findings + recommendations
│   ├── WORKBOOK.md            # dashboard + workbook internals, build notes
│   ├── TESTING.md             # edge cases tested (E1–E8)
│   └── METHOD.md              # definitions, caveats, known issues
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

There is no API key: both endpoints are public and rate-limited, not authenticated (free tier limits in Licence & data terms below). `AQ_NOW_IST="2026-12-10 00:07"` pins the observed/forecast boundary — used by edge test E3 (see [docs/TESTING.md](docs/TESTING.md)).

**In-Excel refresh (optional):** paste each block from `queries.m` into Power Query → Advanced Editor once, loading `AQ_Hourly` to `tblAQ` on Data and `RefreshStamp` to `Dashboard!F3`; `Data > Refresh All` then works natively in desktop Excel. Function queries (`fnAirQuality`, `fnWeather`) and `qNow` stay connection-only — the Formula.Firewall privacy level is set to *ignore* for this workbook (mixing the `tblCities` workbook table with web sources), a deliberate choice recorded in the README sheet.

**Unattended (optional):** `refresh.ps1` refreshes a wired workbook via COM, writes a values-only CSV to `snapshots/`, and appends a RefreshLog row (best-effort). It requires Excel installed, the PC on, the queries wired in, and background refresh turned off for the two loading queries — test it once by hand before scheduling. The RefreshLog sheet/table (`tblRefreshLog`, backed by `refresh_log.csv`) records each builder/`refresh.ps1` run so timer gaps are visible instead of inferred from a single stamp.

---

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
