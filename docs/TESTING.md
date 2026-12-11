# Edge cases tested

[← Back to README](../README.md)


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
