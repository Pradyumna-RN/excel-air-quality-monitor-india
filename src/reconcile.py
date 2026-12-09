"""Independent reconciliation: recompute headline numbers from the exported
snapshot CSV (stdlib only) and compare them with AirQuality_values.xlsx.

This is the "how do you know it's right?" check: the CSV in snapshots/ is a
values-only export of tblAQ, and this script derives per-city average PM2.5,
hours above threshold and share above threshold from it without using any
workbook formula, then diffs against the values workbook's Analysis table.

Usage:  python src/reconcile.py
Exit code 0 = all cities match within tolerance.
"""
import csv
import sys
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
TOL_AVG = 0.05      # µg/m³
TOL_PCT = 0.0005    # share units (0.05 pp)


def main() -> int:
    snaps = sorted((ROOT / "snapshots").glob("aq_*.csv"))
    if not snaps:
        print("no snapshot CSV found")
        return 1
    snap = snaps[-1]
    rows = list(csv.DictReader(snap.open(encoding="utf-8")))
    for r in rows:
        for k in ("pm2_5", "pm10", "us_aqi", "temp", "rh", "wind"):
            r[k] = float(r[k]) if r[k] not in ("", None) else None
        r["IsObserved"] = int(r["IsObserved"])

    wb = load_workbook(ROOT / "AirQuality_values.xlsx")
    cfg, ana = wb["Config"], wb["Analysis"]
    thr = {}
    for row in cfg.iter_rows(min_row=2, max_col=5, values_only=True):
        if not row[0]:
            break
        thr[row[0]] = row[3]
    expected = {}
    for row in ana.iter_rows(min_row=2, max_row=1 + len(thr), values_only=True):
        if row[0]:
            expected[row[0]] = dict(avg=row[1], above=row[2], pct=row[3])

    print(f"Reconciling {snap.name} ({len(rows)} rows) against AirQuality_values.xlsx")
    print(f"{'City':10s} {'n_obs':>5s} {'avg CSV':>9s} {'avg XLSX':>9s} {'above CSV':>9s} {'above XLSX':>10s} {'pct CSV':>8s} {'pct XLSX':>9s}  verdict")
    ok_all = True
    for city, t in thr.items():
        cr = [r for r in rows if r["City"] == city and r["IsObserved"] == 1]
        pm = [r["pm2_5"] for r in cr if r["pm2_5"] is not None]
        avg = sum(pm) / len(pm)
        above = sum(1 for r in cr if r["us_aqi"] is not None and r["us_aqi"] > t)
        with_aqi = sum(1 for r in cr if r["us_aqi"] is not None)
        pct = above / with_aqi if with_aqi else 0.0
        e = expected[city]
        ok = abs(avg - e["avg"]) <= TOL_AVG and above == e["above"] and abs(pct - e["pct"]) <= TOL_PCT
        ok_all &= ok
        print(f"{city:10s} {len(cr):5d} {avg:9.4f} {e['avg']:9.4f} {above:9d} {e['above']:10d} "
              f"{pct:8.4f} {e['pct']:9.4f}  {'OK' if ok else 'MISMATCH'}")
    print("RESULT:", "PASS — all cities match" if ok_all else "FAIL — investigate")
    return 0 if ok_all else 1


if __name__ == "__main__":
    sys.exit(main())
