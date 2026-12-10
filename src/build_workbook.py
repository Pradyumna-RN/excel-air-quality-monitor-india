"""Build the India City Air Quality Monitor workbooks from the live Open-Meteo APIs.

Reproducible, headless equivalent of the Power Query pipeline in queries.m:
fetches CAMS air-quality + Open-Meteo weather for the configured cities,
writes snapshots/aq_YYYYMMDD.csv, AirQuality.xlsx (live formulas) and
AirQuality_values.xlsx (values-only snapshot for reviewers), plus chart
previews in media/.

Usage:  python src/build_workbook.py
No API key required. See README.md for attribution and caveats.
"""
from __future__ import annotations

import csv
import math
import os
from datetime import datetime, timedelta, timezone
from pathlib import Path

import requests
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.worksheet.page import PageMargins
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.filters import AutoFilter, FilterColumn, Filters
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent.parent
AQ_URL = "https://air-quality-api.open-meteo.com/v1/air-quality"
WX_URL = "https://api.open-meteo.com/v1/forecast"
PAST_DAYS, FORECAST_DAYS = 7, 2
DEFAULT_CITY, DEFAULT_POLLUTANT = "Delhi", "PM2.5"

# City | Lat | Lon | Threshold (US AQI flag level). Coordinates: 4 decimals.
CITIES = [
    ("Delhi", 28.6139, 77.2090, 150),
    ("Kolkata", 22.5726, 88.3639, 150),
    ("Mumbai", 19.0760, 72.8777, 150),
    ("Bengaluru", 12.9716, 77.5946, 150),
    ("Chennai", 13.0827, 80.2707, 150),
]
AQI_SCALE = [
    (0, "Good"), (51, "Moderate"), (101, "Unhealthy for sensitive groups"),
    (151, "Unhealthy"), (201, "Very unhealthy"), (301, "Hazardous"),
]
IST = timezone(timedelta(hours=5, minutes=30))
WEEKDAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]

NAVY = "0F3B4D"
TEAL = "177E89"
AMBER = "E8A33D"
LIGHT = "EEF3F5"
GREY_TEXT = "5A6B73"
thin = Side(style="thin", color="D5DEE3")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def now_ist_naive() -> datetime:
    # AQ_NOW_IST="2026-12-10 00:07" pins the observed/forecast boundary.
    # Used by the just-after-midnight edge-case test (see README) and for
    # reproducible rebuilds; unset in normal use.
    pinned = os.environ.get("AQ_NOW_IST")
    if pinned:
        return datetime.fromisoformat(pinned)
    return datetime.now(IST).replace(tzinfo=None)


# India bounding box (generous: mainland + islands). A swapped lat/lon or a
# 0,0 "Gulf of Guinea" coordinate still returns plausible-looking API data,
# so coordinates are validated before any fetch and again by the Excel
# Checks block (tblCities is user-editable in the workbook).
INDIA_LAT, INDIA_LON = (6.0, 38.0), (68.0, 98.0)


def validate_cities():
    bad = [f"{city} (lat={lat}, lon={lon})" for city, lat, lon, _t in CITIES
           if not (INDIA_LAT[0] <= lat <= INDIA_LAT[1] and INDIA_LON[0] <= lon <= INDIA_LON[1])]
    if bad:
        raise SystemExit(
            "Refusing to build: coordinate(s) outside India bounding box "
            f"(lat {INDIA_LAT[0]:.0f}–{INDIA_LAT[1]:.0f}, lon {INDIA_LON[0]:.0f}–{INDIA_LON[1]:.0f}): "
            + "; ".join(bad) + ". Fix CITIES in src/build_workbook.py / tblCities.")


def fetch_rows() -> tuple[list[dict], datetime]:
    """Fetch AQ + weather per city, merge on hour, derive spec columns."""
    validate_cities()
    now = now_ist_naive()
    rows: list[dict] = []
    for city, lat, lon, _thr in CITIES:
        aq = requests.get(AQ_URL, params={
            "latitude": lat, "longitude": lon, "hourly": "pm2_5,pm10,us_aqi",
            "past_days": PAST_DAYS, "forecast_days": FORECAST_DAYS, "timezone": "Asia/Kolkata",
        }, timeout=60)
        aq.raise_for_status()
        wx = requests.get(WX_URL, params={
            "latitude": lat, "longitude": lon,
            "hourly": "temperature_2m,relative_humidity_2m,wind_speed_10m",
            "past_days": PAST_DAYS, "forecast_days": FORECAST_DAYS, "timezone": "Asia/Kolkata",
        }, timeout=60)
        wx.raise_for_status()
        h, w = aq.json()["hourly"], wx.json()["hourly"]
        wx_by_time = {t: i for i, t in enumerate(w["time"])}
        for i, tstr in enumerate(h["time"]):
            t = datetime.fromisoformat(tstr)
            j = wx_by_time.get(tstr)
            rows.append({
                "City": city, "time": t, "Date": t.date(), "Hour": t.hour,
                "DayPart": "Day" if 6 <= t.hour < 18 else "Night",
                "Weekday": WEEKDAYS[t.weekday()],
                "IsObserved": 1 if t <= now else 0,
                "pm2_5": h["pm2_5"][i], "pm10": h["pm10"][i], "us_aqi": h["us_aqi"][i],
                "temp": w["temperature_2m"][j] if j is not None else None,
                "rh": w["relative_humidity_2m"][j] if j is not None else None,
                "wind": w["wind_speed_10m"][j] if j is not None else None,
            })
    rows.sort(key=lambda r: (r["City"], r["time"]))
    return rows, now


def load_rows_from_csv(path, now):
    """Offline rebuild: read a values-only snapshot CSV (same columns as tblAQ)
    instead of calling the APIs. IsObserved is recomputed against `now`."""
    rows = []
    with open(path, encoding="utf-8", newline="") as f:
        for r in csv.DictReader(f):
            t = datetime.fromisoformat(r["time"])
            def num(k):
                v = r[k]
                return float(v) if v not in ("", None) else None
            rows.append({
                "City": r["City"], "time": t, "Date": t.date(), "Hour": t.hour,
                "DayPart": "Day" if 6 <= t.hour < 18 else "Night",
                "Weekday": WEEKDAYS[t.weekday()],
                "IsObserved": 1 if t <= now else 0,
                "pm2_5": num("pm2_5"), "pm10": num("pm10"), "us_aqi": num("us_aqi"),
                "temp": num("temp"), "rh": num("rh"), "wind": num("wind"),
            })
    rows.sort(key=lambda r: (r["City"], r["time"]))
    return rows


def pearson(xs, ys) -> float | None:
    pairs = [(x, y) for x, y in zip(xs, ys) if x is not None and y is not None]
    if len(pairs) < 3:
        return None
    mx = sum(p[0] for p in pairs) / len(pairs)
    my = sum(p[1] for p in pairs) / len(pairs)
    num = sum((x - mx) * (y - my) for x, y in pairs)
    den = math.sqrt(sum((x - mx) ** 2 for x, _ in pairs) * sum((y - my) ** 2 for _, y in pairs))
    return num / den if den else None


def strength(r) -> str:
    if r is None:
        return "n/a"
    a = abs(r)
    word = "very weak" if a < 0.2 else "weak" if a < 0.4 else "moderate" if a < 0.6 else "strong"
    return word + (" negative" if r < 0 else " positive")


# --- OOXML formula serialization -------------------------------------------
# Excel stores post-2007 functions with _xlfn prefixes in the file XML, and
# LET/LAMBDA parameter names with an _xlpm. prefix; plain names make Excel
# refuse the file or show #NAME?. Verified against formulas authored by
# Excel itself over COM (see README "Build notes"): FILTER is the one
# _xlfn._xlws.* function here, the rest are _xlfn.*. Spill defined names are
# stored as _xlfn.ANCHORARRAY(ref), not ref#. This transformer rewrites the
# plain formulas below into that form inside the saved sheet XML.
import html as _html
import re as _re
import zipfile as _zipfile
from xml.sax.saxutils import escape as _xml_escape, unescape as _xml_unescape

_XLFN = {"LET", "LAMBDA", "MAP", "XLOOKUP", "SEQUENCE", "SORTBY", "UNIQUE",
         "TAKE", "DROP", "MAXIFS", "MINIFS"}
_XLWS = {"FILTER"}
_IDENT = _re.compile(r"[A-Za-z_][A-Za-z0-9_.]*")


def _split_top(s: str) -> list[str]:
    parts, depth_p, depth_b, cur, i = [], 0, 0, [], 0
    while i < len(s):
        ch = s[i]
        if ch == '"':
            j = i + 1
            while j < len(s):
                if s[j] == '"':
                    if j + 1 < len(s) and s[j + 1] == '"':
                        j += 2; continue
                    break
                j += 1
            cur.append(s[i:j + 1]); i = j + 1; continue
        if ch == "(":
            depth_p += 1
        elif ch == ")":
            depth_p -= 1
        elif ch == "[":
            depth_b += 1
        elif ch == "]":
            depth_b -= 1
        elif ch == "," and depth_p == 0 and depth_b == 0:
            parts.append("".join(cur)); cur = []; i += 1; continue
        cur.append(ch); i += 1
    parts.append("".join(cur))
    return parts


def _matching(s: str, start: int) -> int:
    """Index of the ')' matching the '(' at s[start]."""
    depth, i = 0, start
    while i < len(s):
        ch = s[i]
        if ch == '"':
            i += 1
            while i < len(s) and s[i] != '"':
                i += 1
        elif ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth == 0:
                return i
        i += 1
    raise ValueError(f"unbalanced parens in {s!r}")


def _replace_word(s: str, name: str, repl: str) -> str:
    out, i = [], 0
    while i < len(s):
        if s[i] == '"':
            j = i + 1
            while j < len(s):
                if s[j] == '"':
                    if j + 1 < len(s) and s[j + 1] == '"':
                        j += 2; continue
                    break
                j += 1
            out.append(s[i:j + 1]); i = j + 1; continue
        m = _IDENT.match(s, i)
        if m:
            out.append(repl if m.group(0) == name else m.group(0))
            i = m.end(); continue
        out.append(s[i]); i += 1
    return "".join(out)


def _transform_expr(s: str) -> str:
    out, i = [], 0
    while i < len(s):
        if s[i] == '"':
            j = i + 1
            while j < len(s):
                if s[j] == '"':
                    if j + 1 < len(s) and s[j + 1] == '"':
                        j += 2; continue
                    break
                j += 1
            out.append(s[i:j + 1]); i = j + 1; continue
        m = _IDENT.match(s, i)
        if m and m.end() < len(s) and s[m.end()] == "(":
            fname = m.group(0).upper()
            close = _matching(s, m.end())
            args = _split_top(s[m.end() + 1:close])
            pargs = [_transform_expr(a) for a in args]
            if fname == "LET":
                names = [pargs[k].strip() for k in range(0, len(pargs) - 1, 2)]
                for idx, nm in enumerate(names):
                    if _IDENT.fullmatch(nm):
                        pargs[2 * idx] = "_xlpm." + nm
                        for j in range(2 * idx + 1, len(pargs)):
                            pargs[j] = _replace_word(pargs[j], nm, "_xlpm." + nm)
                out.append("_xlfn.LET(" + ",".join(pargs) + ")")
            elif fname == "LAMBDA":
                for k, p in enumerate([a.strip() for a in pargs[:-1]]):
                    if _IDENT.fullmatch(p):
                        pargs[k] = "_xlpm." + p
                        pargs[-1] = _replace_word(pargs[-1], p, "_xlpm." + p)
                out.append("_xlfn.LAMBDA(" + ",".join(pargs) + ")")
            elif fname in _XLWS:
                out.append(f"_xlfn._xlws.{fname}(" + ",".join(pargs) + ")")
            elif fname in _XLFN:
                out.append(f"_xlfn.{fname}(" + ",".join(pargs) + ")")
            else:
                out.append(fname + "(" + ",".join(pargs) + ")")
            i = close + 1; continue
        if m:
            out.append(m.group(0)); i = m.end(); continue
        out.append(s[i]); i += 1
    return "".join(out)


_SPILL = _re.compile(r"(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)#")


def _fix_spills(s: str) -> str:
    """ref# is stored by Excel as _xlfn.ANCHORARRAY(ref) inside formulas."""
    parts = _re.split(r'("(?:[^"]|"")*")', s)
    for k in range(0, len(parts), 2):
        parts[k] = _SPILL.sub(lambda m: f"_xlfn.ANCHORARRAY({m.group(1)})", parts[k])
    return "".join(parts)


def postprocess_formulas(path: Path):
    """Rewrite every <f> in sheet XML to Excel's own serialization."""
    pat = _re.compile(r"(<f[^>]*>)(.*?)(</f>)", _re.S)
    with _zipfile.ZipFile(path) as zin:
        items = [(info, zin.read(info.filename)) for info in zin.infolist()]
    changed = []
    for info, data in items:
        if info.filename.startswith("xl/worksheets/") and info.filename.endswith(".xml"):
            xml = data.decode("utf-8")
            def repl(mo):
                body = _html.unescape(mo.group(2))  # also decodes &#181; style refs (openpyxl without lxml)
                return mo.group(1) + _xml_escape(_fix_spills(_transform_expr(body))) + mo.group(3)
            xml2 = pat.sub(repl, xml)
            changed.append((info, xml2.encode("utf-8")))
        elif info.filename.startswith("xl/charts/chart") and info.filename.endswith(".xml"):
            xml = data.decode("utf-8")
            # openpyxl omits sourceLinked on data-label formats; Excel then ignores the
            # format and prints full precision (145.1032609). Make it explicit.
            xml = _re.sub(r'<numFmt formatCode="([^"]*)"\s*/>', r'<numFmt formatCode="\1" sourceLinked="0" />', xml)
            changed.append((info, xml.encode("utf-8")))
        else:
            changed.append((info, data))
    with _zipfile.ZipFile(path, "w", _zipfile.ZIP_DEFLATED) as zout:
        for info, data in changed:
            zi = _zipfile.ZipInfo(info.filename, info.date_time)
            zi.compress_type = _zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zout.writestr(zi, data)


def aqi_category(aqi) -> str:
    if aqi is None:
        return "Unknown"
    label = "Unknown"
    for mn, cat in AQI_SCALE:
        if aqi >= mn:
            label = cat
    return label


def compute(rows) -> dict:
    """Python mirrors of every Excel formula — used for the values workbook,
    the README Findings text and the media chart previews."""
    thr = {c[0]: c[3] for c in CITIES}
    stats, hour_grid, daypart, weekday = {}, {}, {}, {}
    obs = [r for r in rows if r["IsObserved"] == 1]
    for city, *_ in CITIES:
        cr = [r for r in obs if r["City"] == city]
        pm = [r["pm2_5"] for r in cr if r["pm2_5"] is not None]
        above = sum(1 for r in cr if r["us_aqi"] is not None and r["us_aqi"] > thr[city])
        with_aqi = sum(1 for r in cr if r["us_aqi"] is not None)
        latest = max(cr, key=lambda r: r["time"]) if cr else None
        hours = {}
        for hr in range(24):
            vals = [r["pm2_5"] for r in cr if r["Hour"] == hr and r["pm2_5"] is not None]
            hours[hr] = sum(vals) / len(vals) if vals else None
        hour_grid[city] = hours
        worst_hour = max(hours, key=lambda k: hours[k] if hours[k] is not None else -1)
        stats[city] = {
            "avg": sum(pm) / len(pm) if pm else None, "above": above,
            "pct": above / with_aqi if with_aqi else 0.0,
            "latest_pm": latest["pm2_5"] if latest else None,
            "latest_aqi": latest["us_aqi"] if latest else None,
            "worst_hour": worst_hour, "n_obs": len(cr),
        }
        daypart[city] = {}
        for part in ("Day", "Night"):
            vals = [r["pm2_5"] for r in cr if r["DayPart"] == part and r["pm2_5"] is not None]
            daypart[city][part] = sum(vals) / len(vals) if vals else None
        weekday[city] = {}
        for wd in WEEKDAYS:
            vals = [r["pm2_5"] for r in cr if r["Weekday"] == wd and r["pm2_5"] is not None]
            weekday[city][wd] = sum(vals) / len(vals) if vals else None
    city_names = [c[0] for c in CITIES]
    all_city_hour = {hr: (sum(hour_grid[c][hr] for c in city_names) / len(city_names)) for hr in range(24)}
    ranking = sorted(city_names, key=lambda c: stats[c]["avg"], reverse=True)

    sel = [r for r in obs if r["City"] == DEFAULT_CITY]
    corr = {v: pearson([r["pm2_5"] for r in sel], [r[v] for r in sel]) for v in ("wind", "rh", "temp")}
    lag_corr = {}
    for lag in (0, 3, 6, 12):
        lag_corr[lag] = pearson([r["pm2_5"] for r in sel][lag:], [r["wind"] for r in sel][: len(sel) - lag]) if lag else corr["wind"]
    latest_obs = max(r["time"] for r in obs)
    return {"stats": stats, "hour_grid": hour_grid, "all_city_hour": all_city_hour,
            "ranking": ranking, "corr": corr, "lag_corr": lag_corr, "daypart": daypart,
            "weekday": weekday, "latest_obs": latest_obs,
            "null_pm_obs": sum(1 for r in obs if r["pm2_5"] is None),
            "sel_obs": sel}


# ---------------------------------------------------------------- styling
def style_header_row(ws, row, cols, fill=NAVY):
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def section_title(ws, cell_range, text, fill=NAVY, size=12):
    ws.merge_cells(cell_range)
    c = ws[cell_range.split(":")[0]]
    c.value = text
    c.font = Font(name="Calibri", bold=True, color="FFFFFF", size=size)
    c.fill = PatternFill("solid", fgColor=fill)
    c.alignment = Alignment(horizontal="left", vertical="center")


def add_table(ws, name, ref, style="TableStyleMedium2"):
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    ws.add_table(t)
    return t


# ---------------------------------------------------------------- workbook
def build(rows, now, calc, values_only: bool, out_path: Path):
    wb = Workbook()
    live = not values_only
    obs_count = len(calc["sel_obs"])

    # ---------- README sheet (short sections, no clipped text)
    ws = wb.active
    ws.title = "README"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 84
    AMBER_BG = "FFF3D6"

    def r_band(row, text, fill=NAVY):
        ws.merge_cells(f"A{row}:C{row}")
        c = ws[f"A{row}"]
        c.value = text
        c.font = Font(name="Calibri", bold=True, size=12, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[row].height = 22

    def r_para(row, label, text, fill=None, link=None):
        lab = ws.cell(row=row, column=1, value=label)
        lab.font = Font(name="Calibri", bold=True, size=11, color=NAVY)
        lab.alignment = Alignment(vertical="top", wrap_text=True, indent=1)
        ws.merge_cells(f"B{row}:C{row}")
        c = ws.cell(row=row, column=2, value=text)
        c.font = Font(name="Calibri", size=11)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        lines = max(1, -(-len(text) // 100))
        ws.row_dimensions[row].height = max(20, 15.5 * lines + 6)
        if fill:
            for col in (1, 2, 3):
                ws.cell(row=row, column=col).fill = PatternFill("solid", fgColor=fill)
        if link:
            lab.hyperlink = link
            lab.font = Font(name="Calibri", bold=True, size=11, color="0563C1", underline="single")

    ws.merge_cells("A1:C1")
    ws["A1"] = "India City Air Quality Monitor"
    ws["A1"].font = Font(name="Calibri", bold=True, size=20, color=NAVY)
    ws.row_dimensions[1].height = 32
    ws.merge_cells("A2:C2")
    ws["A2"] = ("Hourly PM2.5, US AQI and weather for 5 Indian cities — which city is worst, "
                "when it peaks, and what the weather is doing.")
    ws["A2"].font = Font(name="Calibri", italic=True, size=11, color=GREY_TEXT)

    r = 4
    r_band(r, "START HERE — 3 steps"); r += 1
    r_para(r, "1 · Open the Dashboard", "Key numbers are at the top, the charts are in the middle, and the Findings panel (right-hand side) states the conclusions in plain English.", link="#'Dashboard'!A1"); r += 1
    r_para(r, "2 · Pick a city and pollutant", "Use the two yellow cells on the Dashboard (City = C3, Pollutant = C4). The time-series chart, weather correlations and day/night/weekday numbers follow your choice."); r += 1
    r_para(r, "3 · Check the data status", "Dashboard cell F4 should say OK. STALE means the data is more than 3 hours old — refresh before quoting any number."); r += 2

    r_band(r, "READ FIRST — what this data is, and is not", fill="B26B00"); r += 1
    r_para(r, "Modelled, not measured", "Values come from the CAMS atmospheric model (~11 km grid) delivered by Open-Meteo. They are NOT readings from official monitoring stations and smooth out local hotspots. Confirm with CPCB station data before any health or enforcement claim.", fill=AMBER_BG); r += 1
    r_para(r, "US AQI, not India's AQI", "The AQI here is the US scale (us_aqi). India's national AQI uses different bands. The two are never mixed in this workbook.", fill=AMBER_BG); r += 1
    r_para(r, "One week of history", "7 days observed (plus 2 forecast days that are excluded from every result). Good for a weekly pattern, not for a season or a trend.", fill=AMBER_BG); r += 2

    r_band(r, "SHEET GUIDE (click a name to jump)"); r += 1
    for name, desc in (
        ("Dashboard", "Key numbers, city comparison, charts, AQI legend and findings. Start here."),
        ("Analysis", "Every calculation: per-city stats, hour-by-city grid, weather correlations, ranking, checks."),
        ("Data", "tblAQ — the hourly table (City × hour: PM2.5, PM10, US AQI, temperature, humidity, wind)."),
        ("Config", "tblCities (city, latitude, longitude, threshold) and tblAQI (US AQI category bands)."),
        ("RefreshLog", "One row per refresh run, so gaps in refreshing are visible."),
    ):
        r_para(r, name, desc, link=f"#'{name}'!A1"); r += 1
    r += 1

    r_band(r, "HOW THE NUMBERS ARE CALCULATED"); r += 1
    r_para(r, "Observed vs forecast", "IsObserved = 1 for hours up to the current IST hour. Every Analysis formula filters on it, so forecast hours never enter a result."); r += 1
    r_para(r, "Ranking", "Cities are ranked by average PM2.5 concentration (µg/m³), not by averaged AQI — AQI is non-linear and reflects the worst pollutant at that hour."); r += 1
    r_para(r, "Threshold flag", "A city's Latest US AQI turns red when it is above that city's threshold (default 150, editable in Config). Hours-above-threshold use the same value."); r += 1
    r_para(r, "Weather link", "Correlation (r) between PM2.5 and wind / humidity / temperature for the selected city. r runs from −1 to +1. It shows association, not cause."); r += 1
    r_para(r, "Checks", "Analysis rows 48–59: cities loaded, rows per city, observed vs forecast counts, null PM2.5, latest observed time, coordinate sanity (India bounding box), refresh age and the STALE flag."); r += 2

    r_band(r, "REFRESHING THE DATA"); r += 1
    r_para(r, "This file", "Built from the live APIs by python src/build_workbook.py. Run it again to refresh; it rewrites both workbooks and saves a CSV snapshot."); r += 1
    r_para(r, "Optional: inside Excel", "Paste the queries from queries.m into Power Query (Advanced Editor), load AQ_Hourly to tblAQ and RefreshStamp to Dashboard!F3, then use Data > Refresh All. Set privacy levels to ignore for this workbook (a workbook table is mixed with web sources). Desktop Excel only; the timer works only while the file is open."); r += 1
    r_para(r, "Optional: unattended", "refresh.ps1 + Windows Task Scheduler (PC on, desktop Excel installed, queries wired in)."); r += 2

    r_band(r, "DATA DICTIONARY (tblAQ columns)"); r += 1
    for j, h in enumerate(("Column", "Unit", "Meaning"), start=1):
        ws.cell(row=r, column=j, value=h)
    style_header_row(ws, r, 3, fill=TEAL); r += 1
    dictionary = [
        ("City", "text", "City name, from Config > tblCities"),
        ("time", "date-time (IST)", "Hour the value refers to"),
        ("Date / Hour / Weekday", "derived", "Calendar date, hour 0–23, day name"),
        ("DayPart", "Day / Night", "Day = 06:00–17:59 IST, Night = all other hours"),
        ("IsObserved", "1 / 0", "1 = hour has passed (counted); 0 = forecast (excluded)"),
        ("pm2_5 / pm10", "µg/m³", "Modelled fine / coarse particulate matter (CAMS via Open-Meteo)"),
        ("us_aqi", "index", "US AQI — the worst pollutant at that hour"),
        ("temp", "°C", "Air temperature at 2 m (Open-Meteo)"),
        ("rh", "%", "Relative humidity at 2 m (Open-Meteo)"),
        ("wind", "km/h", "Wind speed at 10 m (Open-Meteo)"),
    ]
    for a_, u_, m_ in dictionary:
        ws.cell(row=r, column=1, value=a_).font = Font(name="Calibri", bold=True, size=10)
        ws.cell(row=r, column=1).alignment = Alignment(indent=1)
        ws.cell(row=r, column=2, value=u_).font = Font(name="Calibri", size=10)
        ws.cell(row=r, column=3, value=m_).font = Font(name="Calibri", size=10)
        for col in (1, 2, 3):
            ws.cell(row=r, column=col).border = BORDER
        r += 1
    r += 1

    r_band(r, "SOURCES AND LICENCE"); r += 1
    r_para(r, "Attribution", "Air quality: CAMS — Copernicus Atmosphere Monitoring Service, via the Open-Meteo Air Quality API. Weather: Open-Meteo Weather API. No API key is used."); r += 1
    r_para(r, "Licence", "Code and workbook: MIT. The data is not MIT: Open-Meteo's free API is for non-commercial use (CC-BY 4.0, attribution required). Commercial use needs Open-Meteo's paid plan."); r += 2

    worst, clean = calc["ranking"][0], calc["ranking"][-1]
    peak_hour = max(calc["all_city_hour"], key=calc["all_city_hour"].get)
    strong_var = max(calc["corr"], key=lambda k: abs(calc["corr"][k]) if calc["corr"][k] is not None else -1)
    var_label = {"wind": "wind speed", "rh": "relative humidity", "temp": "temperature"}[strong_var]
    findings = (
        f"On observed hours over the last 7 days, {worst} has the worst air "
        f"(avg PM2.5 {calc['stats'][worst]['avg']:.0f} µg/m³) and {clean} the cleanest "
        f"({calc['stats'][clean]['avg']:.0f} µg/m³). Across the five cities pollution peaks at "
        f"{peak_hour:02d}:00 IST on average. For {DEFAULT_CITY}, {var_label} shows the strongest "
        f"weather association with PM2.5 (r = {calc['corr'][strong_var]:.2f}, {strength(calc['corr'][strong_var])}) — "
        "an association in one week of modelled data, not proof of cause."
    )
    r_band(r, "FINDINGS (this build)"); r += 1
    r_para(r, "Summary", findings); r += 1
    r_para(r, "Values-only copy", "AirQuality_values.xlsx holds the same sheets with every formula replaced by its value — for reviewers without Excel, or for quick reading."); r += 1
    ws.freeze_panes = "A3"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    # ---------- Sheets in tab order: README, Dashboard, Analysis, Data,
    # Config, RefreshLog. Created upfront so print-title local indexes and
    # tab order are right by construction; sections below populate by name.
    for _name in ("Dashboard", "Analysis", "Data", "Config", "RefreshLog"):
        if _name not in wb.sheetnames:
            wb.create_sheet(_name)

    # ---------- Config
    cfg = wb["Config"]
    cfg.sheet_view.showGridLines = False
    cfg.sheet_properties.tabColor = TEAL
    for col, val in zip("ABCDE", ["City", "Lat", "Lon", "Threshold", "Hours"]):
        cfg[f"{col}1"] = val
    style_header_row(cfg, 1, 5, fill=TEAL)
    for i, (city, lat, lon, thr) in enumerate(CITIES, start=2):
        cfg.cell(row=i, column=1, value=city)
        cfg.cell(row=i, column=2, value=lat).number_format = "0.0000"
        cfg.cell(row=i, column=3, value=lon).number_format = "0.0000"
        cfg.cell(row=i, column=4, value=thr).number_format = "0"
        h = cfg.cell(row=i, column=5)
        if live:
            h.value = f"=COUNTIF(tblAQ[City],tblCities[[#This Row],[City]])"
        else:
            h.value = sum(1 for r in rows if r["City"] == city)
        h.number_format = "0"
    add_table(cfg, "tblCities", f"A1:E{1 + len(CITIES)}")
    cfg["G1"], cfg["H1"] = "Min", "Category"
    for c in ("G1", "H1"):
        cfg[c].font = Font(name="Calibri", bold=True, color="FFFFFF")
        cfg[c].fill = PatternFill("solid", fgColor=TEAL)
        cfg[c].alignment = Alignment(horizontal="center")
    for i, (mn, cat) in enumerate(AQI_SCALE, start=2):
        cfg.cell(row=i, column=7, value=mn)
        cfg.cell(row=i, column=8, value=cat)
    add_table(cfg, "tblAQI", "G1:H7")
    cfg.column_dimensions["A"].width = 16
    cfg.column_dimensions["G"].width = 10
    cfg.column_dimensions["H"].width = 34
    cfg["A9"] = "Notes"
    cfg["A9"].font = Font(name="Calibri", bold=True, color=NAVY)
    cfg.merge_cells("A10:H12")
    cfg["A10"] = ("Threshold is the US AQI level that flags a city red on the Dashboard (edit per city). "
                  "Hours counts this city's rows in tblAQ (a data-completeness check). "
                  "Lat/Lon kept to 4 decimals. tblAQI holds US breakpoints only — India's national AQI uses different bands and must not be mixed in.")
    cfg["A10"].alignment = Alignment(wrap_text=True, vertical="top")

    # ---------- Data
    dat = wb["Data"]
    dat.sheet_properties.tabColor = AMBER
    headers = ["City", "time", "Date", "Hour", "DayPart", "Weekday", "IsObserved",
               "pm2_5", "pm10", "us_aqi", "temp", "rh", "wind"]
    for j, h in enumerate(headers, start=1):
        dat.cell(row=1, column=j, value=h)
    style_header_row(dat, 1, len(headers))
    for i, r0 in enumerate(rows, start=2):
        vals = [r0[h] for h in headers]
        for j, v in enumerate(vals, start=1):
            c = dat.cell(row=i, column=j, value=v)
            if h := headers[j - 1]:
                pass
            if headers[j - 1] == "time":
                c.number_format = "yyyy-mm-dd hh:mm"
            elif headers[j - 1] == "Date":
                c.number_format = "yyyy-mm-dd"
            elif headers[j - 1] in ("pm2_5", "pm10", "temp"):
                c.number_format = "0.0"
            elif headers[j - 1] in ("us_aqi", "rh", "Hour", "IsObserved"):
                c.number_format = "0"
            elif headers[j - 1] == "wind":
                c.number_format = "0.0"
    last = len(rows) + 1
    add_table(dat, "tblAQ", f"A1:M{last}")
    # Timeline presentation: the table filter is preset to IsObserved = 1
    # and forecast rows are hidden + greyed, so the sheet as opened ends at
    # the latest observed hour — future-dated rows (e.g. tonight 23:00 when
    # it is 02:00) cannot be mistaken for data. COUNTIF/INDEX windows still
    # see hidden rows; clearing the filter reveals them (greyed).
    dat.tables["tblAQ"].autoFilter = AutoFilter(
        ref=f"A1:M{last}",
        filterColumn=[FilterColumn(colId=6, filters=Filters(filter=["1"]))])
    for i, r0 in enumerate(rows, start=2):
        if r0["IsObserved"] == 0:
            dat.row_dimensions[i].hidden = True
    dat.conditional_formatting.add(f"A2:M{last}", FormulaRule(
        formula=["$G2=0"], fill=PatternFill("solid", fgColor="EDEDED"),
        font=Font(color="8A8A8A", italic=True)))
    widths = [12, 17, 12, 8, 10, 11, 12, 10, 10, 10, 10, 8, 10]
    for j, w_ in enumerate(widths, start=1):
        dat.column_dimensions[get_column_letter(j)].width = w_
    dat.freeze_panes = "A2"
    # NOTE: do not also set dat.auto_filter.ref — a worksheet autoFilter on
    # top of the table's own filter makes Excel refuse the file on open
    # (bisected over COM; the table already provides the filter buttons).
    dat.sheet_properties.pageSetUpPr.fitToPage = True
    dat.page_setup.orientation = "landscape"
    dat.page_setup.fitToWidth = 1

    # ---------- Analysis
    ana = wb["Analysis"]
    ana.sheet_view.showGridLines = False
    ana.sheet_properties.tabColor = TEAL
    st = calc["stats"]
    # Layout is derived from the city count, so adding a city to CITIES
    # (which writes tblCities) regenerates every block — hour grid, ranking,
    # dashboard summary and heatmap — with no manual formula edits. For the
    # shipped 5 cities this resolves to the historical layout: city columns
    # B:F, all-city avg G, correlations H:J, day/series L:M, helper N:O.
    cl = get_column_letter
    n_cities = len(CITIES)
    city_last = 1 + n_cities            # last city column (F for 5 cities)
    avg_col = n_cities + 2              # all-city average column (G)
    corr_col = avg_col + 1              # Variable/Lag/Rank block starts (H)
    day_col = corr_col + 4              # DayPart/series block starts (L)
    helper_col = day_col + 2            # helper labels (N)
    helper_val = helper_col + 1         # helper values (O)
    hv3, hv4 = f"${cl(helper_val)}$3", f"${cl(helper_val)}$4"
    # tblStats A1:G6. This-row refs are written in the canonical form Excel
    # stores them in ([@City] shorthand is rewritten to [[#This Row],[City]];
    # the shorthand does not survive a file round-trip).
    stats_headers = ["City", "AvgPM25", "HoursAbove", "PctAbove", "Latest", "LatestAQI", "WorstHour"]
    for j, h in enumerate(stats_headers, start=1):
        ana.cell(row=1, column=j, value=h)
    style_header_row(ana, 1, 7, fill=TEAL)
    for i, (city, *_rest) in enumerate(CITIES, start=2):
        ana.cell(row=i, column=1, value=city)
        if live:
            row_ref = f"tblStats[[#This Row],[City]]"
            ana.cell(row=i, column=2, value=f"=AVERAGEIFS(tblAQ[pm2_5],tblAQ[City],{row_ref},tblAQ[IsObserved],1)")
            ana.cell(row=i, column=3, value=f'=COUNTIFS(tblAQ[City],{row_ref},tblAQ[IsObserved],1,tblAQ[us_aqi],">"&INDEX(tblCities[Threshold],MATCH({row_ref},tblCities[City],0)))')
            ana.cell(row=i, column=4, value='=IFERROR(tblStats[[#This Row],[HoursAbove]]/COUNTIFS(tblAQ[City],tblStats[[#This Row],[City]],tblAQ[IsObserved],1,tblAQ[us_aqi],"<>"),0)')
            ana.cell(row=i, column=5, value=f"=LET(t,MAXIFS(tblAQ[time],tblAQ[City],{row_ref},tblAQ[IsObserved],1),SUMIFS(tblAQ[pm2_5],tblAQ[City],{row_ref},tblAQ[time],t))")
            ana.cell(row=i, column=6, value=f"=LET(t,MAXIFS(tblAQ[time],tblAQ[City],{row_ref},tblAQ[IsObserved],1),SUMIFS(tblAQ[us_aqi],tblAQ[City],{row_ref},tblAQ[time],t))")
            ana.cell(row=i, column=7, value=f"=INDEX($A$10:$A$33,MATCH(MAX(INDEX($B$10:${cl(city_last)}$33,,MATCH({row_ref},$B$9:${cl(city_last)}$9,0))),INDEX($B$10:${cl(city_last)}$33,,MATCH({row_ref},$B$9:${cl(city_last)}$9,0)),0))")
        else:
            s = st[city]
            ana.cell(row=i, column=2, value=s["avg"]); ana.cell(row=i, column=3, value=s["above"])
            ana.cell(row=i, column=4, value=s["pct"]); ana.cell(row=i, column=5, value=s["latest_pm"])
            ana.cell(row=i, column=6, value=s["latest_aqi"]); ana.cell(row=i, column=7, value=s["worst_hour"])
        ana.cell(row=i, column=2).number_format = "0.0"
        ana.cell(row=i, column=4).number_format = "0.0%"
        ana.cell(row=i, column=5).number_format = "0.0"
        ana.cell(row=i, column=6).number_format = "0"
        if live:
            ana.cell(row=i, column=7).number_format = '00":00"'
        elif isinstance(st[city]["worst_hour"], (int, float)):
            ana.cell(row=i, column=7).number_format = '00":00"'
    add_table(ana, "tblStats", f"A1:G{1 + n_cities}")

    # Selected-city helper block (cols N:O for 5 cities) — drives the
    # correlations and the per-row chart series with classic INDEX windows
    # (no spill needed). Grouped in the UI (outline button above col L).
    ana.cell(row=1, column=helper_col, value="Selected-city helper")
    ana.cell(row=1, column=helper_col).font = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
    ana.cell(row=1, column=helper_col).fill = PatternFill("solid", fgColor=TEAL)
    helpers = [
        ("Selected city", "=Dashboard!$C$3" if live else DEFAULT_CITY),
        ("First row in tblAQ", "=MATCH(Dashboard!$C$3,tblAQ[City],0)" if live else 1),
        ("Observed hours", "=COUNTIFS(tblAQ[City],Dashboard!$C$3,tblAQ[IsObserved],1)" if live else obs_count),
    ]
    for k, (label, value) in enumerate(helpers):
        row = 2 + k
        ana.cell(row=row, column=helper_col, value=label).font = Font(name="Calibri", size=10, color=GREY_TEXT)
        c = ana.cell(row=row, column=helper_val, value=value)
        c.font = Font(name="Calibri", bold=True, size=10, color=NAVY)
        c.alignment = Alignment(horizontal="left")

    # Hour grid A8:(avg)33 — B..(city_last) cities, then all-city average
    section_title(ana, f"A8:{cl(avg_col)}8", "Average PM2.5 by hour of day — observed only (µg/m³)")
    ana.row_dimensions[8].height = 20
    ana.cell(row=9, column=1, value="Hour")
    for j, (city, *_r) in enumerate(CITIES, start=2):
        ana.cell(row=9, column=j, value=city)
    ana.cell(row=9, column=avg_col, value="All-city avg")
    style_header_row(ana, 9, avg_col, fill=NAVY)
    for hr in range(24):
        row = 10 + hr
        ana.cell(row=row, column=1, value=hr)
        for j, (city, *_r) in enumerate(CITIES, start=2):
            cell = ana.cell(row=row, column=j)
            cell.value = (f"=AVERAGEIFS(tblAQ[pm2_5],tblAQ[City],{get_column_letter(j)}$9,tblAQ[Hour],$A{row},tblAQ[IsObserved],1)"
                          if live else calc["hour_grid"][city][hr])
            cell.number_format = "0.0"
        g = ana.cell(row=row, column=avg_col, value=f"=AVERAGE(B{row}:{cl(city_last)}{row})" if live else calc["all_city_hour"][hr])
        g.number_format = "0.0"
        g.font = Font(name="Calibri", bold=True, color=NAVY)
    # Colour-blind-safe sequential scale (pale blue -> sand -> vermillion,
    # Okabe-Ito family): luminance-ordered, never red/green only. The numbers
    # are printed in every cell regardless.
    ana.conditional_formatting.add(f"B10:{cl(city_last)}33", ColorScaleRule(
        start_type="min", start_color="E3EEF7", mid_type="percentile", mid_value=55,
        mid_color="F2C572", end_type="max", end_color="D55E00"))

    # Correlations (corr_col..+2, rows1-5) with selected city Dashboard!$C$3
    section_title(ana, f"{cl(corr_col)}1:{cl(corr_col + 2)}1", f"Weather correlations — {DEFAULT_CITY} (selected city)")
    if live:
        ana.cell(row=1, column=corr_col).value = '="Weather correlations — "&Dashboard!$C$3&" (selected city)"'
    for j, h in enumerate(["Variable", "r", "Strength"], start=corr_col):
        c = ana.cell(row=2, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    corr_vars = [("Wind speed (km/h)", "wind"), ("Relative humidity (%)", "rh"), ("Temperature (°C)", "temp")]
    for k, (label, var) in enumerate(corr_vars):
        row = 3 + k
        ana.cell(row=row, column=corr_col, value=label)
        if live:
            ana.cell(row=row, column=corr_col + 1, value=(
                "=IFERROR(LET("
                f"p,INDEX(tblAQ[pm2_5],{hv3}):INDEX(tblAQ[pm2_5],{hv3}+{hv4}-1),"
                f"w,INDEX(tblAQ[{var}],{hv3}):INDEX(tblAQ[{var}],{hv3}+{hv4}-1),"
                "CORREL(p,w)),\"n/a\")"))
            rc = f"{cl(corr_col + 1)}{row}"
            ana.cell(row=row, column=corr_col + 2, value=f"=IFERROR(IF(ABS({rc})<0.2,\"very weak\",IF(ABS({rc})<0.4,\"weak\",IF(ABS({rc})<0.6,\"moderate\",\"strong\")))&IF({rc}<0,\" negative\",\" positive\"),\"n/a\")")
        else:
            ana.cell(row=row, column=corr_col + 1, value=calc["corr"][var])
            ana.cell(row=row, column=corr_col + 2, value=strength(calc["corr"][var]))
        ana.cell(row=row, column=corr_col + 1).number_format = "0.00"

    # Lagged correlations
    section_title(ana, f"{cl(corr_col)}7:{cl(corr_col + 2)}7", "Lagged correlation — wind leading PM2.5")
    ana.cell(row=8, column=corr_col, value="Lag (hours)")
    ana.cell(row=8, column=corr_col + 1, value="r")
    for j in (corr_col, corr_col + 1):
        c = ana.cell(row=8, column=j)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    for k, lag in enumerate((0, 3, 6, 12)):
        row = 9 + k
        ana.cell(row=row, column=corr_col, value=lag)
        cell = ana.cell(row=row, column=corr_col + 1)
        if live:
            # wind leads PM2.5 by lag hours: pair PM at t+L with wind at t
            lc = f"${cl(corr_col)}{row}"
            cell.value = (f"=IFERROR(LET(p,INDEX(tblAQ[pm2_5],{hv3}+{lc}):INDEX(tblAQ[pm2_5],{hv3}+{hv4}-1),"
                          f"w,INDEX(tblAQ[wind],{hv3}):INDEX(tblAQ[wind],{hv3}+{hv4}-1-{lc}),"
                          "CORREL(p,w)),\"n/a\")")
        else:
            cell.value = calc["lag_corr"][lag]
        cell.number_format = "0.00"
    ana.merge_cells(f"{cl(corr_col)}13:{cl(corr_col + 2)}13")
    ana.cell(row=13, column=corr_col, value="Correlation is not causation.")
    ana.cell(row=13, column=corr_col).font = Font(name="Calibri", italic=True, color=GREY_TEXT, size=10)

    # Ranking (corr_col..+2, header row16, one row per city)
    section_title(ana, f"{cl(corr_col)}15:{cl(corr_col + 2)}15", "City ranking by Avg PM2.5 (desc)")
    for j, h in enumerate(["Rank", "City", "AvgPM25"], start=corr_col):
        c = ana.cell(row=16, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    if live:
        # Classic ranking (LARGE + MATCH) instead of the SORTBY spill variant:
        # works in every Excel version and needs no dynamic-array support.
        for k in range(len(CITIES)):
            row = 17 + k
            ana.cell(row=row, column=corr_col, value=f"=ROW()-16")
            ana.cell(row=row, column=corr_col + 2, value=f"=LARGE(tblStats[AvgPM25],${cl(corr_col)}{row})")
            ana.cell(row=row, column=corr_col + 1, value=f"=INDEX(tblStats[City],MATCH(${cl(corr_col + 2)}{row},tblStats[AvgPM25],0))")
    else:
        for k, city in enumerate(calc["ranking"]):
            ana.cell(row=17 + k, column=corr_col, value=k + 1)
            ana.cell(row=17 + k, column=corr_col + 1, value=city)
            ana.cell(row=17 + k, column=corr_col + 2, value=st[city]["avg"]).number_format = "0.0"

    # Day vs Night + Weekday for selected city (day_col..day_col+1)
    section_title(ana, f"{cl(day_col)}1:{cl(day_col + 1)}1", f"Day vs Night — {DEFAULT_CITY}")
    if live:
        ana.cell(row=1, column=day_col).value = '="Day vs Night — "&Dashboard!$C$3'
    for j, h in enumerate(["DayPart", "AvgPM25"], start=day_col):
        c = ana.cell(row=2, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    for k, part in enumerate(("Day", "Night")):
        row = 3 + k
        ana.cell(row=row, column=day_col, value=part)
        cell = ana.cell(row=row, column=day_col + 1)
        cell.value = (f"=AVERAGEIFS(tblAQ[pm2_5],tblAQ[City],Dashboard!$C$3,tblAQ[DayPart],${cl(day_col)}{row},tblAQ[IsObserved],1)"
                      if live else calc["daypart"][DEFAULT_CITY][part])
        cell.number_format = "0.0"
    section_title(ana, f"{cl(day_col)}6:{cl(day_col + 1)}6", f"By weekday — {DEFAULT_CITY}")
    if live:
        ana.cell(row=6, column=day_col).value = '="By weekday — "&Dashboard!$C$3'
    for j, h in enumerate(["Weekday", "AvgPM25"], start=day_col):
        c = ana.cell(row=7, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    for k, wd in enumerate(WEEKDAYS):
        row = 8 + k
        ana.cell(row=row, column=day_col, value=wd)
        cell = ana.cell(row=row, column=day_col + 1)
        cell.value = (f"=AVERAGEIFS(tblAQ[pm2_5],tblAQ[City],Dashboard!$C$3,tblAQ[Weekday],${cl(day_col)}{row},tblAQ[IsObserved],1)"
                      if live else calc["weekday"][DEFAULT_CITY][wd])
        cell.number_format = "0.0"

    # Selected-city series for the chart (day_col..day_col+1, rows16-209)
    section_title(ana, f"{cl(day_col)}16:{cl(day_col + 1)}16", "Selected-city series (chart source)")
    ana.cell(row=17, column=day_col, value="time")
    ana.cell(row=17, column=day_col + 1, value="value")
    ana.cell(row=17, column=helper_col, value="axis label")
    for j in (day_col, day_col + 1, helper_col):
        c = ana.cell(row=17, column=j)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    # Per-row classic formulas: one fixed 192-row window (max observed hours
    # per city for past_days=7), NA() beyond the observed block so the chart
    # shows gaps rather than forecast values. Replaces the FILTER spill.
    series_last = 17 + 192
    if live:
        for k in range(192):
            row = 18 + k
            t = ana.cell(row=row, column=day_col,
                         value=f"=IF({k}<{hv4},INDEX(tblAQ[time],{hv3}+{k}),NA())")
            t.number_format = "yyyy-mm-dd hh:mm"
            v = ana.cell(row=row, column=day_col + 1,
                         value=(f"=IF({k}<{hv4},IF(Dashboard!$C$4=\"PM2.5\","
                                f"INDEX(tblAQ[pm2_5],{hv3}+{k}),INDEX(tblAQ[pm10],{hv3}+{k})),NA())"))
            v.number_format = "0.0"
            ana.cell(row=row, column=helper_col,
                     value=f'=IF(ISNUMBER({cl(day_col)}{row}),IF(HOUR({cl(day_col)}{row})=0,TEXT({cl(day_col)}{row},"dd-mmm"),""),"")')
    else:
        for k, r0 in enumerate(calc["sel_obs"]):
            ana.cell(row=18 + k, column=helper_col, value=r0["time"].strftime("%d-%b") if r0["time"].hour == 0 else "")
            ana.cell(row=18 + k, column=day_col, value=r0["time"]).number_format = "yyyy-mm-dd hh:mm"
            ana.cell(row=18 + k, column=day_col + 1, value=r0["pm2_5"]).number_format = "0.0"
        for k in range(len(calc["sel_obs"]), 192):
            ana.cell(row=18 + k, column=day_col + 1, value=None)

    # Category check spill A35:C46
    section_title(ana, "A35:C35", f"Category check — first 10 observed hours, {DEFAULT_CITY}")
    if live:
        ana["A35"].value = '="Category check — first 10 observed hours, "&Dashboard!$C$3'
    for j, h in enumerate(["time", "us_aqi", "Category (US)"], start=1):
        c = ana.cell(row=36, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    if live:
        for k in range(10):
            row = 37 + k
            ana.cell(row=row, column=1, value=f"=INDEX(tblAQ[time],{hv3}+{k})").number_format = "yyyy-mm-dd hh:mm"
            ana.cell(row=row, column=2, value=f"=INDEX(tblAQ[us_aqi],{hv3}+{k})").number_format = "0"
            ana.cell(row=row, column=3, value=f"=XLOOKUP(B{row},tblAQI[Min],tblAQI[Category],\"Unknown\",-1)")
    else:
        for k, r0 in enumerate(calc["sel_obs"][:10]):
            ana.cell(row=37 + k, column=1, value=r0["time"]).number_format = "yyyy-mm-dd hh:mm"
            ana.cell(row=37 + k, column=2, value=r0["us_aqi"]).number_format = "0"
            ana.cell(row=37 + k, column=3, value=aqi_category(r0["us_aqi"]))

    # Checks block A48:C59. The stale flag has two triggers: stamp-vs-data
    # mismatch (partial refresh) and stamp age vs NOW() — the second is what
    # fires after an offline/failed refresh, when both stamp and data are
    # old together and the mismatch test alone would still say OK.
    section_title(ana, "A48:C48", "Checks")
    for j, h in enumerate(["Check", "Result", "Expected / note"], start=1):
        c = ana.cell(row=49, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    n_city = len(CITIES)
    expected_rows = f"{n_city} cities × {(PAST_DAYS + FORECAST_DAYS) * 24} h"
    stale_live = "=IF(OR(RefreshStamp-B56>3/24,NOW()-RefreshStamp>3/24),\"STALE\",\"OK\")"
    coords_live = ('=IF(SUMPRODUCT(--(tblCities[Lat]<6)+--(tblCities[Lat]>38)+'
                   '--(tblCities[Lon]<68)+--(tblCities[Lon]>98))=0,"OK","BAD COORDS")')
    checks = [
        ("Cities loaded", '=IF(ROUND(SUMPRODUCT((tblAQ[City]<>"")/COUNTIF(tblAQ[City],tblAQ[City]&"")),6)=ROWS(tblCities[City]),"OK","MISSING CITY")',
         "OK" if live else "OK", f"{n_city} cities"),
        ("Rows per city (min)", "=MIN(tblCities[Hours])",
         min(sum(1 for r in rows if r["City"] == c0) for c0, *_ in CITIES), expected_rows),
        ("Total rows", "=COUNTA(tblAQ[City])", len(rows), expected_rows),
        ("Observed rows", "=COUNTIF(tblAQ[IsObserved],1)", sum(r["IsObserved"] for r in rows), "time <= now IST"),
        ("Forecast rows", "=COUNTIF(tblAQ[IsObserved],0)", sum(1 - r["IsObserved"] for r in rows), "excluded from all analysis"),
        ("Null PM2.5 (observed)", '=COUNTIFS(tblAQ[IsObserved],1,tblAQ[pm2_5],"")', calc["null_pm_obs"], "0 expected"),
        ("Latest observed time", "=MAXIFS(tblAQ[time],tblAQ[IsObserved],1)", calc["latest_obs"], "closest hour <= refresh stamp"),
        ("Stale flag", stale_live, "OK" if now - calc["latest_obs"] <= timedelta(hours=3) else "STALE", "STALE if stamp−latest > 3 h OR stamp age > 3 h"),
        ("Coordinates sane", coords_live, "OK", "India bbox lat 6–38, lon 68–98"),
        ("Refresh age (h)", "=ROUND((NOW()-RefreshStamp)*24,1)", 0.0, "< 3 h, else STALE above"),
    ]
    for k, (label, formula, value, note) in enumerate(checks):
        row = 50 + k
        ana.cell(row=row, column=1, value=label)
        cell = ana.cell(row=row, column=2, value=formula if live else value)
        if label == "Latest observed time":
            cell.number_format = "yyyy-mm-dd hh:mm"
        elif label == "Refresh age (h)":
            cell.number_format = "0.0"
        ana.cell(row=row, column=3, value=note).font = Font(name="Calibri", color=GREY_TEXT, size=10)
    ana.conditional_formatting.add("B57", FormulaRule(formula=['$B$57="STALE"'],
        fill=PatternFill("solid", fgColor="F8D7DA"), font=Font(color="842029", bold=True)))
    ana.conditional_formatting.add("B58", FormulaRule(formula=['$B$58="BAD COORDS"'],
        fill=PatternFill("solid", fgColor="F8D7DA"), font=Font(color="842029", bold=True)))
    ana.conditional_formatting.add("B59", FormulaRule(formula=['$B$59>3'],
        fill=PatternFill("solid", fgColor="F8D7DA"), font=Font(color="842029", bold=True)))
    ana.conditional_formatting.add("B50:B58", FormulaRule(formula=['$B50="OK"'],
        font=Font(color="1E7B34", bold=True)))
    for rr in range(50, 60):
        ana.cell(row=rr, column=2).alignment = Alignment(horizontal="center")
    widths = ([25] + [12] * n_cities + [12, 22, 11, 20, 4, 19, 13, 20, 14])
    # city column B keeps a touch more room for its header
    widths[1] = 18
    for col_idx, w_ in enumerate(widths, start=1):
        ana.column_dimensions[cl(col_idx)].width = w_
    # Helper/series columns grouped (outline "-" above the columns); left
    # expanded so the chart still plots — collapse is a viewing choice.
    ana.column_dimensions.group(cl(day_col), cl(helper_val), outline_level=1, hidden=False)
    ana.freeze_panes = "A2"
    ana.sheet_properties.pageSetUpPr.fitToPage = True
    ana.page_setup.orientation = "landscape"
    ana.page_setup.fitToWidth = 1
    # No inputs live on Analysis: protect it (no password — Review >
    # Unprotect Sheet). Config stays editable (thresholds, coordinates).
    ana.protection.sheet = True

    # Named ranges for the chart series. The spec uses spill refs
    # (Analysis!$M$18#); a '#' written into a defined name makes Excel
    # refuse the file (it stores spill names as _xlfn.ANCHORARRAY(ref)),
    # and this build does not spill dynamic arrays at all, so the series
    # block is a fixed 192-row window of per-row formulas and the names
    # are plain ranges. The chart/name ranges end at the build-time
    # observed extent (17 + obs_count) so the time axis stops at the
    # latest observed hour instead of running into tonight's forecast
    # hours (e.g. axis to 23:00 when built at 02:00).
    wb.defined_names.add(DefinedName(name="rngTime", attr_text=f"Analysis!${cl(day_col)}$18:${cl(day_col)}${17 + obs_count}"))
    wb.defined_names.add(DefinedName(name="rngPM", attr_text=f"Analysis!${cl(day_col + 1)}$18:${cl(day_col + 1)}${17 + obs_count}"))
    wb.defined_names.add(DefinedName(name="rngRankCity", attr_text=f"Analysis!${cl(corr_col + 1)}$17:${cl(corr_col + 1)}${16 + n_cities}"))
    wb.defined_names.add(DefinedName(name="rngRankVal", attr_text=f"Analysis!${cl(corr_col + 2)}$17:${cl(corr_col + 2)}${16 + n_cities}"))
    wb.defined_names.add(DefinedName(name="RefreshStamp", attr_text="Dashboard!$F$3"))

    # ---------- Dashboard
    db = wb["Dashboard"]
    db.sheet_view.showGridLines = False
    db.sheet_properties.tabColor = NAVY
    for col, w_ in zip("ABCDEFGH", [20, 20, 20, 20, 20, 20, 20, 20]):
        db.column_dimensions[col].width = w_
    db.merge_cells("A1:H1")
    db["A1"] = "India City Air Quality Monitor"
    db["A1"].font = Font(name="Calibri", bold=True, size=20, color="FFFFFF")
    db["A1"].fill = PatternFill("solid", fgColor=NAVY)
    db["A1"].alignment = Alignment(vertical="center")
    db.row_dimensions[1].height = 34
    db.merge_cells("A2:H2")
    db["A2"] = "Which cities have the worst air now and over the last 7 days — and at which hours does it peak?"
    db["A2"].font = Font(name="Calibri", italic=True, size=12, color=NAVY)
    db["A2"].alignment = Alignment(vertical="center")
    db.row_dimensions[2].height = 22

    db.merge_cells("A3:B3"); db["A3"] = "City:"
    db["A3"].alignment = Alignment(horizontal="right", vertical="center")
    db["C3"] = DEFAULT_CITY
    db["C3"].font = Font(name="Calibri", bold=True, size=13, color=NAVY)
    db["C3"].fill = PatternFill("solid", fgColor="FFF3D6")
    db["C3"].border = BORDER
    db.merge_cells("D3:E3"); db["D3"] = "Last refreshed (IST):"
    db["D3"].alignment = Alignment(horizontal="right", vertical="center")
    db.merge_cells("F3:G3"); db["F3"] = now
    db["F3"].number_format = "dd-mmm-yyyy hh:mm"
    db["F3"].font = Font(name="Calibri", bold=True, size=12)

    db.merge_cells("A4:B4"); db["A4"] = "Pollutant:"
    db["A4"].alignment = Alignment(horizontal="right", vertical="center")
    db["C4"] = DEFAULT_POLLUTANT
    db["C4"].font = Font(name="Calibri", bold=True, size=13, color=NAVY)
    db["C4"].fill = PatternFill("solid", fgColor="FFF3D6")
    db["C4"].border = BORDER
    db.merge_cells("D4:E4"); db["D4"] = "Data status:"
    db["D4"].alignment = Alignment(horizontal="right", vertical="center")
    db.merge_cells("F4:G4")
    cell = db["F4"]
    cell.value = ('=IF(OR(RefreshStamp-MAXIFS(tblAQ[time],tblAQ[IsObserved],1)>3/24,NOW()-RefreshStamp>3/24),"STALE","OK")' if live
                  else ("STALE" if now - calc["latest_obs"] > timedelta(hours=3) else "OK"))
    cell.font = Font(name="Calibri", bold=True, size=13, color=TEAL)
    db.conditional_formatting.add("F4:G4", FormulaRule(formula=['$F$4="STALE"'],
        fill=PatternFill("solid", fgColor="F8D7DA"), font=Font(color="842029", bold=True)))
    dv_city = DataValidation(type="list", formula1=f"Config!$A$2:$A${1 + n_cities}", allow_blank=False)
    dv_city.error = "Pick a city from Config."
    dv_city.prompt = "Selected city drives the time-series chart and weather correlations."
    db.add_data_validation(dv_city); dv_city.add("C3")
    dv_pol = DataValidation(type="list", formula1='"PM2.5,PM10"', allow_blank=False)
    db.add_data_validation(dv_pol); dv_pol.add("C4")

    db.merge_cells("A5:H5")
    db["A5"] = ("Data: CAMS (Copernicus Atmosphere Monitoring Service) via Open-Meteo — modelled on a ~11 km grid, "
                "not official station readings. AQI is the US scale. Weather: Open-Meteo. Data terms: see README sheet.")
    db["A5"].alignment = Alignment(wrap_text=True, vertical="center")
    db["A5"].font = Font(name="Calibri", size=10, color=GREY_TEXT, italic=True)
    db.row_dimensions[5].height = 30

    section_title(db, "A6:H6", "1 · KEY NUMBERS — observed hours, last 7 days")
    db.row_dimensions[6].height = 22
    kpis = [
        ("A7:B7", "A8:B8", "A9:B9", "WORST CITY (avg PM2.5)",
         "=INDEX(tblStats[City],MATCH(MAX(tblStats[AvgPM25]),tblStats[AvgPM25],0))" if live else worst,
         '="Avg PM2.5 "&TEXT(MAX(tblStats[AvgPM25]),"0.0")&" µg/m³"' if live else f"Avg PM2.5 {st[worst]['avg']:.1f} µg/m³"),
        ("C7:D7", "C8:D8", "C9:D9", "CLEANEST CITY (avg PM2.5)",
         "=INDEX(tblStats[City],MATCH(MIN(tblStats[AvgPM25]),tblStats[AvgPM25],0))" if live else clean,
         '="Avg PM2.5 "&TEXT(MIN(tblStats[AvgPM25]),"0.0")&" µg/m³"' if live else f"Avg PM2.5 {st[clean]['avg']:.1f} µg/m³"),
        ("E7:F7", "E8:F8", "E9:F9", "AVG PM2.5 ACROSS CITIES",
         "=AVERAGE(tblStats[AvgPM25])" if live else sum(s["avg"] for s in st.values()) / len(st),
         "Mean of the city averages"),
        ("G7:H7", "G8:H8", "G9:H9", "HOURS ABOVE 150 US AQI",
         "=SUM(tblStats[HoursAbove])" if live else sum(s["above"] for s in st.values()),
         "Observed hours only · all cities"),
    ]
    for lbl_range, val_range, sub_range, label, value, sub in kpis:
        db.merge_cells(lbl_range)
        c = db[lbl_range.split(":")[0]]
        c.value = label
        c.font = Font(name="Calibri", bold=True, size=10, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center", vertical="center")
        db.merge_cells(val_range)
        v = db[val_range.split(":")[0]]
        v.value = value
        v.font = Font(name="Calibri", bold=True, size=17, color=NAVY)
        v.alignment = Alignment(horizontal="center", vertical="center")
        v.fill = PatternFill("solid", fgColor=LIGHT)
        if "AVG PM2.5 ACROSS" in label:
            v.number_format = '0.0" µg/m³"'
        db.merge_cells(sub_range)
        s = db[sub_range.split(":")[0]]
        s.value = sub
        s.font = Font(name="Calibri", size=10, color=GREY_TEXT)
        s.alignment = Alignment(horizontal="center")
    db.row_dimensions[8].height = 30

    section_title(db, "A11:H11", "2 · CITY COMPARISON — ranked on average PM2.5 (red = latest AQI above threshold)")
    db.row_dimensions[11].height = 22
    for j, h in enumerate(["City", "Avg PM2.5 (µg/m³)", "Latest PM2.5 (µg/m³)", "Latest US AQI", "Hours above threshold", "% of hours above", "Peak hour (IST)", "Threshold (US AQI)"], start=1):
        c = db.cell(row=12, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    for k, (city, *_r) in enumerate(CITIES):
        row = 13 + k
        src = 2 + k  # tblStats row
        formulas = [f"=Analysis!A{src}", f"=Analysis!B{src}", f"=Analysis!E{src}", f"=Analysis!F{src}",
                    f"=Analysis!C{src}", f"=Analysis!D{src}", f"=Analysis!G{src}",
                    f"=INDEX(tblCities[Threshold],MATCH($A{row},tblCities[City],0))"]
        values = [city, st[city]["avg"], st[city]["latest_pm"], st[city]["latest_aqi"],
                  st[city]["above"], st[city]["pct"], st[city]["worst_hour"], CITIES[k][3]]
        for j in range(1, 9):
            c = db.cell(row=row, column=j, value=formulas[j - 1] if live else values[j - 1])
            c.border = BORDER
            c.alignment = Alignment(horizontal="center")
            if j == 1:
                c.alignment = Alignment(horizontal="left")
                c.font = Font(name="Calibri", bold=True, color=NAVY)
            if j in (2, 3):
                c.number_format = "0.0"
            if j == 4 or j == 5:
                c.number_format = "0"
            if j == 6:
                c.number_format = "0.0%"
            if j == 7 and isinstance(values[6], (int, float)):
                c.number_format = '00":00"'
    # CF formulas cannot use table structured references (Excel rejects the
    # file); compare against the threshold column H already on this sheet.
    db.conditional_formatting.add(f"D13:D{12 + n_cities}", FormulaRule(
        formula=["$D13>$H13"],
        fill=PatternFill("solid", fgColor="F8D7DA"), font=Font(color="842029", bold=True)))
    db.conditional_formatting.add(f"B13:B{12 + n_cities}", ColorScaleRule(
        start_type="min", start_color="E3EEF7", mid_type="percentile", mid_value=50,
        mid_color="F2C572", end_type="max", end_color="D55E00"))
    # (The old one-line note under the summary moved into the How-to-read
    # panel at I4:L8 — a fixed note row would collide with city row 6+.)

    section_title(db, "A19:H19", "3 · SELECTED CITY OVER TIME — change City / Pollutant in C3 / C4")
    db["A19"] = ('="3 · "&UPPER($C$3)&" — "&$C$4&" over time (observed hours). Change City / Pollutant in C3 / C4"' if live
                 else f"3 · {DEFAULT_CITY.upper()} — {DEFAULT_POLLUTANT} over time (observed hours). Change City / Pollutant in C3 / C4")
    db.row_dimensions[19].height = 22
    line = LineChart()
    line.title = None
    line.legend = None
    line.varyColors = False
    line.style = 2
    line.height = 9.5
    line.width = 27
    line.y_axis.title = "PM2.5 / PM10 (µg/m³)"
    line.y_axis.title.overlay = False
    line.x_axis.title = None
    line.y_axis.delete = False
    line.x_axis.delete = False
    line.x_axis.axPos = "b"
    line.x_axis.auto = False
    line.x_axis.tickLblSkip = 1
    line.x_axis.tickMarkSkip = 24
    line.y_axis.number_format = "0"
    line.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="D5DEE3"))
    data = Reference(ana, min_col=day_col + 1, min_row=17, max_row=17 + obs_count)
    cats_ref = Reference(ana, min_col=helper_col, min_row=18, max_row=17 + obs_count)
    line.add_data(data, titles_from_data=True)
    line.set_categories(cats_ref)
    s0 = line.series[0]
    s0.graphicalProperties.line.solidFill = NAVY
    s0.graphicalProperties.line.width = 22000
    s0.marker.symbol = "none"
    s0.smooth = False
    db.add_chart(line, "A20")

    section_title(db, "A38:H38", "4 · CITY RANKING — average PM2.5, observed hours (µg/m³)")
    db.row_dimensions[38].height = 22
    bar = BarChart()
    bar.type = "bar"
    bar.title = None
    bar.legend = None
    bar.varyColors = False
    bar.style = 10
    bar.height = 8.5
    bar.width = 27
    bar.gapWidth = 60
    bar.x_axis.delete = False
    bar.y_axis.delete = False
    bar.x_axis.title = None
    bar.y_axis.title = "Average PM2.5 (µg/m³, observed hours)"
    bar.y_axis.title.overlay = False
    bar.x_axis.scaling.orientation = "maxMin"   # first (dirtiest) city at the top
    bar.y_axis.crosses = "max"                  # keep the value axis at the bottom
    bar.y_axis.number_format = "0"
    bar.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="D5DEE3"))
    bar_data = Reference(ana, min_col=corr_col + 2, min_row=16, max_row=16 + n_cities)
    bar_cats = Reference(ana, min_col=corr_col + 1, min_row=17, max_row=16 + n_cities)
    bar.add_data(bar_data, titles_from_data=True)
    bar.set_categories(bar_cats)
    bar.series[0].graphicalProperties.solidFill = TEAL
    bar.series[0].graphicalProperties.line.solidFill = TEAL
    bar.dataLabels = DataLabelList()
    bar.dataLabels.showVal = True
    bar.dataLabels.showSerName = False
    bar.dataLabels.showCatName = False
    bar.dataLabels.showLegendKey = False
    bar.dataLabels.numFmt = "0"
    db.add_chart(bar, "A39")

    section_title(db, "A56:H56", "5 · WHEN DOES IT PEAK — average PM2.5 by hour of day (darker = dirtier, µg/m³)")
    db.row_dimensions[56].height = 22
    db.cell(row=57, column=1, value="Hour")
    for j, (city, *_r) in enumerate(CITIES, start=2):
        db.cell(row=57, column=j, value=f"=Config!A{1 + j - 1}" if live else city)
    db.cell(row=57, column=avg_col, value="All-city avg")
    style_header_row(db, 57, avg_col + 1)
    for hr in range(24):
        row = 58 + hr
        db.cell(row=row, column=1, value=hr).alignment = Alignment(horizontal="center")
        for j in range(2, avg_col + 1):
            src_col = get_column_letter(j)
            c = db.cell(row=row, column=j)
            c.value = f"=Analysis!{src_col}{10 + hr}" if live else calc["hour_grid"][CITIES[j - 2][0]][hr] if j <= city_last else calc["all_city_hour"][hr]
            c.number_format = "0.0"
            c.alignment = Alignment(horizontal="center")
    db.conditional_formatting.add(f"B58:{cl(city_last)}81", ColorScaleRule(
        start_type="min", start_color="E3EEF7", mid_type="percentile", mid_value=55,
        mid_color="F2C572", end_type="max", end_color="D55E00"))
    db.merge_cells("A83:H85")
    db["A83"] = ("Refresh: python src/build_workbook.py, or Data > Refresh All if queries.m is wired in. "
                 "Assumptions, checks and the data dictionary are on the README sheet.")
    db["A83"].alignment = Alignment(wrap_text=True, vertical="top")
    db["A83"].font = Font(name="Calibri", size=10, color=GREY_TEXT)

    # --- Right-hand panels (cols I:L): how-to-read, AQI legend, findings.
    # Kept clear of the A:H report grid so the print area is one landscape
    # A3 page. Legend colours are the standard EPA category colours, always
    # paired with the category word + numeric range (never colour-only) —
    # that labelling is also what makes the red/green categories safe for
    # colour-blind readers.
    for col, w_ in zip("IJKL", [24, 30, 13, 30]):
        db.column_dimensions[col].width = w_
    section_title(db, "I3:L3", "HOW TO READ THIS DASHBOARD")
    db.merge_cells("I4:L8")
    db["I4"] = ("• Pick a city (C3) and pollutant (C4): the time-series chart, correlations and day/night numbers follow.\n"
                "• Only observed hours are counted — forecast hours are excluded everywhere.\n"
                "• Red Latest US AQI = above that city's threshold (column H, default 150).\n"
                "• AQI is the US scale; PM2.5 / PM10 are in µg/m³.\n"
                "• Data status F4 = STALE: older than 3 hours — refresh before quoting.")
    db["I4"].alignment = Alignment(wrap_text=True, vertical="top")
    db["I4"].font = Font(name="Calibri", size=10, color=NAVY)
    for r in range(5, 9):
        db.row_dimensions[r].height = 30 if db.row_dimensions[r].height is None else db.row_dimensions[r].height

    section_title(db, "I11:L11", "US AQI LEGEND — what the categories mean")
    for col, h in (("I", "Category"), ("K", "US AQI"), ("L", "Health meaning")):
        c = db[f"{col}12"]; c.value = h
        c.font = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    db.merge_cells("I12:J12")
    db["I12"].alignment = Alignment(horizontal="center", vertical="center")
    epa = [
        ("00E400", "Good", "0–50", "Satisfactory; little or no risk"),
        ("FFFF00", "Moderate", "51–100", "Acceptable; sensitive groups watch"),
        ("FF7E00", "Unhealthy for sensitive groups", "101–150", "Sensitive groups may be affected"),
        ("FF0000", "Unhealthy", "151–200", "Everyone may begin to feel effects"),
        ("8F3F97", "Very unhealthy", "201–300", "Health alert for everyone"),
        ("7E0023", "Hazardous", "301+", "Emergency conditions"),
    ]
    for k, (hexcol, cat, rng, meaning) in enumerate(epa):
        r = 13 + k
        db.merge_cells(f"I{r}:J{r}")
        c = db[f"I{r}"]; c.value = cat
        c.fill = PatternFill("solid", fgColor=hexcol)
        c.font = Font(name="Calibri", bold=True, size=10, color="000000" if hexcol in ("FFFF00", "00E400") else "FFFFFF")
        c.alignment = Alignment(horizontal="left", vertical="center")
        db[f"I{r}"].border = BORDER
        v = db[f"K{r}"]; v.value = rng; v.alignment = Alignment(horizontal="center"); v.border = BORDER
        m = db[f"L{r}"]; m.value = meaning; m.font = Font(name="Calibri", size=10, color=GREY_TEXT); m.border = BORDER
    db.merge_cells("I19:L20")
    db["I19"] = "Standard EPA category colours, always shown with the word + range. Read the number first, the colour second."
    db["I19"].alignment = Alignment(wrap_text=True, vertical="top")
    db["I19"].font = Font(name="Calibri", size=10, color=GREY_TEXT, italic=True)

    section_title(db, "I22:L22", "KEY FINDINGS (this build, one week of modelled data)")
    findings = [
        (f"1) Worst air: {worst} averages {st[worst]['avg']:.0f} µg/m³ PM2.5 and spent "
         f"{st[worst]['pct']:.0%} of observed hours above US AQI 150; cleanest is {clean} "
         f"({st[clean]['avg']:.0f}). So what: put monitoring and advisory effort in {worst} first."),
        (f"2) Peak hour: pooled peak is {peak_hour:02d}:00 IST, but per-city peaks differ "
         f"({worst} {st[worst]['worst_hour']:02d}:00, {clean} {st[clean]['worst_hour']:02d}:00). "
         "So what: time advisories per city, not one national hour."),
        (f"3) Weather ({DEFAULT_CITY}): PM2.5 vs wind r={calc['corr']['wind']:.2f}, vs humidity "
         f"r={calc['corr']['rh']:.2f}, vs temperature r={calc['corr']['temp']:.2f}. So what: low wind + "
         "high humidity is the stagnation combination to watch — association, not causation."),
    ]
    for k, txt in enumerate(findings):
        r0 = 23 + 3 * k
        db.merge_cells(f"I{r0}:L{r0 + 2}")
        c = db[f"I{r0}"]; c.value = txt
        if live and k == 2:
            # Weather line follows the selector (city name + live r values);
            # headlines 1-2 remain static build findings by design.
            rc = cl(corr_col + 1)
            c.value = ('="3) Weather ("&Dashboard!$C$3&"): PM2.5 vs wind r="&TEXT(Analysis!$' + rc + '$3,"0.00")'
                       '&", vs humidity r="&TEXT(Analysis!$' + rc + '$4,"0.00")'
                       '&", vs temperature r="&TEXT(Analysis!$' + rc + '$5,"0.00")'
                       '&". So what: low wind + high humidity is the stagnation combination to watch — association, not causation."')
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.font = Font(name="Calibri", size=11, color=NAVY)
        c.fill = PatternFill("solid", fgColor=LIGHT)
        for rr in range(r0, r0 + 3):
            db.row_dimensions[rr].height = 24

    db.freeze_panes = "A3"
    db.sheet_properties.pageSetUpPr.fitToPage = True
    db.page_setup.orientation = "landscape"
    db.page_setup.paperSize = db.PAPERSIZE_A3
    db.page_setup.fitToWidth = 1
    db.page_setup.fitToHeight = 1
    db.print_area = "A1:L85"
    db.page_margins = PageMargins(left=0.25, right=0.25, top=0.4, bottom=0.4, header=0.2, footer=0.2)
    db.oddHeader.center.text = "India City Air Quality Monitor — modelled CAMS data, US AQI"
    db.oddHeader.center.size = 10
    db.oddFooter.center.text = "Page &P of &N"
    db.oddFooter.right.text = "Source: CAMS via Open-Meteo (CC-BY 4.0, non-commercial free API)"
    db.oddFooter.right.size = 8
    db.print_title_rows = "1:2"
    # Protect the dashboard (no password; Review > Unprotect Sheet) with
    # only the two selectors unlocked.
    db.protection.sheet = True
    db["C3"].protection = Protection(locked=False)
    db["C4"].protection = Protection(locked=False)
    db["F3"].protection = Protection(locked=False)  # RefreshStamp write target

    # ---------- RefreshLog (from refresh_log.csv; one row per builder run)
    log = wb["RefreshLog"]
    log.sheet_view.showGridLines = False
    log.sheet_properties.tabColor = TEAL
    log["A1"] = "Refresh log — one row per builder run (python src/build_workbook.py). Gaps show missed refreshes."
    log["A1"].font = Font(name="Calibri", bold=True, color=NAVY, size=12)
    log.merge_cells("A1:E1")
    for j, h in enumerate(["Refresh time (IST)", "Rows", "Observed", "Forecast", "Source"], start=1):
        log.cell(row=2, column=j, value=h)
    style_header_row(log, 2, 5, fill=TEAL)
    entries = read_refresh_log()
    for k, e in enumerate(entries):
        r = 3 + k
        try:
            t = datetime.fromisoformat(e[0])
        except (ValueError, IndexError):
            t = e[0] if e else ""
        c = log.cell(row=r, column=1, value=t)
        if isinstance(t, datetime):
            c.number_format = "yyyy-mm-dd hh:mm:ss"
        for j in (2, 3, 4):
            try:
                log.cell(row=r, column=j, value=int(e[j - 1])).number_format = "0"
            except (ValueError, IndexError):
                pass
        log.cell(row=r, column=5, value="build_workbook.py")
    if entries:
        add_table(log, "tblRefreshLog", f"A2:E{2 + len(entries)}")
    for col, w_ in zip("ABCDE", [22, 10, 12, 12, 22]):
        log.column_dimensions[col].width = w_
    log.freeze_panes = "A3"
    log.sheet_properties.pageSetUpPr.fitToPage = True
    log.page_setup.fitToWidth = 1
    log.page_setup.orientation = "portrait"

    wb.active = wb["Dashboard"]
    wb.calculation.fullCalcOnLoad = True
    wb.properties.creator = "Open-Meteo / CAMS data — see README sheet for attribution"
    wb.properties.title = "India City Air Quality Monitor"
    wb.properties.description = f"Modelled CAMS air quality (US AQI) for {n_cities} Indian cities, last 7 days. Refresh via Power Query (queries.m) or python src/build_workbook.py."
    wb.save(out_path)
    if live:
        postprocess_formulas(out_path)
    return out_path


def write_snapshot(rows, now):
    snap_dir = ROOT / "snapshots"
    snap_dir.mkdir(exist_ok=True)
    path = snap_dir / f"aq_{now:%Y%m%d}.csv"
    headers = ["City", "time", "Date", "Hour", "DayPart", "Weekday", "IsObserved",
               "pm2_5", "pm10", "us_aqi", "temp", "rh", "wind"]
    with path.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(headers)
        for r in rows:
            w.writerow([r[h] if h not in ("time", "Date") else (r[h].strftime("%Y-%m-%d %H:%M") if h == "time" else r[h].isoformat()) for h in headers])
    return path


def write_media(rows, calc):
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
    except ImportError:
        return []
    media = ROOT / "media"
    media.mkdir(exist_ok=True)
    out = []
    obs = [r for r in rows if r["IsObserved"] == 1]
    # 1 ranking
    fig, ax = plt.subplots(figsize=(8, 4.2))
    cities = calc["ranking"][::-1]
    vals = [calc["stats"][c]["avg"] for c in cities]
    bars = ax.barh(cities, vals, color="#177E89", edgecolor="#0F3B4D")
    for b, c in zip(bars, cities):
        ax.text(b.get_width() + max(vals) * 0.01, b.get_y() + b.get_height() / 2,
                f"{calc['stats'][c]['avg']:.0f} µg/m³ · {calc['stats'][c]['above']} h >150",
                va="center", fontsize=9)
    ax.set_xlabel("Average PM2.5 (µg/m³, observed hours, last 7 days)")
    ax.set_title("City ranking by average PM2.5 — modelled CAMS data")
    ax.set_xlim(0, max(vals) * 1.28)
    fig.tight_layout()
    p = media / "city-ranking.png"; fig.savefig(p, dpi=160); plt.close(fig); out.append(p)
    # 2 hourly profile
    fig, ax = plt.subplots(figsize=(8, 4.2))
    for city, *_ in CITIES:
        ax.plot(range(24), [calc["hour_grid"][city][h] for h in range(24)], marker="o", ms=3, label=city)
    ax.set_xticks(range(0, 24, 2))
    ax.set_xlabel("Hour of day (IST)")
    ax.set_ylabel("Avg PM2.5 (µg/m³)")
    ax.set_title("When does pollution peak? Average PM2.5 by hour (observed)")
    ax.legend(ncol=5, fontsize=9, frameon=False)
    ax.grid(alpha=0.25)
    fig.tight_layout()
    p = media / "hourly-profile.png"; fig.savefig(p, dpi=160); plt.close(fig); out.append(p)
    # 3 Delhi time series
    fig, ax = plt.subplots(figsize=(8, 4.2))
    sel = calc["sel_obs"]
    ax.plot([r["time"] for r in sel], [r["pm2_5"] for r in sel], color="#0F3B4D", lw=1.4)
    ax.fill_between([r["time"] for r in sel], [r["pm2_5"] for r in sel], color="#177E89", alpha=0.18)
    ax.set_ylabel("PM2.5 (µg/m³)")
    ax.set_title(f"{DEFAULT_CITY} PM2.5 over time — observed hours (modelled CAMS)")
    ax.grid(alpha=0.25)
    fig.autofmt_xdate(rotation=30)
    fig.tight_layout()
    p = media / "timeseries-delhi.png"; fig.savefig(p, dpi=160); plt.close(fig); out.append(p)
    # 4 selector GIF: cycle the Dashboard C3 city selector through every
    # configured city so the README shows the dependent chart changing.
    try:
        from matplotlib.animation import FuncAnimation, PillowWriter
        series = {}
        tmin = min(r["time"] for r in obs); tmax = max(r["time"] for r in obs)
        ymax = max(r["pm2_5"] for r in obs if r["pm2_5"] is not None) * 1.1
        for city, *_ in CITIES:
            cr = sorted((r for r in obs if r["City"] == city), key=lambda r: r["time"])
            series[city] = ([r["time"] for r in cr], [r["pm2_5"] for r in cr])
        fig, ax = plt.subplots(figsize=(8, 4.2))
        def _frame(i):
            city = CITIES[i][0]
            xs, ys = series[city]
            ax.clear()
            ax.plot(xs, ys, color="#0F3B4D", lw=1.4)
            ax.fill_between(xs, ys, color="#177E89", alpha=0.18)
            ax.set_xlim(tmin, tmax); ax.set_ylim(0, ymax)
            ax.set_ylabel("PM2.5 (µg/m³)")
            ax.set_title(f"Dashboard selector C3 = {city} — observed PM2.5 (modelled CAMS)")
            ax.grid(alpha=0.25)
            fig.autofmt_xdate(rotation=30)
        ani = FuncAnimation(fig, _frame, frames=len(CITIES))
        p = media / "dashboard-selector.gif"
        ani.save(p, writer=PillowWriter(fps=1), dpi=110)
        plt.close(fig); out.append(p)
    except Exception as exc:  # GIF is decorative; PNGs above are the record
        print(f"warning: selector GIF skipped ({exc})")
    return out


def read_refresh_log():
    """Refresh log rows (oldest first) from refresh_log.csv, if present."""
    path = ROOT / "refresh_log.csv"
    if not path.exists():
        return []
    with path.open(encoding="utf-8", newline="") as f:
        return [r for r in csv.reader(f)
                if r and r[0] != "Refresh time (IST)"]


def append_refresh_log(rows, now):
    """Append one row per builder run so gaps in the log are visible."""
    path = ROOT / "refresh_log.csv"
    new = not path.exists()
    with path.open("a", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["Refresh time (IST)", "Rows", "Observed", "Forecast"])
        w.writerow([now.strftime("%Y-%m-%d %H:%M:%S"), len(rows),
                    sum(r["IsObserved"] for r in rows),
                    sum(1 - r["IsObserved"] for r in rows)])
    return path


def main():
    offline = os.environ.get("AQ_FROM_CSV")
    if offline:
        now = now_ist_naive()
        rows = load_rows_from_csv(offline, now)
        calc = compute(rows)
        build(rows, now, calc, values_only=False, out_path=ROOT / "AirQuality.xlsx")
        build(rows, now, calc, values_only=True, out_path=ROOT / "AirQuality_values.xlsx")
        print("offline build from", offline, "now=", now, "rows=", len(rows))
        return
    try:
        rows, now = fetch_rows()
    except requests.RequestException as exc:
        # Offline / API down: fail loudly and touch nothing. The existing
        # workbooks keep their last-good numbers, and the Excel stale flag
        # (RefreshStamp age > 3 h) then shows STALE instead of silently
        # presenting old data as current.
        raise SystemExit(
            f"API fetch failed ({exc.__class__.__name__}: {exc}). "
            "Existing workbooks left untouched — check them for the STALE flag "
            "before quoting any number.") from exc
    calc = compute(rows)
    log_path = append_refresh_log(rows, now)
    snap = write_snapshot(rows, now)
    live_path = build(rows, now, calc, values_only=False, out_path=ROOT / "AirQuality.xlsx")
    vals_path = build(rows, now, calc, values_only=True, out_path=ROOT / "AirQuality_values.xlsx")
    media = write_media(rows, calc)
    st = calc["stats"]
    print(f"now_ist={now} rows={len(rows)} observed={sum(r['IsObserved'] for r in rows)} forecast={sum(1 - r['IsObserved'] for r in rows)}")
    for city, *_ in CITIES:
        s = st[city]
        print(f"{city:10s} avgPM25={s['avg']:.1f} latest={s['latest_pm']:.1f} latestAQI={s['latest_aqi']:.0f} "
              f"above150={s['above']} ({s['pct']:.1%}) worstHour={s['worst_hour']:02d}:00 cat={aqi_category(s['latest_aqi'])}")
    print("corr Delhi:", {k: (round(v, 3) if v is not None else None) for k, v in calc["corr"].items()},
          "lag:", {k: (round(v, 3) if v is not None else None) for k, v in calc["lag_corr"].items()})
    print("peak hour (all-city avg):", max(calc["all_city_hour"], key=calc["all_city_hour"].get))
    print(f"snapshot={snap}\nrefresh_log={log_path}\nlive={live_path}\nvalues={vals_path}\nmedia={[str(m) for m in media]}")


if __name__ == "__main__":
    main()
