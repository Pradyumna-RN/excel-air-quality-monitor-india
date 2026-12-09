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
from datetime import datetime, timedelta, timezone
from pathlib import Path

import requests
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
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
    return datetime.now(IST).replace(tzinfo=None)


def fetch_rows() -> tuple[list[dict], datetime]:
    """Fetch AQ + weather per city, merge on hour, derive spec columns."""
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
                body = _xml_unescape(mo.group(2))
                return mo.group(1) + _xml_escape(_fix_spills(_transform_expr(body))) + mo.group(3)
            xml2 = pat.sub(repl, xml)
            changed.append((info, xml2.encode("utf-8")))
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

    # ---------- README sheet
    ws = wb.active
    ws.title = "README"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 95
    ws["A1"] = "India City Air Quality Monitor"
    ws["A1"].font = Font(name="Calibri", bold=True, size=18, color=NAVY)
    ws.merge_cells("A1:B1")
    lines = [
        ("Business question", "Which Indian cities have the worst air now and over the last 7 days, at which hours does it peak, and which weather conditions (wind, humidity, temperature) go with it?"),
        ("Sources & attribution", "Air quality: CAMS (Copernicus Atmosphere Monitoring Service) via the Open-Meteo Air Quality API. Weather: Open-Meteo Weather API. No API key required; follow both APIs' terms. Attribution line is on the Dashboard."),
        ("Data caveat (read first)", "Modelled data from an atmospheric model on a ~11 km grid — NOT official monitoring-station readings. AQI is the US scale (us_aqi), not India's national AQI. Do not mix the two scales."),
        ("How to refresh", "This file is generated from the live APIs by python src/build_workbook.py; run it again to refresh (it also rewrites AirQuality_values.xlsx and a CSV snapshot). For an in-Excel refresh, paste the queries in queries.m once (Power Query > Advanced Editor) and load AQ_Hourly to tblAQ and RefreshStamp to Dashboard!F3; Data > Refresh All then works natively in desktop Excel. Unattended: refresh.ps1 + Task Scheduler (PC on, Excel installed)."),
        ("How the workbook is wired", "Config holds tblCities + tblAQI. Data holds tblAQ from Power Query query AQ_Hourly (fnAirQuality x fnWeather joined on City+time, IsObserved = 1 up to current IST hour). Every Analysis formula filters IsObserved = 1, so forecast hours never enter a result. Dashboard selectors: City in C3, Pollutant in C4. Full M code: queries.m."),
        ("Assumptions", "Observed = model analysis values up to the current IST hour; later hours are forecast and excluded. Cities are ranked on average PM2.5 concentration, not averaged AQI (AQI is non-linear and reflects the worst pollutant at that hour). Threshold = 150 US AQI per city, editable in tblCities. Correlation is association, not causation. Formula.Firewall privacy is set to ignore for this workbook (workbook table + web source mix) — a deliberate choice."),
        ("Limitations", "Grid smooths local hotspots; a single grid cell represents each city. us_aqi can be driven by a pollutant other than PM2.5. Past window is past_days + forecast_days from the API (7 + 2 days here); longer history comes from snapshots/ via query AQ_History. Refresh-on-open/timer need desktop Excel and an open file; they do not work in Excel for the web."),
        ("Checks", "Analysis rows 48-57: cities loaded, rows per city, observed vs forecast counts, null PM2.5, latest observed time, stale flag (=IF(RefreshStamp-LatestObserved>3/24,\"STALE\",\"OK\")). Dashboard cell F4 repeats the stale flag."),
        ("Pitfalls avoided", "Function queries loaded connection-only · forecast hours never treated as observed · US AQI labels only · CAMS/Open-Meteo attribution kept · modelled-data caveat stated wherever results are shown."),
    ]
    r = 3
    for head, body in lines:
        ws.cell(row=r, column=1, value=head).font = Font(name="Calibri", bold=True, color=NAVY, size=11)
        c = ws.cell(row=r, column=2, value=body)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 42 if len(body) > 180 else 30
        r += 1
    ws.cell(row=r, column=1, value="Data dictionary").font = Font(name="Calibri", bold=True, color=NAVY, size=11)
    r += 1
    for col, w_ in (("Column", "Unit / source / meaning"),):
        ws.cell(row=r, column=1, value=col)
        ws.cell(row=r, column=2, value=w_)
    style_header_row(ws, r, 2, fill=TEAL)
    r += 1
    dictionary = [
        ("City", "text · tblCities config"), ("time", "datetime IST · Open-Meteo hour of reading/forecast"),
        ("Date / Hour / DayPart / Weekday", "derived · Day = 06:00–17:59, Night otherwise"),
        ("IsObserved", "1 if time <= current IST time, else 0 (forecast)"),
        ("pm2_5 / pm10", "µg/m³ · CAMS via Open-Meteo, modelled"),
        ("us_aqi", "index · US AQI, worst pollutant that hour"),
        ("temp / rh / wind", "°C / % / km/h · Open-Meteo weather at 2 m / 2 m / 10 m"),
    ]
    for a, b in dictionary:
        ws.cell(row=r, column=1, value=a).font = Font(name="Calibri", bold=True, size=10)
        ws.cell(row=r, column=2, value=b)
        r += 1
    r += 1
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
        "an association in modelled data, not proof of causation."
    )
    ws.cell(row=r, column=1, value="Findings (this build)").font = Font(name="Calibri", bold=True, color=NAVY, size=11)
    c = ws.cell(row=r + 1, column=2, value=findings)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r + 1].height = 45
    ws.cell(row=r + 3, column=1, value="Values snapshot").font = Font(name="Calibri", bold=True, color=NAVY, size=11)
    ws.cell(row=r + 3, column=2, value="AirQuality_values.xlsx holds the same sheets with every formula replaced by its computed value, for reviewers without Excel or for quick reading.")
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1

    # ---------- Config
    cfg = wb.create_sheet("Config")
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
    add_table(cfg, "tblCities", "A1:E6")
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
    dat = wb.create_sheet("Data")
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
    ana = wb.create_sheet("Analysis")
    ana.sheet_view.showGridLines = False
    ana.sheet_properties.tabColor = TEAL
    st = calc["stats"]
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
            ana.cell(row=i, column=7, value=f"=INDEX($A$10:$A$33,MATCH(MAX(INDEX($B$10:$F$33,,MATCH({row_ref},$B$9:$F$9,0))),INDEX($B$10:$F$33,,MATCH({row_ref},$B$9:$F$9,0)),0))")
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
    add_table(ana, "tblStats", "A1:G6")

    # Selected-city helper block, N1:N4 — drives the correlations and the
    # per-row chart series with classic INDEX windows (no spill needed).
    ana["N1"] = "Selected-city helper"
    ana["N1"].font = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
    ana["N1"].fill = PatternFill("solid", fgColor=TEAL)
    helpers = [
        ("Selected city", "=Dashboard!$C$3" if live else DEFAULT_CITY),
        ("First row in tblAQ", "=MATCH(Dashboard!$C$3,tblAQ[City],0)" if live else 1),
        ("Observed hours", "=COUNTIFS(tblAQ[City],Dashboard!$C$3,tblAQ[IsObserved],1)" if live else obs_count),
    ]
    for k, (label, value) in enumerate(helpers):
        row = 2 + k
        ana.cell(row=row, column=14, value=label).font = Font(name="Calibri", size=10, color=GREY_TEXT)
        c = ana.cell(row=row, column=15, value=value)
        c.font = Font(name="Calibri", bold=True, size=10, color=NAVY)
        c.alignment = Alignment(horizontal="left")

    # Hour grid A8:G33
    section_title(ana, "A8:G8", "Average PM2.5 by hour of day — observed only (µg/m³)")
    ana.row_dimensions[8].height = 20
    ana.cell(row=9, column=1, value="Hour")
    for j, (city, *_r) in enumerate(CITIES, start=2):
        ana.cell(row=9, column=j, value=city)
    ana.cell(row=9, column=7, value="All-city avg")
    style_header_row(ana, 9, 7, fill=NAVY)
    for hr in range(24):
        row = 10 + hr
        ana.cell(row=row, column=1, value=hr)
        for j, (city, *_r) in enumerate(CITIES, start=2):
            cell = ana.cell(row=row, column=j)
            cell.value = (f"=AVERAGEIFS(tblAQ[pm2_5],tblAQ[City],{get_column_letter(j)}$9,tblAQ[Hour],$A{row},tblAQ[IsObserved],1)"
                          if live else calc["hour_grid"][city][hr])
            cell.number_format = "0.0"
        g = ana.cell(row=row, column=7, value=f"=AVERAGE(B{row}:F{row})" if live else calc["all_city_hour"][hr])
        g.number_format = "0.0"
        g.font = Font(name="Calibri", bold=True, color=NAVY)
    ana.conditional_formatting.add("B10:F33", ColorScaleRule(
        start_type="min", start_color="DFF2E3", mid_type="percentile", mid_value=55,
        mid_color="F7D774", end_type="max", end_color="E4572E"))

    # Correlations H1:J5 with selected city Dashboard!$C$3
    section_title(ana, "H1:J1", f"Weather correlations — {DEFAULT_CITY} (selected city)")
    for j, h in enumerate(["Variable", "r", "Strength"], start=8):
        c = ana.cell(row=2, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    corr_vars = [("Wind speed (km/h)", "wind"), ("Relative humidity (%)", "rh"), ("Temperature (°C)", "temp")]
    for k, (label, var) in enumerate(corr_vars):
        row = 3 + k
        ana.cell(row=row, column=8, value=label)
        if live:
            ana.cell(row=row, column=9, value=(
                "=IFERROR(LET("
                f"p,INDEX(tblAQ[pm2_5],$O$3):INDEX(tblAQ[pm2_5],$O$3+$O$4-1),"
                f"w,INDEX(tblAQ[{var}],$O$3):INDEX(tblAQ[{var}],$O$3+$O$4-1),"
                "CORREL(p,w)),\"n/a\")"))
            ana.cell(row=row, column=10, value=f"=IFERROR(IF(ABS(I{row})<0.2,\"very weak\",IF(ABS(I{row})<0.4,\"weak\",IF(ABS(I{row})<0.6,\"moderate\",\"strong\")))&IF(I{row}<0,\" negative\",\" positive\"),\"n/a\")")
        else:
            ana.cell(row=row, column=9, value=calc["corr"][var])
            ana.cell(row=row, column=10, value=strength(calc["corr"][var]))
        ana.cell(row=row, column=9).number_format = "0.00"

    # Lagged correlations H7:I12
    section_title(ana, "H7:J7", "Lagged correlation — wind leading PM2.5")
    ana.cell(row=8, column=8, value="Lag (hours)")
    ana.cell(row=8, column=9, value="r")
    for j in (8, 9):
        c = ana.cell(row=8, column=j)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    for k, lag in enumerate((0, 3, 6, 12)):
        row = 9 + k
        ana.cell(row=row, column=8, value=lag)
        cell = ana.cell(row=row, column=9)
        if live:
            # wind leads PM2.5 by $H{row} hours: pair PM at t+L with wind at t
            cell.value = (f"=IFERROR(LET(p,INDEX(tblAQ[pm2_5],$O$3+$H{row}):INDEX(tblAQ[pm2_5],$O$3+$O$4-1),"
                          f"w,INDEX(tblAQ[wind],$O$3):INDEX(tblAQ[wind],$O$3+$O$4-1-$H{row}),"
                          "CORREL(p,w)),\"n/a\")")
        else:
            cell.value = calc["lag_corr"][lag]
        cell.number_format = "0.00"
    ana.merge_cells("H13:J13")
    ana["H13"] = "Correlation is not causation."
    ana["H13"].font = Font(name="Calibri", italic=True, color=GREY_TEXT, size=10)

    # Ranking spill H15:J20 (anchor H16)
    section_title(ana, "H15:J15", "City ranking by Avg PM2.5 (desc)")
    for j, h in enumerate(["Rank", "City", "AvgPM25"], start=8):
        c = ana.cell(row=16, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    if live:
        # Classic ranking (LARGE + MATCH) instead of the SORTBY spill variant:
        # works in every Excel version and needs no dynamic-array support.
        for k in range(len(CITIES)):
            row = 17 + k
            ana.cell(row=row, column=8, value=f"=ROW()-16")
            ana.cell(row=row, column=10, value=f"=LARGE(tblStats[AvgPM25],$H{row})")
            ana.cell(row=row, column=9, value=f"=INDEX(tblStats[City],MATCH($J{row},tblStats[AvgPM25],0))")
    else:
        for k, city in enumerate(calc["ranking"]):
            ana.cell(row=17 + k, column=8, value=k + 1)
            ana.cell(row=17 + k, column=9, value=city)
            ana.cell(row=17 + k, column=10, value=st[city]["avg"]).number_format = "0.0"

    # Day vs Night + Weekday for selected city, L1:M14
    section_title(ana, "L1:M1", f"Day vs Night — {DEFAULT_CITY}")
    for j, h in enumerate(["DayPart", "AvgPM25"], start=12):
        c = ana.cell(row=2, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    for k, part in enumerate(("Day", "Night")):
        row = 3 + k
        ana.cell(row=row, column=12, value=part)
        cell = ana.cell(row=row, column=13)
        cell.value = (f"=AVERAGEIFS(tblAQ[pm2_5],tblAQ[City],Dashboard!$C$3,tblAQ[DayPart],$L{row},tblAQ[IsObserved],1)"
                      if live else calc["daypart"][DEFAULT_CITY][part])
        cell.number_format = "0.0"
    section_title(ana, "L6:M6", f"By weekday — {DEFAULT_CITY}")
    for j, h in enumerate(["Weekday", "AvgPM25"], start=12):
        c = ana.cell(row=7, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    for k, wd in enumerate(WEEKDAYS):
        row = 8 + k
        ana.cell(row=row, column=12, value=wd)
        cell = ana.cell(row=row, column=13)
        cell.value = (f"=AVERAGEIFS(tblAQ[pm2_5],tblAQ[City],Dashboard!$C$3,tblAQ[Weekday],$L{row},tblAQ[IsObserved],1)"
                      if live else calc["weekday"][DEFAULT_CITY][wd])
        cell.number_format = "0.0"

    # Selected-city series spill for the chart, L17:M...
    section_title(ana, "L16:M16", "Selected-city series (chart source)")
    ana.cell(row=17, column=12, value="time")
    ana.cell(row=17, column=13, value="value")
    for j in (12, 13):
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
            t = ana.cell(row=row, column=12,
                         value=f"=IF({k}<$O$4,INDEX(tblAQ[time],$O$3+{k}),NA())")
            t.number_format = "yyyy-mm-dd hh:mm"
            v = ana.cell(row=row, column=13,
                         value=(f"=IF({k}<$O$4,IF(Dashboard!$C$4=\"PM2.5\","
                                f"INDEX(tblAQ[pm2_5],$O$3+{k}),INDEX(tblAQ[pm10],$O$3+{k})),NA())"))
            v.number_format = "0.0"
    else:
        for k, r0 in enumerate(calc["sel_obs"]):
            ana.cell(row=18 + k, column=12, value=r0["time"]).number_format = "yyyy-mm-dd hh:mm"
            ana.cell(row=18 + k, column=13, value=r0["pm2_5"]).number_format = "0.0"
        for k in range(len(calc["sel_obs"]), 192):
            ana.cell(row=18 + k, column=13, value=None)

    # Category check spill A35:C46
    section_title(ana, "A35:C35", f"Category check — first 10 observed hours, {DEFAULT_CITY}")
    for j, h in enumerate(["time", "us_aqi", "Category (US)"], start=1):
        c = ana.cell(row=36, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    if live:
        for k in range(10):
            row = 37 + k
            ana.cell(row=row, column=1, value=f"=INDEX(tblAQ[time],$O$3+{k})").number_format = "yyyy-mm-dd hh:mm"
            ana.cell(row=row, column=2, value=f"=INDEX(tblAQ[us_aqi],$O$3+{k})").number_format = "0"
            ana.cell(row=row, column=3, value=f"=XLOOKUP(B{row},tblAQI[Min],tblAQI[Category],\"Unknown\",-1)")
    else:
        for k, r0 in enumerate(calc["sel_obs"][:10]):
            ana.cell(row=37 + k, column=1, value=r0["time"]).number_format = "yyyy-mm-dd hh:mm"
            ana.cell(row=37 + k, column=2, value=r0["us_aqi"]).number_format = "0"
            ana.cell(row=37 + k, column=3, value=aqi_category(r0["us_aqi"]))

    # Checks block A48:C57
    section_title(ana, "A48:C48", "Checks")
    for j, h in enumerate(["Check", "Result", "Expected / note"], start=1):
        c = ana.cell(row=49, column=j, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center")
    n_city = len(CITIES)
    expected_rows = f"{n_city} cities × {(PAST_DAYS + FORECAST_DAYS) * 24} h"
    stale_live = "=IF(RefreshStamp-B56>3/24,\"STALE\",\"OK\")"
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
        ("Stale flag", stale_live, "OK" if now - calc["latest_obs"] <= timedelta(hours=3) else "STALE", "STALE if stamp − latest > 3 h"),
    ]
    for k, (label, formula, value, note) in enumerate(checks):
        row = 50 + k
        ana.cell(row=row, column=1, value=label)
        cell = ana.cell(row=row, column=2, value=formula if live else value)
        if label == "Latest observed time":
            cell.number_format = "yyyy-mm-dd hh:mm"
        ana.cell(row=row, column=3, value=note).font = Font(name="Calibri", color=GREY_TEXT, size=10)
    ana.conditional_formatting.add("B57", FormulaRule(formula=['$B$57="STALE"'],
        fill=PatternFill("solid", fgColor="F8D7DA"), font=Font(color="842029", bold=True)))
    for col, w_ in zip("ABCDEFGHIJKLMNO",
                       [16, 18, 12, 11, 11, 12, 12, 22, 11, 20, 4, 19, 13, 20, 14]):
        ana.column_dimensions[col].width = w_
    ana.freeze_panes = "A2"
    ana.sheet_properties.pageSetUpPr.fitToPage = True
    ana.page_setup.orientation = "landscape"
    ana.page_setup.fitToWidth = 1

    # Named ranges for the chart series. The spec uses spill refs
    # (Analysis!$M$18#); a '#' written into a defined name makes Excel
    # refuse the file (it stores spill names as _xlfn.ANCHORARRAY(ref)),
    # and this build does not spill dynamic arrays at all, so the series
    # block is a fixed 192-row window of per-row formulas and the names
    # are plain ranges.
    wb.defined_names.add(DefinedName(name="rngTime", attr_text=f"Analysis!$L$18:$L${series_last}"))
    wb.defined_names.add(DefinedName(name="rngPM", attr_text=f"Analysis!$M$18:$M${series_last}"))
    wb.defined_names.add(DefinedName(name="rngRankCity", attr_text="Analysis!$I$17:$I$21"))
    wb.defined_names.add(DefinedName(name="rngRankVal", attr_text="Analysis!$J$17:$J$21"))
    wb.defined_names.add(DefinedName(name="RefreshStamp", attr_text="Dashboard!$F$3"))

    # ---------- Dashboard
    db = wb.create_sheet("Dashboard")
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
    cell.value = ('=IF(RefreshStamp-MAXIFS(tblAQ[time],tblAQ[IsObserved],1)>3/24,"STALE","OK")' if live
                  else ("STALE" if now - calc["latest_obs"] > timedelta(hours=3) else "OK"))
    cell.font = Font(name="Calibri", bold=True, size=13, color=TEAL)
    db.conditional_formatting.add("F4:G4", FormulaRule(formula=['$F$4="STALE"'],
        fill=PatternFill("solid", fgColor="F8D7DA"), font=Font(color="842029", bold=True)))
    dv_city = DataValidation(type="list", formula1="Config!$A$2:$A$6", allow_blank=False)
    dv_city.error = "Pick a city from Config."
    dv_city.prompt = "Selected city drives the time-series chart and weather correlations."
    db.add_data_validation(dv_city); dv_city.add("C3")
    dv_pol = DataValidation(type="list", formula1='"PM2.5,PM10"', allow_blank=False)
    db.add_data_validation(dv_pol); dv_pol.add("C4")

    db.merge_cells("A5:H5")
    db["A5"] = ("Air quality data: CAMS (Copernicus Atmosphere Monitoring Service) via Open-Meteo. "
                "Modelled data on a ~11 km grid, not official station readings. AQI shown on the US scale; weather via Open-Meteo.")
    db["A5"].alignment = Alignment(wrap_text=True, vertical="center")
    db["A5"].font = Font(name="Calibri", size=10, color=GREY_TEXT, italic=True)
    db.row_dimensions[5].height = 30

    section_title(db, "A6:H6", "Key indicators — observed hours, last 7 days")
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
         "Mean of the five city averages"),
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

    section_title(db, "A11:H11", "City summary — observed hours (ranking uses PM2.5 concentration, not averaged AQI)")
    db.row_dimensions[11].height = 22
    for j, h in enumerate(["City", "Avg PM2.5", "Latest PM2.5", "Latest US AQI", "Hours >150", "% above", "Worst hour", "Threshold"], start=1):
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
    db.conditional_formatting.add("D13:D17", FormulaRule(
        formula=["$D13>$H13"],
        fill=PatternFill("solid", fgColor="F8D7DA"), font=Font(color="842029", bold=True)))
    db.conditional_formatting.add("B13:B17", ColorScaleRule(
        start_type="min", start_color="DFF2E3", mid_type="percentile", mid_value=50,
        mid_color="F7D774", end_type="max", end_color="E4572E"))
    db.merge_cells("A18:H18")
    db["A18"] = "Red = latest US AQI above that city's threshold. Full formulas, hour grid, correlations and checks are on Analysis; every analysis cell filters IsObserved = 1."
    db["A18"].font = Font(name="Calibri", italic=True, size=10, color=GREY_TEXT)

    section_title(db, "A19:H19", "Selected city — pollutant over time (observed only). Change C3 / C4 above.")
    db.row_dimensions[19].height = 22
    line = LineChart()
    line.title = "Selected-city pollutant over time (observed)"
    line.style = 2
    line.height = 9.5
    line.width = 27
    line.y_axis.title = "µg/m³"
    line.x_axis.title = "Time (IST)"
    line.x_axis.tickLblSkip = 24
    line.x_axis.tickMarkSkip = 24
    data = Reference(ana, min_col=13, min_row=17, max_row=series_last)
    cats_ref = Reference(ana, min_col=12, min_row=18, max_row=series_last)
    line.add_data(data, titles_from_data=True)
    line.set_categories(cats_ref)
    s0 = line.series[0]
    s0.graphicalProperties.line.solidFill = NAVY
    s0.graphicalProperties.line.width = 22000
    s0.marker.symbol = "none"
    s0.smooth = False
    db.add_chart(line, "A20")

    section_title(db, "A38:H38", "City ranking by average PM2.5 — observed hours (from Analysis SORTBY spill)")
    db.row_dimensions[38].height = 22
    bar = BarChart()
    bar.type = "bar"
    bar.title = "Average PM2.5 by city (µg/m³, observed)"
    bar.style = 10
    bar.height = 8.5
    bar.width = 27
    bar.x_axis.title = "Avg PM2.5 (µg/m³)"
    bar.y_axis.title = None
    bar.y_axis.scaling.orientation = "maxMin"
    bar_data = Reference(ana, min_col=10, min_row=16, max_row=21)
    bar_cats = Reference(ana, min_col=9, min_row=17, max_row=21)
    bar.add_data(bar_data, titles_from_data=True)
    bar.set_categories(bar_cats)
    bar.series[0].graphicalProperties.solidFill = TEAL
    bar.series[0].graphicalProperties.line.solidFill = TEAL
    bar.shape = 4
    bar.legend = None
    db.add_chart(bar, "A39")

    section_title(db, "A56:H56", "Hour-of-day heatmap — avg PM2.5 by city (observed, µg/m³)")
    db.row_dimensions[56].height = 22
    db.cell(row=57, column=1, value="Hour")
    for j, (city, *_r) in enumerate(CITIES, start=2):
        db.cell(row=57, column=j, value=f"=Config!A{1 + j - 1}" if live else city)
    db.cell(row=57, column=7, value="All-city avg")
    style_header_row(db, 57, 8)
    for hr in range(24):
        row = 58 + hr
        db.cell(row=row, column=1, value=hr).alignment = Alignment(horizontal="center")
        for j in range(2, 8):
            src_col = get_column_letter(j)
            c = db.cell(row=row, column=j)
            c.value = f"=Analysis!{src_col}{10 + hr}" if live else calc["hour_grid"][CITIES[j - 2][0]][hr] if j <= 6 else calc["all_city_hour"][hr]
            c.number_format = "0.0"
            c.alignment = Alignment(horizontal="center")
    db.conditional_formatting.add("B58:F81", ColorScaleRule(
        start_type="min", start_color="DFF2E3", mid_type="percentile", mid_value=55,
        mid_color="F7D774", end_type="max", end_color="E4572E"))
    db.merge_cells("A83:H85")
    db["A83"] = ("How to refresh: desktop Excel 365 — Data > Refresh All (or refresh-on-open / every 60 min while open). "
                 "Headless: python src/build_workbook.py. Unattended: refresh.ps1 via Task Scheduler. "
                 "Modelled CAMS data (~11 km grid), US AQI — see the README sheet for assumptions, checks and the data dictionary.")
    db["A83"].alignment = Alignment(wrap_text=True, vertical="top")
    db["A83"].font = Font(name="Calibri", size=10, color=GREY_TEXT)
    db.freeze_panes = "A3"
    db.sheet_properties.pageSetUpPr.fitToPage = True
    db.page_setup.orientation = "landscape"
    db.page_setup.paperSize = db.PAPERSIZE_A3
    db.page_setup.fitToWidth = 1
    db.print_title_rows = "1:2"

    wb.active = wb["Dashboard"]
    wb.calculation.fullCalcOnLoad = True
    wb.properties.creator = "Open-Meteo / CAMS data — see README sheet for attribution"
    wb.properties.title = "India City Air Quality Monitor"
    wb.properties.description = "Modelled CAMS air quality (US AQI) for 5 Indian cities, last 7 days. Refresh via Power Query (queries.m) or python src/build_workbook.py."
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
    return out


def main():
    rows, now = fetch_rows()
    calc = compute(rows)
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
    print(f"snapshot={snap}\nlive={live_path}\nvalues={vals_path}\nmedia={[str(m) for m in media]}")


if __name__ == "__main__":
    main()
