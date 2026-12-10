// queries.m — M code for every Power Query in AirQuality.xlsx
// Power Query definitions are hard to diff in a binary workbook, so the source
// of truth lives here. Paste each block into Advanced Editor in Excel desktop.
// Function queries (fnAirQuality, fnWeather) and qNow are loaded CONNECTION ONLY.
// AQ_Hourly loads to the Data sheet as table tblAQ.
// RefreshStamp loads to Dashboard!F3 (named range RefreshStamp).
// AQ_History is connection-only by default; load it only if you want the
// long-history view beyond the API window (see note at the bottom).
// Privacy: mixing a workbook table (tblCities) with web sources raises
// Formula.Firewall unless Data > Query Options > Privacy is set for this
// workbook to ignore levels — a deliberate choice, recorded in README.

// =====================================================================
// fnAirQuality — connection only. One city's hourly CAMS air quality.
// try/otherwise returns an empty typed table if one city fails (error or
// rate limit), so a single failure cannot break the whole refresh.
// =====================================================================
(lat as number, lon as number) as table =>
let
    Empty = #table(type table [time = datetime, pm2_5 = number, pm10 = number, us_aqi = number], {}),
    Result = try
        let
            Source = Json.Document(Web.Contents(
                "https://air-quality-api.open-meteo.com/v1/air-quality",
                [Query = [
                    latitude = Number.ToText(lat, "F4", "en-US"),
                    longitude = Number.ToText(lon, "F4", "en-US"),
                    hourly = "pm2_5,pm10,us_aqi",
                    past_days = "7",
                    forecast_days = "2",
                    timezone = "Asia/Kolkata"
                ]])),
            H = Source[hourly],
            T = Table.FromColumns({H[time], H[pm2_5], H[pm10], H[us_aqi]}, {"time", "pm2_5", "pm10", "us_aqi"}),
            Typed = Table.TransformColumnTypes(T, {{"time", type datetime}, {"pm2_5", type number}, {"pm10", type number}, {"us_aqi", type number}})
        in
            Typed
    otherwise Empty
in
    Result

// =====================================================================
// fnWeather — connection only. One city's hourly weather, same pattern.
// =====================================================================
(lat as number, lon as number) as table =>
let
    Empty = #table(type table [time = datetime, temp = number, rh = number, wind = number], {}),
    Result = try
        let
            Source = Json.Document(Web.Contents(
                "https://api.open-meteo.com/v1/forecast",
                [Query = [
                    latitude = Number.ToText(lat, "F4", "en-US"),
                    longitude = Number.ToText(lon, "F4", "en-US"),
                    hourly = "temperature_2m,relative_humidity_2m,wind_speed_10m",
                    past_days = "7",
                    forecast_days = "2",
                    timezone = "Asia/Kolkata"
                ]])),
            H = Source[hourly],
            T = Table.FromColumns({H[time], H[temperature_2m], H[relative_humidity_2m], H[wind_speed_10m]}, {"time", "temp", "rh", "wind"}),
            Typed = Table.TransformColumnTypes(T, {{"time", type datetime}, {"temp", type number}, {"rh", type number}, {"wind", type number}})
        in
            Typed
    otherwise Empty
in
    Result

// =====================================================================
// qNow — connection only. One explicit IST clock, so PC time zone no
// longer matters for the observed/forecast boundary.
// =====================================================================
let
    Source = DateTimeZone.RemoveZone(DateTimeZone.SwitchZone(DateTimeZone.UtcNow(), 5, 30))
in
    Source

// =====================================================================
// AQ_Hourly — loads to Data sheet as tblAQ.
// Joins air quality to weather on City + time (left outer), derives
// Hour/Date/DayPart/Weekday, flags IsObserved = 1 up to the current IST
// hour (0 = forecast, excluded from every analysis formula), and sorts
// by City, time (the lagged correlation depends on that order).
// =====================================================================
let
    Now = qNow,
    Cities = Table.TransformColumnTypes(
        Excel.CurrentWorkbook(){[Name = "tblCities"]}[Content],
        {{"City", type text}, {"Lat", type number}, {"Lon", type number}, {"Threshold", type number}}),

    AirCalled = Table.AddColumn(Cities, "Air", each fnAirQuality([Lat], [Lon])),
    AirX = Table.ExpandTableColumn(
        Table.SelectColumns(AirCalled, {"City", "Air"}),
        "Air", {"time", "pm2_5", "pm10", "us_aqi"}),

    WxCalled = Table.AddColumn(Cities, "Wx", each fnWeather([Lat], [Lon])),
    WxX = Table.ExpandTableColumn(
        Table.SelectColumns(WxCalled, {"City", "Wx"}),
        "Wx", {"time", "temp", "rh", "wind"}),
    WxKeyed = Table.RenameColumns(WxX, {{"City", "wCity"}, {"time", "wTime"}}),

    Joined = Table.Join(AirX, {"City", "time"}, WxKeyed, {"wCity", "wTime"}, JoinKind.LeftOuter),
    Cleaned = Table.RemoveColumns(Joined, {"wCity", "wTime"}),

    WithHour = Table.AddColumn(Cleaned, "Hour", each Time.Hour([time]), Int64.Type),
    WithDate = Table.AddColumn(WithHour, "Date", each Date.From([time]), type date),
    WithDayPart = Table.AddColumn(WithDate, "DayPart", each if [Hour] >= 6 and [Hour] < 18 then "Day" else "Night", type text),
    WithWeekday = Table.AddColumn(WithDayPart, "Weekday", each Date.DayOfWeekName([time], "en-US"), type text),
    WithObs = Table.AddColumn(WithWeekday, "IsObserved", each if [time] <= Now then 1 else 0, Int64.Type),

    Selected = Table.SelectColumns(WithObs,
        {"City", "time", "Date", "Hour", "DayPart", "Weekday", "IsObserved", "pm2_5", "pm10", "us_aqi", "temp", "rh", "wind"}),
    Sorted = Table.Sort(Selected, {{"City", Order.Ascending}, {"time", Order.Ascending}})
in
    Sorted

// =====================================================================
// RefreshStamp — loads to Dashboard!F3 (named range RefreshStamp).
// The stale check compares it with the latest observed hour in tblAQ.
// =====================================================================
let
    Source = #table(type table [LastRefreshed = datetime], {{qNow}})
in
    Source

// =====================================================================
// AQ_Hourly_Category (optional helper, Analysis category check)
// Category label for a US AQI value, looked up in tblAQI (Min, Category).
// Excel-side equivalent used on the Analysis sheet:
//   =XLOOKUP([@us_aqi], tblAQI[Min], tblAQI[Category], "Unknown", -1)
// =====================================================================

// =====================================================================
// AQ_History — reads snapshots/ CSV history, observed rows only.
// EDIT the folder path below to your snapshots folder before pasting.
// CAMS values can be revised, so the newest snapshot wins: rows are
// sorted newest-first by DateModified and deduped on City + time before
// the sort is dropped. Keeps more history than the API window returns.
// =====================================================================
let
    Source = Folder.Files("C:\Projects\AirQuality\snapshots"),
    CsvOnly = Table.SelectRows(Source, each Text.EndsWith([Name], ".csv")),
    SortedNewest = Table.Sort(CsvOnly, {{"DateModified", Order.Descending}}),
    WithContent = Table.AddColumn(SortedNewest, "Content",
        each Table.PromoteHeaders(
            Csv.Document([Content], [Delimiter = ",", Encoding = 65001, ExtraValues = ExtraValues.Ignore]),
            [PromoteAllScalars = true])),
    Combined = Table.Combine(WithContent[Content]),
    Typed = Table.TransformColumnTypes(Combined, {
        {"City", type text}, {"time", type datetime}, {"Date", type date},
        {"Hour", Int64.Type}, {"DayPart", type text}, {"Weekday", type text},
        {"IsObserved", Int64.Type}, {"pm2_5", type number}, {"pm10", type number},
        {"us_aqi", type number}, {"temp", type number}, {"rh", type number}, {"wind", type number}}),
    Observed = Table.SelectRows(Typed, each [IsObserved] = 1),
    // Buffer so Table.Distinct keeps the first (newest-file) row per City + time.
    Buffered = Table.Buffer(Observed),
    Deduped = Table.Distinct(Buffered, {"City", "time"}),
    SortedOut = Table.Sort(Deduped, {{"City", Order.Ascending}, {"time", Order.Ascending}})
in
    SortedOut
