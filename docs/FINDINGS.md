# Findings and recommendations

[← Back to README](../README.md)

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

## Recommendations (and the trade-off in each)

| # | Recommendation | Evidence | Trade-off / next step |
|---|---|---|---|
| 1 | **Target Kolkata and Delhi first.** Monitoring, advisory and enforcement capacity should go to the two cities carrying 77% of above-threshold hours before the others. | Kolkata 100.0%, Delhi 70.3% of observed hours >150 | Mumbai (51.0%) is under-served if treated as "fine"; treat it as the next tier, not as clean. |
| 2 | **Time advisories per city, not centrally.** Delhi morning (08:00), Mumbai early afternoon (13:00), Kolkata late evening (22:00), Chennai late night (23:00), Bengaluru early morning (07:00). | Per-city worst hours above | Peak hours here come from 7 observed days; confirm across several weeks before hard-coding schedules. |
| 3 | **Test wind as an early-warning input before relying on it.** Wind is negatively related to PM2.5 in four of five cities, so low-wind forecasts are a candidate warning signal. | Delhi wind r −0.46 at 0 h and −0.52 at 12 h; Mumbai is the exception (+0.19) | One week is thin and the lag differences are small. Check it on several weeks of snapshot history, ideally across seasons, before operationalising. |
| 4 | **Treat humidity as a co-signal for stagnation episodes in Delhi and Kolkata.** High RH plus low wind is the combination to watch. | RH +0.64 (Delhi) and +0.75 (Kolkata); wind −0.46 and −0.44 | The sign flips in Mumbai and Chennai, and humid hours are also hazy for other reasons (fog, particle water uptake), so this flags risk without attributing it. |
| 5 | **Screen with this, decide with monitors.** Use the grid model to prioritise where and when, then confirm with CPCB station data before publishing health claims. | CAMS ~11 km modelled grid, not station readings | Station data costs money and time to obtain; the model is free and hourly but smooths local hotspots. |

Every recommendation above is a screening judgement from one 7-day window of modelled data, not an enforcement decision.
