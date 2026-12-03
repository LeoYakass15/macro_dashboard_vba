# Global Macro Monitor: an Excel/VBA dashboard for discretionary macro funds

**One click, four economies, one page each.** The workbook downloads 45 free series (FRED, ECB, BIS) and turns them into the screen a discretionary global macro PM reads before the open. It shows where rates, inflation and growth stand in the **US, the euro area, Japan and China**, what the market already prices, where the stress is building, which FX trade pays for its risk, and how your open trades are doing.

Every number on the dashboards is an **Excel formula**. You can click any cell and see how it is built. The only VBA is the *Refresh data* button ([`vba/modData.bas`](vba/modData.bas)).

![US dashboard](screenshots/US-1.png)

---

## Why a discretionary macro fund needs this

A discretionary macro PM does not run a model that trades for them. They build a **view**, for example "the Fed is too hawkish for an economy that is slowing", then pick the **cheapest instrument** to express it: a 2Y swap, a curve trade, a currency pair. Every morning that process asks the same five questions:

| The PM's question | Where it is answered |
|---|---|
| **Where are we in the cycle?** Is growth slowing, is inflation turning? | Regime line (growth x inflation), inflation and jobs table with 1M / 3M / 6M / 1Y changes |
| **What does the market already price?** | Number of 25 bp hikes or cuts priced by the 2Y, real policy rate, curve slope |
| **Is this level extreme?** A view pays when the market is wrong *and* at an extreme | 10-year percentile and **1-year z-score** on every indicator |
| **Is it a risk-on or risk-off day?** | Risk monitor: VIX, credit spreads, ECB stress index, FX volatility, with a RISK-ON / RISK-OFF regime |
| **Which trade has the best risk / reward?** | FX carry-to-vol of each currency against the other three, rolling correlations (what drives each pair right now), trade monitor |

Bloomberg has all of this, but spread over twenty screens (WIRP, ECFC, GC, FXFC, CORR...). The point of this tool is to put **the cross-country picture on one page**, in a format that is fully transparent and free to run.

## What is inside

| Sheet | Content |
|---|---|
| **Summary** | Country comparison (policy rates, yields, inflation, real rates, unemployment, risk regime, ratings), **4x4 FX matrix** (USD, EUR, JPY, CNY) with 1M and 1Y moves, carry ranking of the 6 pairs, all open trades |
| **US, Euro area, Japan, China** | One dashboard per economy, same layout (below) |
| Charts | Chart data, formulas only |
| Daily / Monthly | Raw data written by the macro + calculated columns (FX crosses, spreads, log returns, realised vol) |
| Series | The 45 series (source, code, last value) and the rating scale |

Each country sheet:

1. **Key messages**: six lines written by formulas: regime, inflation, central bank, risk, FX, trade idea.
2. **Central bank, rates & FX (daily)**: today, 1M, 3M, 6M and 1Y ago, changes, 10-year range, percentile, z-score.
3. **Inflation, jobs & activity (monthly)**: same columns on the last published figures (Bund / OAT / BTP spreads for the euro area, JGB curve for Japan).
4. **Risk monitor**: each indicator gets a status (Calm / Normal / Elevated / Stress) from its z-score, and the sheet gives a RISK-ON / NEUTRAL / RISK-OFF regime.
5. **FX carry & volatility**: the currency against the 3 others: carry, realised vol 1M and 3M, **carry-to-vol**, spot z-score, best side.
6. **What drives the currency**: rolling 3M and 1Y correlations of each pair with rate spreads, US yields and the VIX. When the 3M and 1Y numbers diverge, the market has changed what it trades.
7. **Policy stance**: real policy rate, distance to the 2% target, hikes or cuts priced, policy gap with the Fed.
8. **Sovereign ratings**: Moody's, S&P and Fitch (Germany, France and Italy for the euro area), converted into notches.
9. **Trade monitor**: pick an instrument, a direction, an entry date, a target and a stop. The sheet finds the entry level in the history, then computes the P&L, the distance to the stop and the status.
10. **Charts**: one chart per currency pair (2 years, daily) and macro charts over 10 years (inflation, rates, jobs, risk).

![Euro area charts](screenshots/Euro_area_charts.png)

## Snapshot: what the tool said on 28 October 2026

| | US | Euro area | Japan | China |
|---|---|---|---|---|
| Policy rate | 3.88% | 2.50% | 1.25% | 3.00% |
| Headline inflation | 3.7% | 3.8% | 1.9% | 0.8% |
| Real policy rate | +0.87% | 0.00% | -0.65% | +2.20% |
| Risk regime | RISK-OFF | RISK-OFF | NEUTRAL | NEUTRAL |

What a PM reads from it in two minutes:

- **US**: the 2Y is 80 bp above Fed funds, so the market prices about 3 hikes while core CPI is stable at 2.6%. High yield spreads have a 1-year z-score of +2.1 (stress). The sheet suggests a defensive trade: receive 2Y, long JPY.
- **Euro area**: core HICP is rising (2.3% to 2.5% in six months), the 2Y prices about 2 ECB hikes, and **OAT-Bund is at 101 bp, its highest in 10 years**, while BTP-Bund is only 80 bp. France now trades wider than Italy.
- **Japan**: the 10Y JGB is up 140 bp in one year to 3.05%, but the real policy rate is still negative and the Fed-BoJ gap is 263 bp, so the yen stays a funding currency.
- **China**: CPI at 0.8% with a 2.2% real policy rate, so policy is tight for a low-inflation economy. USD/CNY has the best carry-to-vol of all pairs (2.9) because the PBoC keeps its volatility below 1%.

## Method

- **Z-score 1Y** = (today − average of the last year) / standard deviation of the last year. Beyond ±2 = extreme.
- **Market pricing** = (2Y yield − policy rate) / 25 bp: a quick reading of the number of moves priced over 2 years.
- **Carry** of a long position = short rate of the base currency − short rate of the quote currency (SOFR, ESTR, BoJ rate, CNY 3M interbank). **Carry-to-vol** = carry / realised vol 3M. Above 0.5 the carry pays for the risk.
- **Realised vol** = standard deviation of daily log returns × √252.
- **Risk regime** = average z-score of the risk indicators: above 0.75 RISK-OFF, below −0.5 RISK-ON.
- All FX crosses come from the ECB reference rates (same time stamp), so the matrix is consistent.

## The VBA code

[`vba/modData.bas`](vba/modData.bas) is the only module (about 200 lines). It is also inside the workbook (Alt + F11).

| Procedure | What it does |
|---|---|
| `RefreshAll` | Button macro: refreshes the Daily and Monthly sheets |
| `RefreshSheet` | Downloads every series of a sheet, builds the date axis (weekdays or months) and writes each series on it (last known value for daily data) |
| `SeriesUrl` | Builds the web address for FRED, the ECB or the BIS |
| `DownloadSeries` | Sends the request with `WinHttp` (FRED refuses requests that look like a web browser) |
| `ParseCsv` | Reads the CSV: date and value columns, monthly dates set to the 1st of the month |

To add a series, add a row on the **Series** sheet (source, code, sheet, empty column). No code change needed.

## Data (free, no API key)

| Source | Series |
|---|---|
| FRED (St. Louis Fed) | US rates, TIPS, breakevens, CPI, PCE, jobs, Fed surveys, VIX, high yield spreads, Bund / OAT / BTP / JGB yields |
| ECB Data Portal | Deposit rate, ESTR, euro AAA curve, CISS stress index, euro unemployment, EUR/USD, EUR/JPY, EUR/CNY |
| BIS Data Portal | BoJ and PBoC policy rates, Japan and China CPI |

## How to use

1. Open `Macro_Dashboard.xlsm` and enable macros.
2. Click **Refresh data** (about a minute). Everything else updates by itself.
3. Write your own trades in the yellow cells of the trade monitor.