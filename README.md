# Weekly Stock Scanner

## 1. What it does

The scanner reads the Motilal Oswal index-fund holdings workbook (stock name and ISIN for each holding) and maps every ISIN to its NSE symbol using NSE's official equity list. It then downloads five years of weekly candles for each mapped stock from Yahoo Finance and checks two technical criteria on completed weekly candles. Stocks that gave a signal on one of the last two completed weeks are ranked into one Excel report, `Weekly Scanner.xlsx`, and every holding row is accounted for on its Coverage sheet.

## 2. The two criteria

Both are calculated on the weekly close.

**Criterion 1: Hilega Milega (HM) crossover**

- RSI(9) with Wilder smoothing. First average gain and loss = simple mean of the first 9 weekly changes, then `avg = (previous avg × 8 + current) / 9`. `RSI = 100 − 100 / (1 + avg gain / avg loss)`.
- Black line = EMA(3) of RSI(9), `alpha = 2 / (3 + 1)`, seeded with the simple mean of the first 3 RSI values.
- Red line = WMA(21) of RSI(9), weights 1 to 21, newest value weighted 21.
- Signal: previous candle Black ≤ Red and signal candle Black > Red.

**Criterion 2: Bollinger Band squeeze breakout**

- Middle band = SMA(20) of weekly close.
- Upper / Lower = Middle ± 2 × population standard deviation of the last 20 weekly closes.
- Bandwidth % = (Upper − Lower) / Middle × 100.
- Squeeze candle: bandwidth equals the lowest bandwidth of the last 26 weeks (itself included).
- Signal: the first weekly close above the Upper Band after a squeeze candle, with no close above the Upper Band in between. A close above the band uses up the squeeze.
- The report shows the squeeze date: the most recent 26-week bandwidth low before the breakout.

No other indicator is used.

## 3. Signal window and ranking

A stock qualifies only if at least one signal fell on one of the last 2 completed weekly candles. "Candles since" counts back from the latest completed candle: 0 = latest, 1 = one week ago. Older signals do not count. A stock is in the Both category only when both signals are inside the window.

Ranking:

1. Stocks with both signals, then stocks with one.
2. Inside each group, category age ascending: the age of the older of the stock's signals (a single-signal stock uses its one signal).
3. Ties: the more recent signal first.
4. Then breakout strength, % above the upper band on the latest candle, highest first.
5. Then ticker A to Z, so the order is fully repeatable.

So both-signals this week, then both-signals one week ago, then one signal this week, then one signal one week ago.

## 4. Universe and data source

- Universe: every row of the holdings workbook with a valid ISIN (the file supplied has 1,005). The header row is found by its `ISIN` cell; totals and notes are skipped.
- ISIN to symbol: exact match against NSE's `EQUITY_L.csv` (`https://nsearchives.nseindia.com/content/equities/EQUITY_L.csv`). No name matching and no guessing.
- Prices: Yahoo Finance weekly candles (`SYMBOL.NS`), split-adjusted close, 5 years ending at the latest completed week. Candles are labelled by their Monday (week-of date). Duplicate bars for the same ISO week are reduced to one. The still-forming week is dropped until its Friday session has closed (16:00 IST).
- Official close on the latest candle: for the most recent session Yahoo serves the last traded price, which can differ from NSE's official close by over 1%. The scanner downloads NSE's bhavcopy for the last trading day of the latest week and uses its official close for that candle, matched by ISIN. Older candles already carry official closes.
- Missing recent candles: data is downloaded in batches; any symbol missing one of its last 3 weekly candles is downloaded again on its own, in full. If the latest completed candle is still missing, the stock is a fetch failure and is not scored, so a missing candle cannot create a signal.

## 5. Short history and coverage

Stocks with fewer than 35 weekly bars are not scored. Every holding row ends in exactly one state: scanned, unmapped ISIN, fetch failure, or short history. The Coverage sheet shows the totals, a check that they add up to the universe, and each unscanned stock with its reason (and its bar count for short history). Nothing is dropped silently.

## 6. How to run

Python 3.10 or newer, with internet access to NSE and Yahoo Finance.

```
pip install -r requirements.txt
python3 weekly_scanner.py --universe <holdings.xlsx> --out "Weekly Scanner.xlsx"
```

To repeat a run for a past date, add `--as-of YYYY-MM-DD`.

Website (upload the holdings workbook, view the ranked table and charts, export the same Excel file):

```
python3 web/app.py
```

then open http://127.0.0.1:5000.

Checks (the indicator check compares against NautilusTrader's own RSI, EMA, WMA and Bollinger Bands; it is skipped if NautilusTrader is not installed):

```
pip install -U --pre nautilus_trader
python3 tests/test_scanner.py
```

## 7. Final run summary

Run on 13 Dec 2026 with the supplied holdings file:

| Item | Count |
| --- | --- |
| Universe rows | 1,005 |
| Mapped to NSE | 994 |
| Scanned | 986 |
| Unmapped ISIN | 11 |
| Fetch failure | 0 |
| Short history | 8 |
| Qualifying | 133 |
| Both signals | 11 |
| HM only | 99 |
| Bollinger only | 23 |
| Latest completed candle | week of 2026-12-07 |
| Top 2 | JUBLPHARMA, SBCL (both signals on the latest candle) |

## 8. AI disclosure

An AI assistant was used to build the code and the report.
