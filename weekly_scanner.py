#!/usr/bin/env python3
"""Weekly Stock Scanner.

Reads an index-fund holdings workbook (name + ISIN), maps each ISIN to its NSE
symbol with NSE's official equity list, downloads 5 years of weekly candles from
Yahoo Finance, scans two criteria (Hilega Milega crossover and Bollinger squeeze
breakout) and writes one ranked Excel report.

    python3 weekly_scanner.py --universe holdings.xlsx --out "Weekly Scanner.xlsx"
"""
from __future__ import annotations

import argparse
import io
import re
import sys
import zipfile

import numpy as np
import pandas as pd
import requests
import yfinance as yf
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

NSE_EQUITY_LIST_URL = "https://nsearchives.nseindia.com/content/equities/EQUITY_L.csv"
NSE_BHAVCOPY_URL = ("https://nsearchives.nseindia.com/content/cm/"
                    "BhavCopy_NSE_CM_0_0_0_{day:%Y%m%d}_F_0000.csv.zip")
IST = "Asia/Kolkata"
HISTORY_YEARS = 5
MIN_BARS = 35
SIGNAL_WINDOW = 2          # last 2 completed candles: 0 = latest, 1 = one week ago
RSI_LEN, EMA_LEN, WMA_LEN = 9, 3, 21
BB_LEN, BB_K, SQUEEZE_LOOKBACK = 20, 2.0, 26
BATCH_SIZE = 200
ISIN_RE = re.compile(r"^IN[A-Z0-9]{9}[0-9]$")

UNMAPPED, FETCH_FAILED, SHORT_HISTORY, SCANNED = (
    "Unmapped ISIN", "Fetch failure", "Short history", "Scanned")


# --------------------------------------------------------------------------- universe
def parse_universe(path) -> pd.DataFrame:
    """Return one row per holding: row_no, name, isin, industry.

    Finds the header row that has an 'ISIN' cell, then keeps every row below it
    whose ISIN cell is a valid Indian ISIN. Totals, notes and blanks are skipped.
    """
    sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
    for raw in sheets.values():
        cells = raw.apply(lambda col: col.map(lambda v: str(v).strip().lower() if pd.notna(v) else ""))
        hits = np.argwhere(cells.to_numpy() == "isin")
        if not len(hits):
            continue
        hdr_row, isin_col = hits[0]
        header = cells.iloc[hdr_row].tolist()
        name_col = next((i for i, h in enumerate(header) if "name" in h), None)
        ind_col = next((i for i, h in enumerate(header) if "industry" in h), None)
        if name_col is None:
            raise SystemExit("Holdings file: found an ISIN column but no name column.")
        rows = []
        for _, r in raw.iloc[hdr_row + 1:].iterrows():
            isin = str(r.iloc[isin_col]).strip().upper() if pd.notna(r.iloc[isin_col]) else ""
            if ISIN_RE.match(isin):
                rows.append({
                    "row_no": len(rows) + 1,
                    "name": str(r.iloc[name_col]).strip(),
                    "isin": isin,
                    "industry": str(r.iloc[ind_col]).strip() if ind_col is not None and pd.notna(r.iloc[ind_col]) else "",
                })
        if rows:
            return pd.DataFrame(rows)
    raise SystemExit("Holdings file: no sheet has an 'ISIN' header with ISIN rows below it.")


# --------------------------------------------------------------------------- ISIN map
def load_nse_isin_map() -> dict[str, str]:
    """ISIN -> NSE symbol, from NSE's official equity list (EQUITY_L.csv)."""
    resp = requests.get(NSE_EQUITY_LIST_URL, headers={"User-Agent": "Mozilla/5.0"}, timeout=60)
    resp.raise_for_status()
    df = pd.read_csv(io.StringIO(resp.text), dtype=str)
    df.columns = df.columns.str.strip()
    return dict(zip(df["ISIN NUMBER"].str.strip(), df["SYMBOL"].str.strip()))


def map_isins(universe: pd.DataFrame, isin_map: dict[str, str]) -> pd.DataFrame:
    out = universe.copy()
    out["symbol"] = out["isin"].map(isin_map)   # exact ISIN match only; never guessed
    return out


# --------------------------------------------------------------------------- data
def last_completed_week(as_of: pd.Timestamp) -> pd.Timestamp:
    """Monday of the latest weekly candle whose Friday session has closed (16:00 IST)."""
    monday = as_of.normalize() - pd.Timedelta(days=as_of.weekday())
    closed = as_of >= monday + pd.Timedelta(days=4, hours=16)
    return (monday if closed else monday - pd.Timedelta(days=7)).tz_localize(None)


def _clean_weekly(df: pd.DataFrame, last_week: pd.Timestamp) -> pd.Series:
    """Weekly closes indexed by week-of Monday: ISO-week dedup, forming week dropped."""
    if df is None or df.empty or "Close" not in df:
        return pd.Series(dtype=float)
    close = df["Close"].dropna()
    idx = pd.DatetimeIndex(close.index)
    if idx.tz is not None:
        idx = idx.tz_convert(IST).tz_localize(None)
    idx = idx.normalize()
    close.index = idx - pd.to_timedelta(idx.weekday, unit="D")
    close = close[~close.index.duplicated(keep="last")]   # duplicate bar for same ISO week
    return close[close.index <= last_week].sort_index().astype(float)


def _download(tickers: list[str], start, end) -> pd.DataFrame:
    return yf.download(tickers, start=start, end=end, interval="1wk", auto_adjust=False,
                       group_by="ticker", threads=True, progress=False)


def fetch_weekly_history(symbols: list[str], last_week: pd.Timestamp, log=print):
    """Return ({symbol: weekly close Series}, {symbol: failure reason})."""
    start = last_week - pd.DateOffset(years=HISTORY_YEARS)
    start = start - pd.Timedelta(days=start.weekday())
    end = last_week + pd.Timedelta(days=7)
    must_have = [last_week - pd.Timedelta(weeks=k) for k in range(SIGNAL_WINDOW + 1)]
    series, failures = {}, {}

    for i in range(0, len(symbols), BATCH_SIZE):
        chunk = symbols[i:i + BATCH_SIZE]
        log(f"  batch {i // BATCH_SIZE + 1}: {len(chunk)} symbols")
        data = _download([s + ".NS" for s in chunk], start, end)
        have = set(data.columns.get_level_values(0)) if isinstance(data.columns, pd.MultiIndex) else set()
        for s in chunk:
            series[s] = _clean_weekly(data[s + ".NS"] if s + ".NS" in have else None, last_week)

    # A batch reply can drop a recent candle; refetch those symbols on their own, in full.
    refetch = [s for s in symbols if not all(w in series[s].index for w in must_have)]
    if refetch:
        log(f"  refetching {len(refetch)} symbols individually (recent candle missing in batch)")
    for s in refetch:
        got = pd.Series(dtype=float)
        for _ in range(2):
            got = _clean_weekly(_single(s, start, end), last_week)
            if last_week in got.index:
                break
        if got.empty:
            failures[s] = "no price data returned by Yahoo Finance"
        elif last_week not in got.index:
            failures[s] = f"latest completed candle (week of {last_week:%Y-%m-%d}) missing after individual refetch; last bar {got.index[-1]:%Y-%m-%d}"
        series[s] = got
    return {s: v for s, v in series.items() if s not in failures}, failures


def load_official_closes(last_week: pd.Timestamp, log=print):
    """NSE's official closing prices (ISIN -> close) for the last trading day of `last_week`.

    Yahoo serves the last traded price for the most recent session until it refreshes,
    and that can differ from NSE's official close by a percent or more. Returns
    (trade date, Series) or (None, None) if no bhavcopy for that week can be downloaded.
    """
    for back in range(4, -1, -1):                    # Friday back to Monday (holidays)
        day = last_week + pd.Timedelta(days=back)
        url = NSE_BHAVCOPY_URL.format(day=day)
        try:
            resp = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=60)
        except requests.RequestException as exc:
            log(f"  bhavcopy {day:%Y-%m-%d}: {exc}")
            continue
        if resp.status_code != 200 or not resp.content.startswith(b"PK"):
            continue
        with zipfile.ZipFile(io.BytesIO(resp.content)) as z:
            df = pd.read_csv(z.open(z.namelist()[0]), dtype={"ISIN": str})
        df = df[df.FinInstrmTp == "STK"].drop_duplicates("ISIN")
        return day, df.set_index("ISIN")["ClsPric"].astype(float)
    return None, None


def apply_official_closes(series: dict, isin_of: dict, last_week, closes) -> int:
    """Replace the latest candle's close with NSE's official close. Returns how many changed."""
    changed = 0
    for sym, s in series.items():
        isin = isin_of.get(sym)
        if s.empty or s.index[-1] != last_week or isin not in closes.index:
            continue
        if abs(s.iloc[-1] - closes[isin]) > 0.005:
            changed += 1
        s.iloc[-1] = closes[isin]
    return changed


def _single(symbol: str, start, end) -> pd.DataFrame:
    return yf.download(symbol + ".NS", start=start, end=end, interval="1wk", auto_adjust=False,
                       progress=False, multi_level_index=False)


# --------------------------------------------------------------------------- indicators
def rsi_wilder(close: np.ndarray, n: int = RSI_LEN) -> np.ndarray:
    """RSI with Wilder smoothing, seeded with the simple average of the first n changes."""
    out = np.full(len(close), np.nan)
    d = np.diff(close)
    if len(d) < n:
        return out
    gain, loss = np.clip(d, 0, None), np.clip(-d, 0, None)
    ag, al = gain[:n].mean(), loss[:n].mean()
    out[n] = 100.0 if al == 0 else 100 - 100 / (1 + ag / al)
    for i in range(n, len(d)):
        ag = (ag * (n - 1) + gain[i]) / n
        al = (al * (n - 1) + loss[i]) / n
        out[i + 1] = 100.0 if al == 0 else 100 - 100 / (1 + ag / al)
    return out


def ema(x: np.ndarray, n: int) -> np.ndarray:
    """EMA (alpha = 2/(n+1)) seeded with the simple average of the first n valid values."""
    out = np.full(len(x), np.nan)
    valid = np.flatnonzero(~np.isnan(x))
    if len(valid) < n:
        return out
    f = valid[0]
    out[f + n - 1] = x[f:f + n].mean()
    a = 2 / (n + 1)
    for i in range(f + n, len(x)):
        out[i] = a * x[i] + (1 - a) * out[i - 1]
    return out


def wma(x: np.ndarray, n: int) -> np.ndarray:
    """Linearly weighted moving average, weights 1..n (newest value gets n)."""
    w = np.arange(1, n + 1, dtype=float)
    return pd.Series(x).rolling(n).apply(lambda v: v @ w / w.sum(), raw=True).to_numpy()


def compute_indicators(close: pd.Series) -> pd.DataFrame:
    c = close.to_numpy(float)
    rsi = rsi_wilder(c)
    mid = close.rolling(BB_LEN).mean()
    sd = close.rolling(BB_LEN).std(ddof=0)            # population standard deviation
    df = pd.DataFrame({"close": c, "rsi": rsi, "black": ema(rsi, EMA_LEN), "red": wma(rsi, WMA_LEN),
                       "bb_mid": mid.to_numpy(), "bb_upper": (mid + BB_K * sd).to_numpy(),
                       "bb_lower": (mid - BB_K * sd).to_numpy()}, index=close.index)
    df["bandwidth"] = (df.bb_upper - df.bb_lower) / df.bb_mid * 100
    return df


# --------------------------------------------------------------------------- signals
def detect_signals(ind: pd.DataFrame) -> dict:
    """Latest HM crossover bar and latest Bollinger squeeze breakout (with its squeeze bar)."""
    black, red = ind.black.to_numpy(), ind.red.to_numpy()
    hm = [i for i in range(1, len(ind))
          if not np.isnan([black[i - 1], red[i - 1], black[i], red[i]]).any()
          and black[i - 1] <= red[i - 1] and black[i] > red[i]]

    bw = ind.bandwidth
    squeeze = (bw == bw.rolling(SQUEEZE_LOOKBACK).min()).to_numpy()   # 26-week bandwidth low
    above = (ind.close > ind.bb_upper).to_numpy()                      # NaN band -> False
    pending, bb = None, []
    for i in range(len(ind)):
        if above[i]:
            if pending is not None:
                bb.append((i, pending))   # first close above upper since that squeeze
            pending = None                # any close above the band uses up the squeeze
        elif squeeze[i]:
            pending = i                   # keep the most recent 26-week low
    return {"hm": hm[-1] if hm else None,
            "bb": bb[-1][0] if bb else None, "squeeze": bb[-1][1] if bb else None}


def scan_symbol(close: pd.Series) -> tuple[dict, pd.DataFrame]:
    ind = compute_indicators(close)
    sig = detect_signals(ind)
    last = len(ind) - 1
    hm_age = last - sig["hm"] if sig["hm"] is not None else None
    bb_age = last - sig["bb"] if sig["bb"] is not None else None
    hm_ok = hm_age is not None and hm_age < SIGNAL_WINDOW
    bb_ok = bb_age is not None and bb_age < SIGNAL_WINDOW
    L = ind.iloc[last]
    row = {
        "latest_week": ind.index[last], "price": L.close,
        "hm_ok": hm_ok, "bb_ok": bb_ok,
        "hm_week": ind.index[sig["hm"]] if hm_ok else None, "hm_age": hm_age if hm_ok else None,
        "bb_week": ind.index[sig["bb"]] if bb_ok else None, "bb_age": bb_age if bb_ok else None,
        "squeeze_week": ind.index[sig["squeeze"]] if bb_ok else None,
        "black": L.black, "red": L.red, "bb_upper": L.bb_upper, "bb_mid": L.bb_mid,
        "bb_lower": L.bb_lower, "bandwidth": L.bandwidth,
        "pct_above_upper": (L.close - L.bb_upper) / L.bb_upper * 100,
    }
    return row, ind


# --------------------------------------------------------------------------- ranking
def rank_results(rows: pd.DataFrame) -> pd.DataFrame:
    """Both-criteria stocks first, then single; inside each: category age (older signal),
    then the more recent signal, then % above upper band (higher first), then ticker."""
    q = rows[rows.hm_ok | rows.bb_ok].copy()
    if q.empty:
        return q.assign(rank=[], category=[])
    ages = q[["hm_age", "bb_age"]].astype(float)
    q["both"] = q.hm_ok & q.bb_ok
    q["cat_age"] = ages.max(axis=1)
    q["recent_age"] = ages.min(axis=1)
    q["category"] = np.where(q.both, "Both", np.where(q.hm_ok, "HM only", "Bollinger only"))
    q = q.sort_values(["both", "cat_age", "recent_age", "pct_above_upper", "symbol"],
                      ascending=[False, True, True, False, True])
    q["rank"] = range(1, len(q) + 1)
    return q.reset_index(drop=True)


def why(r) -> str:
    parts = []
    if r.hm_ok:
        parts.append(f"HM black over red {_ago(r.hm_age)}")
    if r.bb_ok:
        parts.append(f"close above upper band {_ago(r.bb_age)}, squeeze {r.squeeze_week:%Y-%m-%d}")
    return "; ".join(parts)


def _ago(age) -> str:
    return "this week" if age == 0 else "1 week ago"


# --------------------------------------------------------------------------- pipeline
def run_scan(universe_path, as_of: pd.Timestamp | None = None, log=print) -> dict:
    as_of = as_of or pd.Timestamp.now(tz=IST)
    last_week = last_completed_week(as_of)
    universe = parse_universe(universe_path)
    log(f"Universe rows: {len(universe)}")
    uni = map_isins(universe, load_nse_isin_map())
    mapped = uni[uni.symbol.notna()]
    log(f"Mapped to NSE: {len(mapped)}  |  latest completed week: {last_week:%Y-%m-%d}")

    symbols = list(dict.fromkeys(mapped.symbol))
    series, failures = fetch_weekly_history(symbols, last_week, log)
    bhav_day, closes = load_official_closes(last_week, log)
    if closes is None:
        official_note = (f"NSE bhavcopy for the week of {last_week:%Y-%m-%d} could not be downloaded; latest "
                         "closes are Yahoo's and may be last traded prices, not official closes.")
        log("WARNING: " + official_note)
    else:
        n = apply_official_closes(series, dict(zip(mapped["symbol"], mapped["isin"])), last_week, closes)
        official_note = (f"Latest candle close taken from NSE's official bhavcopy of {bhav_day:%Y-%m-%d}; "
                         f"{n} Yahoo closes differed and were replaced.")
        log(official_note)

    status, detail, rows, indicators = [], [], [], {}
    for r in uni.itertuples():
        if r.symbol is None or pd.isna(r.symbol):
            status.append(UNMAPPED); detail.append("ISIN not in NSE equity list")
        elif r.symbol in failures:
            status.append(FETCH_FAILED); detail.append(failures[r.symbol])
        elif len(series[r.symbol]) < MIN_BARS:
            status.append(SHORT_HISTORY); detail.append(f"{len(series[r.symbol])} weekly bars (< {MIN_BARS})")
        else:
            row, ind = scan_symbol(series[r.symbol])
            rows.append({"symbol": r.symbol, "name": r.name, "isin": r.isin, "industry": r.industry, **row})
            indicators[r.symbol] = ind
            status.append(SCANNED); detail.append(f"{len(ind)} weekly bars")
    uni["status"], uni["detail"] = status, detail
    assert len(uni) == len(universe), "every universe row must be accounted for"

    ranked = rank_results(pd.DataFrame(rows))
    counts = uni.status.value_counts()
    summary = {
        "universe": len(uni), "mapped": int(uni.symbol.notna().sum()),
        "scanned": int(counts.get(SCANNED, 0)), "unmapped": int(counts.get(UNMAPPED, 0)),
        "fetch_failed": int(counts.get(FETCH_FAILED, 0)), "short": int(counts.get(SHORT_HISTORY, 0)),
        "qualifying": len(ranked), "both": int(ranked.both.sum()) if len(ranked) else 0,
        "hm_only": int((ranked.category == "HM only").sum()) if len(ranked) else 0,
        "bb_only": int((ranked.category == "Bollinger only").sum()) if len(ranked) else 0,
        "latest_week": last_week, "as_of": as_of, "official_note": official_note,
    }
    log(f"Scanned {summary['scanned']} | unmapped {summary['unmapped']} | fetch failures "
        f"{summary['fetch_failed']} | short history {summary['short']}")
    log(f"Qualifying {summary['qualifying']}: both {summary['both']}, HM only {summary['hm_only']}, "
        f"Bollinger only {summary['bb_only']}")
    return {"ranked": ranked, "coverage": uni, "summary": summary, "indicators": indicators}


# --------------------------------------------------------------------------- Excel
INK, ORANGE = "1F2A44", "C2571A"
THIN = Side(style="thin", color="D9D4C7")
REPORT_COLUMNS = [  # header, field, kind, width
    ("Rank", "rank", "int", 6), ("Stock Name", "name", "text", 34), ("Ticker", "symbol", "text", 14),
    ("Latest Price (₹)", "price", "num", 12), ("Signal Category", "category", "text", 15),
    ("HM Signal (week of)", "hm_week", "date", 13), ("Candles Since HM", "hm_age", "int", 10),
    ("HM Black EMA3(RSI9)", "black", "num", 12), ("HM Red WMA(21)", "red", "num", 11),
    ("Bollinger Signal (week of)", "bb_week", "date", 13), ("Candles Since Bollinger", "bb_age", "int", 11),
    ("BB Upper", "bb_upper", "num", 11), ("BB Middle (SMA20)", "bb_mid", "num", 11),
    ("BB Lower", "bb_lower", "num", 11), ("Bandwidth %", "bandwidth", "num", 11),
    ("% Above Upper Band", "pct_above_upper", "num", 11),
    ("Squeeze Date (26w bandwidth low)", "squeeze_week", "date", 14),
    ("Latest Weekly Candle (week of)", "latest_week", "date", 13), ("Industry", "industry", "text", 30),
]


def _cell_value(v, kind):
    if v is None or (isinstance(v, float) and np.isnan(v)) or v is pd.NaT:
        return None
    if kind == "num":
        return round(float(v), 2)
    if kind == "int":
        return int(v)
    if kind == "date":
        return pd.Timestamp(v).to_pydatetime()
    return v


def _header(ws, row, labels, widths=None):
    for c, label in enumerate(labels, 1):
        cell = ws.cell(row=row, column=c, value=label)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=INK)
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = Border(bottom=THIN)
        if widths:
            ws.column_dimensions[get_column_letter(c)].width = widths[c - 1]


def write_excel(scan: dict, out) -> None:
    s, ranked, cov = scan["summary"], scan["ranked"], scan["coverage"]
    wb = Workbook()

    # Sheet 1: Weekly Scanner
    ws = wb.active
    ws.title = "Weekly Scanner"
    ws["A1"] = "Weekly Scanner: Hilega Milega crossover + Bollinger squeeze breakout"
    ws["A1"].font = Font(bold=True, size=15, color=INK)
    ws["A2"] = (f"{s['qualifying']} qualifying ({s['both']} both, {s['hm_only']} HM only, "
                f"{s['bb_only']} Bollinger only) of {s['scanned']} scanned, universe {s['universe']} rows. "
                f"Latest completed weekly candle: week of {s['latest_week']:%Y-%m-%d}.")
    ws["A2"].font = Font(italic=True, color="555555")
    hdr = 4
    _header(ws, hdr, [c[0] for c in REPORT_COLUMNS], [c[3] for c in REPORT_COLUMNS])
    ws.row_dimensions[hdr].height = 45
    shade = PatternFill("solid", fgColor="F4F1EA")
    both_fill = PatternFill("solid", fgColor="F8E1D2")
    for i, r in enumerate(ranked.itertuples(), start=hdr + 1):
        fill = both_fill if r.both else (shade if i % 2 == 0 else None)
        for c, (_, field, kind, _) in enumerate(REPORT_COLUMNS, 1):
            cell = ws.cell(row=i, column=c, value=_cell_value(getattr(r, field), kind))
            cell.number_format = {"num": "#,##0.00", "date": "yyyy-mm-dd", "int": "0"}.get(kind, "General")
            cell.border = Border(bottom=THIN)
            if fill:
                cell.fill = fill
            if r.both and field in ("rank", "name", "symbol", "category"):
                cell.font = Font(bold=True, color=ORANGE if field == "category" else INK)
    last_row = hdr + max(len(ranked), 1)
    ws.freeze_panes = ws.cell(row=hdr + 1, column=4)
    ws.auto_filter.ref = f"A{hdr}:{get_column_letter(len(REPORT_COLUMNS))}{last_row}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"{hdr}:{hdr}"
    ws.print_options.horizontalCentered = True

    # Sheet 2: Methodology
    wm = wb.create_sheet("Methodology")
    wm["A1"] = "Methodology"
    wm["A1"].font = Font(bold=True, size=15, color=INK)
    _header(wm, 3, ["Topic", "Detail"], [30, 120])
    for i, (topic, text) in enumerate(methodology_rows(s), start=4):
        wm.cell(row=i, column=1, value=topic).font = Font(bold=True, color=INK)
        wm.cell(row=i, column=2, value=text).alignment = Alignment(wrap_text=True, vertical="top")
        wm.cell(row=i, column=1).alignment = Alignment(vertical="top")
    wm.page_setup.orientation = "landscape"
    wm.page_setup.fitToWidth, wm.page_setup.fitToHeight = 1, 0
    wm.sheet_properties.pageSetUpPr.fitToPage = True

    # Sheet 3: Coverage
    wc = wb.create_sheet("Coverage")
    wc["A1"] = "Coverage: every universe row accounted for"
    wc["A1"].font = Font(bold=True, size=15, color=INK)
    totals = [("Universe rows (holdings with an ISIN)", s["universe"]), ("Mapped to an NSE symbol", s["mapped"]),
              ("Scanned", s["scanned"]), ("Not scanned: unmapped ISIN", s["unmapped"]),
              ("Not scanned: fetch failure", s["fetch_failed"]), ("Not scanned: short history (< 35 weekly bars)", s["short"]),
              ("Check: scanned + all not-scanned", s["scanned"] + s["unmapped"] + s["fetch_failed"] + s["short"])]
    for i, (k, v) in enumerate(totals, start=3):
        wc.cell(row=i, column=1, value=k).font = Font(bold=True, color=INK)
        wc.cell(row=i, column=2, value=v)
    hdr_c = 3 + len(totals) + 1
    cols = [("Row", "row_no", 6), ("Stock Name", "name", 40), ("ISIN", "isin", 15), ("Ticker", "symbol", 14),
            ("Status", "status", 16), ("Reason / Detail", "detail", 70), ("Industry", "industry", 30)]
    _header(wc, hdr_c, [c[0] for c in cols], [c[2] for c in cols])
    unscanned = cov[cov.status != SCANNED].sort_values(["status", "row_no"])
    for i, r in enumerate(unscanned.itertuples(), start=hdr_c + 1):
        for c, (_, field, _) in enumerate(cols, 1):
            v = getattr(r, field)
            wc.cell(row=i, column=c, value=None if pd.isna(v) else v).border = Border(bottom=THIN)
    wc.freeze_panes = wc.cell(row=hdr_c + 1, column=1)
    wc.page_setup.orientation = "landscape"
    wc.page_setup.fitToWidth, wc.page_setup.fitToHeight = 1, 0
    wc.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(out)


def methodology_rows(s: dict) -> list[tuple[str, str]]:
    return [
        ("Purpose", "Finds NSE stocks from the supplied holdings list that gave a Hilega Milega crossover and/or a "
                    "Bollinger squeeze breakout on one of the last 2 completed weekly candles, and ranks them."),
        ("Universe", f"Every row of the holdings workbook that carries a valid ISIN ({s['universe']} rows). Stock name, "
                     "ISIN and industry are read as given; nothing else from the workbook is used."),
        ("ISIN to symbol", "Each ISIN is matched exactly against NSE's official equity list (EQUITY_L.csv, column "
                           "'ISIN NUMBER'). No fuzzy or name-based matching. An ISIN not in the list is reported as "
                           "unmapped and not scanned."),
        ("Price data", f"Yahoo Finance weekly candles (symbol + '.NS'), {HISTORY_YEARS} years ending at the latest "
                       "completed week. Close is Yahoo's split-adjusted close, not dividend-adjusted (the same "
                       "basis TradingView shows by default)."),
        ("Official close on the latest candle", "For the most recent session Yahoo serves the last traded price, "
                                                "which can differ from NSE's official closing price by over 1%. The "
                                                "latest completed candle's close is therefore replaced with the "
                                                "official close from NSE's bhavcopy for the last trading day of that "
                                                "week, matched by ISIN. Older candles already carry official closes. "
                                                f"This run: {s['official_note']}"),
        ("Weekly candles", "Weekly timeframe only. Each candle is labelled by the Monday of its week (week-of date). "
                           "If the source returns two bars for the same ISO week, one is kept (the last). Only "
                           "completed candles count: the current week is dropped until its Friday session has "
                           "closed (16:00 IST)."),
        ("Missing recent candles", "Data is first downloaded in batches. Any symbol missing one of the last 3 weekly "
                                   "candles is downloaded again on its own, in full. If the latest completed candle "
                                   "is still missing, the stock is listed as a fetch failure and not scored, so a "
                                   "missing candle cannot create a signal."),
        ("Short history", f"Stocks with fewer than {MIN_BARS} weekly bars are not scored. They are listed on the "
                          "Coverage sheet with their bar count."),
        ("Criterion 1: Hilega Milega", f"RSI({RSI_LEN}) on weekly close with Wilder smoothing (first average = simple "
                                       f"mean of the first {RSI_LEN} changes, then avg = (prev x {RSI_LEN - 1} + "
                                       f"current) / {RSI_LEN}). Black line = EMA({EMA_LEN}) of RSI (alpha = 2/4, seeded "
                                       f"with the simple mean of the first {EMA_LEN} RSI values). Red line = WMA("
                                       f"{WMA_LEN}) of RSI with weights 1 to {WMA_LEN}, newest value weight {WMA_LEN}. "
                                       "Signal: previous candle Black <= Red and signal candle Black > Red."),
        ("Criterion 2: Bollinger squeeze breakout", f"Middle = SMA({BB_LEN}) of weekly close. Upper/Lower = Middle "
                                                    f"+/- {BB_K:g} x population standard deviation of the last "
                                                    f"{BB_LEN} closes. Bandwidth % = (Upper - Lower) / Middle x 100. "
                                                    f"A squeeze candle is one whose bandwidth equals the lowest "
                                                    f"bandwidth of the last {SQUEEZE_LOOKBACK} weeks (itself "
                                                    "included). Signal: the first weekly close above the Upper Band "
                                                    "after a squeeze candle, with no close above the Upper Band in "
                                                    "between. A close above the band uses up the squeeze."),
        ("Squeeze date", "The most recent squeeze candle before the breakout candle (the latest 26-week bandwidth "
                         "low in the run-up to the breakout)."),
        ("Signal window", f"A stock qualifies only if at least one signal fell on one of the last {SIGNAL_WINDOW} "
                          "completed weekly candles. 'Candles since' counts back from the latest completed candle: "
                          "0 = latest, 1 = one week ago. Older signals do not count and are not shown."),
        ("Signal category", "Both = HM and Bollinger signals both inside the window. Otherwise HM only or Bollinger only."),
        ("Ranking", "1) Both-criteria stocks before single-criterion stocks. 2) Inside each group, category age "
                    "ascending: the age of the older of the stock's signals (a single-signal stock uses its one "
                    "signal). 3) Ties: the more recent signal first. 4) Then breakout strength, % above upper band, "
                    "highest first. 5) Then ticker A-Z so the order is fully repeatable."),
        ("Report values", "Price, HM Black/Red, Bollinger bands, bandwidth and % above upper band are values on the "
                          "latest completed candle. % above upper band = (close - upper) / upper x 100; negative "
                          "means below the band. Numbers rounded to 2 decimals; dates shown as yyyy-mm-dd."),
        ("Assumptions", "Weekly candles as Yahoo Finance builds them (Monday to Friday NSE sessions). Market holidays "
                        "simply make a shorter week. Split adjustments by Yahoo can change older closes if a split "
                        "happens after this run."),
        ("This run", f"Run time {s['as_of']:%Y-%m-%d %H:%M} IST. Latest completed candle: week of "
                     f"{s['latest_week']:%Y-%m-%d}. Universe {s['universe']}, scanned {s['scanned']}, qualifying "
                     f"{s['qualifying']}."),
    ]


# --------------------------------------------------------------------------- CLI
def main(argv=None) -> int:
    p = argparse.ArgumentParser(description="Weekly Hilega Milega + Bollinger squeeze scanner for NSE stocks.")
    p.add_argument("--universe", required=True, help="holdings workbook (.xlsx) with stock names and ISINs")
    p.add_argument("--out", default="Weekly Scanner.xlsx", help="output Excel file")
    p.add_argument("--as-of", help="YYYY-MM-DD: scan as of the end of this day (IST), to repeat an earlier run")
    a = p.parse_args(argv)
    as_of = (pd.Timestamp(a.as_of).tz_localize(IST) + pd.Timedelta(hours=23, minutes=59)) if a.as_of else None
    scan = run_scan(a.universe, as_of)
    write_excel(scan, a.out)
    print(f"Wrote {a.out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
