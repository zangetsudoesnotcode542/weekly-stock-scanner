"""Offline checks for weekly_scanner.py.

Run:  python3 tests/test_scanner.py      (or: pytest tests/)
The indicator cross-check uses NautilusTrader's own RSI / EMA / WMA / Bollinger Bands
as an independent reference:  pip install -U --pre nautilus_trader
"""
import os
import sys

import numpy as np
import pandas as pd

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import weekly_scanner as ws  # noqa: E402


def _walk(n=300, seed=7):
    rng = np.random.default_rng(seed)
    return 500 * np.exp(np.cumsum(rng.normal(0.002, 0.04, n)))


def test_indicators_match_nautilus_trader():
    try:
        from nautilus_trader.indicators import (BollingerBands, ExponentialMovingAverage,
                                                MovingAverageType, RelativeStrengthIndex,
                                                WeightedMovingAverage)
    except ImportError:
        print("  skipped: nautilus_trader not installed")
        return
    close = _walk()
    rsi_nt, ema_nt, wma_nt = RelativeStrengthIndex(9, MovingAverageType.Wilder), ExponentialMovingAverage(3), WeightedMovingAverage(21)
    bb_nt = BollingerBands(20, 2.0)
    ref = {"rsi": [], "black": [], "red": [], "upper": [], "mid": [], "lower": []}
    for c in close:
        rsi_nt.update_raw(c)
        bb_nt.update_raw(c)
        ema_nt.update_raw(rsi_nt.value)
        wma_nt.update_raw(rsi_nt.value)
        for k, v in (("rsi", rsi_nt.value), ("black", ema_nt.value), ("red", wma_nt.value),
                     ("upper", bb_nt.upper), ("mid", bb_nt.middle), ("lower", bb_nt.lower)):
            ref[k].append(v)
    ind = ws.compute_indicators(pd.Series(close, index=pd.date_range("2020-01-06", periods=len(close), freq="W-MON")))
    tail = slice(150, None)  # both sides use different warm-up seeds; compare once converged
    for mine, k in (("rsi", "rsi"), ("black", "black"), ("red", "red"),
                    ("bb_upper", "upper"), ("bb_mid", "mid"), ("bb_lower", "lower")):
        np.testing.assert_allclose(ind[mine].to_numpy()[tail], np.array(ref[k])[tail], rtol=0, atol=1e-6,
                                   err_msg=f"{mine} differs from NautilusTrader")


def test_wma_weights_and_population_std():
    x = np.arange(1, 22, dtype=float)
    assert np.isclose(ws.wma(x, 21)[-1], (x * x).sum() / x.sum())
    c = pd.Series(np.r_[np.ones(19), 21.0], index=pd.date_range("2024-01-01", periods=20, freq="W-MON"))
    ind = ws.compute_indicators(c)
    assert np.isclose(ind.bb_upper.iloc[-1], 2.0 + 2 * np.std(c.to_numpy()))   # np.std is population


def _frame(close, black, red, upper, bw):
    return pd.DataFrame({"close": close, "black": black, "red": red, "bb_upper": upper, "bandwidth": bw},
                        index=pd.date_range("2024-01-01", periods=len(close), freq="W-MON"))


def test_hm_crossover_needs_black_at_or_below_red_first():
    n = 40
    black, red = np.full(n, 40.0), np.full(n, 50.0)
    black[-1] = 55.0                                  # crosses on the latest candle
    f = _frame(np.ones(n), black, red, np.full(n, 2.0), np.linspace(10, 5, n))
    assert ws.detect_signals(f)["hm"] == n - 1
    black[:] = 60.0                                   # always above: no crossover
    assert ws.detect_signals(_frame(np.ones(n), black, red, np.full(n, 2.0), np.ones(n)))["hm"] is None


def test_squeeze_breakout_rules():
    n = 40
    bw = np.linspace(20, 10, n)                       # every bar is a fresh 26-week low from bar 25 on
    close, upper = np.full(n, 1.0), np.full(n, 2.0)
    close[-1] = 3.0                                   # first close above upper after the squeeze
    sig = ws.detect_signals(_frame(close, np.zeros(n), np.ones(n), upper, bw))
    assert sig["bb"] == n - 1 and sig["squeeze"] == n - 2

    close[-2] = 3.0                                   # an earlier close above the band uses up the squeeze
    sig = ws.detect_signals(_frame(close, np.zeros(n), np.ones(n), upper, bw))
    assert sig["bb"] == n - 2

    bw = np.linspace(10, 20, n)                       # bandwidth rising: no 26-week low after bar 25
    close = np.full(n, 1.0); close[-1] = 3.0
    assert ws.detect_signals(_frame(close, np.zeros(n), np.ones(n), upper, bw))["bb"] is None


def test_last_completed_week():
    ist = lambda s: pd.Timestamp(s, tz=ws.IST)        # noqa: E731
    assert ws.last_completed_week(ist("2026-12-13 18:00")) == pd.Timestamp("2026-12-07")   # Sunday
    assert ws.last_completed_week(ist("2026-12-11 16:30")) == pd.Timestamp("2026-12-07")   # Friday after close
    assert ws.last_completed_week(ist("2026-12-11 10:00")) == pd.Timestamp("2026-11-30")   # Friday in session
    assert ws.last_completed_week(ist("2026-12-14 09:00")) == pd.Timestamp("2026-12-07")   # next Monday


def test_iso_week_dedup_and_forming_week_dropped():
    idx = pd.to_datetime(["2026-11-30", "2026-12-07", "2026-12-11 15:29", "2026-12-14"], format="mixed")
    df = pd.DataFrame({"Close": [1.0, 2.0, 3.0, 4.0]}, index=idx)
    s = ws._clean_weekly(df, pd.Timestamp("2026-12-07"))
    assert list(s.index) == list(pd.to_datetime(["2026-11-30", "2026-12-07"])) and s.iloc[-1] == 3.0


def test_ranking_order():
    base = dict(pct_above_upper=0.0, name="", price=1.0)
    rows = pd.DataFrame([
        dict(symbol="ONE_NOW", hm_ok=True, bb_ok=False, hm_age=0, bb_age=None, **base),
        dict(symbol="BOTH_OLD", hm_ok=True, bb_ok=True, hm_age=0, bb_age=1, **base),
        dict(symbol="ONE_OLD", hm_ok=False, bb_ok=True, hm_age=None, bb_age=1, **base),
        dict(symbol="BOTH_NOW", hm_ok=True, bb_ok=True, hm_age=0, bb_age=0, **base),
        dict(symbol="NONE", hm_ok=False, bb_ok=False, hm_age=None, bb_age=None, **base),
    ])
    assert list(ws.rank_results(rows).symbol) == ["BOTH_NOW", "BOTH_OLD", "ONE_NOW", "ONE_OLD"]


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
            print("ok", name)
