"""
scanner_engine.py — 8 Specialized Scanners:
  Breakout, Delivery, Volume, Momentum, Swing, BTST, Positional, Multibagger
"""
from __future__ import annotations

import numpy as np
import pandas as pd


class ScannerEngine:
    def run_all(self, enriched_df: pd.DataFrame) -> pd.DataFrame:
        if enriched_df.empty:
            return pd.DataFrame()
        df = enriched_df.sort_values(["SYMBOL", "DATE"]).copy()
        df["VOL_20_AVG"] = df.groupby("SYMBOL")["VOLUME"].transform(lambda s: s.rolling(20, min_periods=1).mean())
        df["PREV_20D_HIGH"] = df.groupby("SYMBOL")["HIGH_PRICE"].transform(lambda s: s.rolling(20, min_periods=1).max().shift(1).fillna(s))
        df["RET_1D_PCT"] = df.groupby("SYMBOL")["CLOSE_PRICE"].transform(lambda s: s.pct_change().fillna(0.0) * 100.0)
        df["RET_60D_PCT"] = df.groupby("SYMBOL")["CLOSE_PRICE"].transform(lambda s: s.pct_change(min(60, max(len(s) - 1, 1))).fillna(0.0) * 100.0)

        latest = df.groupby("SYMBOL").tail(1).copy()
        latest["VOL_RATIO"] = (latest["VOLUME"] / latest["VOL_20_AVG"].replace(0.0, np.nan)).fillna(1.0).round(2)

        latest["BREAKOUT_SCAN"] = latest["CLOSE_PRICE"] > latest["PREV_20D_HIGH"]
        latest["DELIVERY_SCAN"] = (latest["DELIV_PER"] >= 55.0) & (latest["VOL_RATIO"] >= 1.3)
        latest["VOLUME_SCAN"] = latest["VOL_RATIO"] >= 2.0
        latest["MOMENTUM_SCAN"] = (latest["RSI_14"] >= 55.0) & (latest["MACD_HIST"] > 0)
        latest["SWING_SCAN"] = (latest["CLOSE_PRICE"] > latest["EMA_20"]) & (latest["EMA_20"] > latest["EMA_50"]) & (latest["ADX_14"] >= 20)
        latest["BTST_SCAN"] = (latest["RET_1D_PCT"] >= 1.5) & (latest["CLOSE_PRICE"] >= latest["VWAP"]) & (latest["DELIV_PER"] >= 45.0)
        latest["POSITIONAL_SCAN"] = (latest["CLOSE_PRICE"] > latest["SMA_50"]) & (latest["SMA_50"] > latest["SMA_200"]) & (latest["SUPERTREND_DIR"] == "UP")
        latest["MULTIBAGGER_SCAN"] = (latest["CLOSE_PRICE"] > latest["SMA_200"]) & (latest["RET_60D_PCT"] >= 20.0) & (latest["DELIV_PER"] >= 50.0)

        scan_cols = [
            "BREAKOUT_SCAN",
            "DELIVERY_SCAN",
            "VOLUME_SCAN",
            "MOMENTUM_SCAN",
            "SWING_SCAN",
            "BTST_SCAN",
            "POSITIONAL_SCAN",
            "MULTIBAGGER_SCAN",
        ]
        latest["MATCHED_SCANNERS"] = latest[scan_cols].apply(
            lambda r: ", ".join([k.replace("_SCAN", "") for k, v in r.items() if bool(v)]) or "NONE",
            axis=1,
        )
        return latest.reset_index(drop=True)
