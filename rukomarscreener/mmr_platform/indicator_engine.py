"""
indicator_engine.py — Complete Technical Indicator Layer
Computes RSI, MACD, ATR, ADX, MFI, OBV, VWAP, Bollinger Bands, EMA, SMA, Supertrend, Pivot Points.
"""
from __future__ import annotations

import numpy as np
import pandas as pd


class IndicatorEngine:
    def compute_all(self, df: pd.DataFrame) -> pd.DataFrame:
        if df.empty:
            return df.copy()
        out = df.sort_values("DATE").copy()
        close = out["CLOSE_PRICE"].astype(float)
        high = out["HIGH_PRICE"].astype(float)
        low = out["LOW_PRICE"].astype(float)
        open_p = out["OPEN_PRICE"].astype(float)
        vol = out["VOLUME"].astype(float)

        for p in (9, 20, 50, 100, 200):
            out[f"SMA_{p}"] = close.rolling(p, min_periods=1).mean()
            out[f"EMA_{p}"] = close.ewm(span=p, adjust=False).mean()

        delta = close.diff()
        gain = delta.clip(lower=0.0).ewm(alpha=1 / 14, adjust=False).mean()
        loss = (-delta.clip(upper=0.0)).ewm(alpha=1 / 14, adjust=False).mean()
        out["RSI_14"] = (100.0 - (100.0 / (1.0 + (gain / loss.replace(0.0, np.nan))))).fillna(50.0)

        ema12 = close.ewm(span=12, adjust=False).mean()
        ema26 = close.ewm(span=26, adjust=False).mean()
        out["MACD"] = ema12 - ema26
        out["MACD_SIGNAL"] = out["MACD"].ewm(span=9, adjust=False).mean()
        out["MACD_HIST"] = out["MACD"] - out["MACD_SIGNAL"]

        prev_c = close.shift(1).fillna(close)
        tr = pd.concat([(high - low).abs(), (high - prev_c).abs(), (low - prev_c).abs()], axis=1).max(axis=1)
        out["ATR_14"] = tr.rolling(14, min_periods=1).mean()

        up_move = high.diff()
        down_move = -low.diff()
        plus_dm = np.where((up_move > down_move) & (up_move > 0), up_move, 0.0)
        minus_dm = np.where((down_move > up_move) & (down_move > 0), down_move, 0.0)
        atr_safe = out["ATR_14"].replace(0.0, np.nan)
        plus_di = 100.0 * pd.Series(plus_dm, index=out.index).rolling(14, min_periods=1).mean() / atr_safe
        minus_di = 100.0 * pd.Series(minus_dm, index=out.index).rolling(14, min_periods=1).mean() / atr_safe
        dx = 100.0 * ((plus_di - minus_di).abs() / (plus_di + minus_di).replace(0.0, np.nan))
        out["ADX_14"] = dx.rolling(14, min_periods=1).mean().fillna(20.0)

        tp = (high + low + close) / 3.0
        mf = tp * vol
        tp_diff = tp.diff()
        pos_mf = pd.Series(np.where(tp_diff >= 0, mf, 0.0), index=out.index).rolling(14, min_periods=1).sum()
        neg_mf = pd.Series(np.where(tp_diff < 0, mf, 0.0), index=out.index).rolling(14, min_periods=1).sum()
        out["MFI_14"] = (100.0 - (100.0 / (1.0 + (pos_mf / neg_mf.replace(0.0, np.nan))))).fillna(50.0)

        out["OBV"] = (np.sign(close.diff().fillna(0.0)) * vol).cumsum()
        out["VWAP"] = (mf.cumsum() / vol.cumsum().replace(0.0, np.nan)).fillna(close)

        bb_mid = close.rolling(20, min_periods=1).mean()
        bb_std = close.rolling(20, min_periods=1).std().fillna(0.0)
        out["BB_UPPER"] = bb_mid + 2.0 * bb_std
        out["BB_MIDDLE"] = bb_mid
        out["BB_LOWER"] = bb_mid - 2.0 * bb_std

        hl2 = (high + low) / 2.0
        atr10 = tr.rolling(10, min_periods=1).mean()
        upper_b = hl2 + 3.0 * atr10
        lower_b = hl2 - 3.0 * atr10
        st = pd.Series(index=out.index, dtype=float)
        direction = pd.Series(index=out.index, dtype=int)
        for i in range(len(out)):
            if i == 0:
                st.iloc[i] = upper_b.iloc[i]
                direction.iloc[i] = -1
            elif close.iloc[i] > st.iloc[i - 1]:
                direction.iloc[i] = 1
                st.iloc[i] = max(lower_b.iloc[i], st.iloc[i - 1]) if direction.iloc[i - 1] == 1 else lower_b.iloc[i]
            else:
                direction.iloc[i] = -1
                st.iloc[i] = min(upper_b.iloc[i], st.iloc[i - 1]) if direction.iloc[i - 1] == -1 else upper_b.iloc[i]
        out["SUPERTREND"] = st
        out["SUPERTREND_DIR"] = np.where(direction == 1, "UP", "DOWN")

        ph = high.shift(1).fillna(high)
        pl = low.shift(1).fillna(low)
        pc = close.shift(1).fillna(open_p)
        piv = (ph + pl + pc) / 3.0
        out["PIVOT_P"] = piv
        out["PIVOT_R1"] = 2.0 * piv - pl
        out["PIVOT_S1"] = 2.0 * piv - ph
        out["PIVOT_R2"] = piv + (ph - pl)
        out["PIVOT_S2"] = piv - (ph - pl)
        return out
