"""
ai_scoring.py — AI Ranking Engine (0-100 Score)
Components: Trend, Momentum, Volume, Delivery, RS, Sector Strength,
            Breakout Quality, Institutional Interest, Insider Activity.
Output: Strong Buy | Buy | Watch | Avoid
"""
from __future__ import annotations

from typing import Optional
import pandas as pd


class AIScoringEngine:
    STRONG_SECTORS = {"BANKING", "IT", "DEFENSE", "RAILWAY", "CAPITAL GOODS", "ENERGY", "AUTO", "PHARMA", "PSU"}

    def rank(
        self,
        scanned_df: pd.DataFrame,
        block_df: Optional[pd.DataFrame] = None,
        bulk_df: Optional[pd.DataFrame] = None,
        insider_df: Optional[pd.DataFrame] = None,
    ) -> pd.DataFrame:
        if scanned_df.empty:
            return pd.DataFrame()
        df = scanned_df.copy()

        block_bull = set(block_df[block_df["SIGNAL"] == "Bullish"]["SYMBOL"]) if block_df is not None and not block_df.empty else set()
        bulk_buy = set(bulk_df[bulk_df["REPEATED_ACTIVITY"] == "Repeated Buying"]["SYMBOL"]) if bulk_df is not None and not bulk_df.empty else set()
        ins_pos = set(insider_df[insider_df["RATING"] == "Positive"]["SYMBOL"]) if insider_df is not None and not insider_df.empty else set()
        ins_neg = set(insider_df[insider_df["RATING"] == "Negative"]["SYMBOL"]) if insider_df is not None and not insider_df.empty else set()

        scores, ratings = [], []
        for _, r in df.iterrows():
            sym = str(r["SYMBOL"])
            trend = 15.0 if (r["CLOSE_PRICE"] > r["EMA_50"] and r["EMA_50"] > r["EMA_200"]) else (10.0 if r["CLOSE_PRICE"] > r["EMA_50"] else 4.0)
            momentum = min(15.0, max(0.0, (float(r["RSI_14"]) / 100.0) * 15.0))
            volume = min(10.0, float(r.get("VOL_RATIO", 1.0)) * 4.0)
            delivery = min(15.0, (float(r.get("DELIV_PER", 0.0)) / 100.0) * 20.0)
            rs = 10.0 if float(r.get("RET_60D_PCT", 0.0)) > 10.0 else (6.0 if float(r.get("RET_60D_PCT", 0.0)) > 0 else 2.0)
            sec_upper = str(r.get("SECTOR", "")).upper()
            sector_strength = 10.0 if any(k in sec_upper for k in self.STRONG_SECTORS) else 6.0
            breakout_q = 10.0 if bool(r.get("BREAKOUT_SCAN", False)) else 4.0
            inst_interest = 10.0 if (sym in block_bull or sym in bulk_buy or r.get("DELIVERY_STATE") == "Accumulation") else 4.0
            insider_pts = 5.0 if sym in ins_pos else (0.0 if sym in ins_neg else 2.5)

            total = round(min(100.0, max(0.0, trend + momentum + volume + delivery + rs + sector_strength + breakout_q + inst_interest + insider_pts)), 2)
            if total >= 75.0:
                label = "Strong Buy"
            elif total >= 58.0:
                label = "Buy"
            elif total >= 42.0:
                label = "Watch"
            else:
                label = "Avoid"
            scores.append(total)
            ratings.append(label)

        df["AI_SCORE"] = scores
        df["AI_RATING"] = ratings
        return df.sort_values("AI_SCORE", ascending=False).reset_index(drop=True)
