"""
intelligence_engines.py — Institutional & Alternative Data Engines:
  - DeliveryAnalysisEngine (Smart, Institutional, Quiet, Operator Accumulation vs Distribution)
  - BlockDealEngine (Buyer, Seller, Value, Trend -> Bullish | Neutral | Bearish)
  - BulkDealEngine (Repeated buying/selling across 1d, 5d, 20d windows)
  - InsiderActivityEngine (Promoter, Director, Management -> Positive | Neutral | Negative)
  - SectorRotationEngine (Leading, Weak, Emerging sectors + Top 10 sectors + Top stocks per sector)
"""
from __future__ import annotations

from typing import Any, Dict, List, Optional
import numpy as np
import pandas as pd


class DeliveryAnalysisEngine:
    def analyze_symbol(self, df: pd.DataFrame) -> Dict[str, Any]:
        if df.empty:
            return {"SYMBOL": "", "DELIVERY_STATE": "Neutral", "DELIVERY_PATTERN": "Neutral", "DELIV_PER": 0.0}
        sym = str(df["SYMBOL"].iloc[-1])
        tail = df.tail(10)
        last = df.iloc[-1]
        dp = float(last.get("DELIV_PER", 0.0) or 0.0)
        avg_dp = float(tail["DELIV_PER"].mean() or 0.0)
        vol_ratio = float(last["VOLUME"] / max(tail["VOLUME"].mean(), 1.0))
        chg_pct = (
            float((last["CLOSE_PRICE"] - df["CLOSE_PRICE"].iloc[-2]) / max(df["CLOSE_PRICE"].iloc[-2], 1e-6) * 100.0)
            if len(df) > 1
            else 0.0
        )

        if dp >= 60.0 and vol_ratio >= 1.8 and chg_pct > 1.0:
            pattern, state = "Institutional Buying", "Accumulation"
        elif dp >= 55.0 and vol_ratio >= 1.3 and abs(chg_pct) <= 2.0:
            pattern, state = "Quiet Accumulation", "Accumulation"
        elif dp >= 50.0 and chg_pct > 0.5:
            pattern, state = "Smart Accumulation", "Accumulation"
        elif vol_ratio >= 2.5 and dp < 30.0 and abs(chg_pct) >= 2.0:
            pattern, state = "Operator Accumulation", "Accumulation"
        elif dp < 30.0 and chg_pct < -1.0 and vol_ratio >= 1.2:
            pattern, state = "Distribution", "Distribution"
        else:
            pattern, state = "Neutral", "Neutral"

        return {
            "SYMBOL": sym,
            "DELIVERY_STATE": state,
            "DELIVERY_PATTERN": pattern,
            "DELIV_PER": round(dp, 2),
            "DELIV_PER_10D_AVG": round(avg_dp, 2),
            "VOL_RATIO": round(vol_ratio, 2),
        }


class BlockDealEngine:
    def evaluate(self, deals_df: pd.DataFrame) -> pd.DataFrame:
        if deals_df is None or deals_df.empty:
            return pd.DataFrame(columns=["SYMBOL", "BUYER", "SELLER", "VALUE", "TREND", "SIGNAL"])
        rows = []
        for sym, grp in deals_df.groupby("SYMBOL"):
            total_val = float(grp["VALUE"].sum())
            buy_val = float(grp[grp["SIDE"].astype(str).str.upper() == "BUY"]["VALUE"].sum()) if "SIDE" in grp.columns else total_val
            sell_val = float(grp[grp["SIDE"].astype(str).str.upper() == "SELL"]["VALUE"].sum()) if "SIDE" in grp.columns else 0.0
            if buy_val > sell_val * 1.15:
                sig, trend = "Bullish", "Net Institutional Accumulation"
            elif sell_val > buy_val * 1.15:
                sig, trend = "Bearish", "Net Institutional Distribution"
            else:
                sig, trend = "Neutral", "Two-Way Block Crossing"
            buyers = ", ".join(grp["BUYER"].dropna().astype(str).unique()[:3]) if "BUYER" in grp.columns else "Institutional"
            sellers = ", ".join(grp["SELLER"].dropna().astype(str).unique()[:3]) if "SELLER" in grp.columns else "Institutional"
            rows.append({"SYMBOL": sym, "BUYER": buyers, "SELLER": sellers, "VALUE": round(total_val, 2), "TREND": trend, "SIGNAL": sig})
        return pd.DataFrame(rows)


class BulkDealEngine:
    def evaluate(self, bulk_df: pd.DataFrame, as_of_date: Optional[str] = None) -> pd.DataFrame:
        if bulk_df is None or bulk_df.empty:
            return pd.DataFrame(columns=["SYMBOL", "W1D_NET", "W5D_NET", "W20D_NET", "REPEATED_ACTIVITY"])
        df = bulk_df.copy()
        df["DATE"] = pd.to_datetime(df["DATE"])
        ref = pd.to_datetime(as_of_date) if as_of_date else df["DATE"].max()
        rows = []
        for sym, grp in df.groupby("SYMBOL"):
            signed = np.where(grp["SIDE"].astype(str).str.upper() == "BUY", grp["VALUE"], -grp["VALUE"])
            grp = grp.assign(SIGNED=signed)
            w1 = grp[grp["DATE"] >= ref - pd.Timedelta(days=1)]
            w5 = grp[grp["DATE"] >= ref - pd.Timedelta(days=5)]
            w20 = grp[grp["DATE"] >= ref - pd.Timedelta(days=20)]
            buys_20 = int((w20["SIDE"].astype(str).str.upper() == "BUY").sum())
            sells_20 = int((w20["SIDE"].astype(str).str.upper() == "SELL").sum())
            act = "Repeated Buying" if buys_20 >= 2 else ("Repeated Selling" if sells_20 >= 2 else "Single / Mixed")
            rows.append(
                {
                    "SYMBOL": sym,
                    "W1D_NET": round(float(w1["SIGNED"].sum()), 2),
                    "W5D_NET": round(float(w5["SIGNED"].sum()), 2),
                    "W20D_NET": round(float(w20["SIGNED"].sum()), 2),
                    "REPEATED_ACTIVITY": act,
                }
            )
        return pd.DataFrame(rows)


class InsiderActivityEngine:
    def evaluate(self, insider_df: pd.DataFrame) -> pd.DataFrame:
        if insider_df is None or insider_df.empty:
            return pd.DataFrame(columns=["SYMBOL", "NET_VALUE", "RATING"])
        rows = []
        for sym, grp in insider_df.groupby("SYMBOL"):
            w = grp["CATEGORY"].astype(str).str.upper().map({"PROMOTER": 1.5, "DIRECTOR": 1.2, "MANAGEMENT": 1.0}).fillna(1.0)
            s = np.where(grp["ACTION"].astype(str).str.upper().isin(["BUY", "ACQUISITION"]), 1.0, -1.0)
            score = float((grp["VALUE"] * w * s).sum())
            rating = "Positive" if score > 0 else ("Negative" if score < 0 else "Neutral")
            rows.append({"SYMBOL": sym, "NET_VALUE": round(score, 2), "RATING": rating})
        return pd.DataFrame(rows)


class SectorRotationEngine:
    def compute(self, enriched_df: pd.DataFrame, top_n_stocks: int = 5) -> Dict[str, Any]:
        if enriched_df.empty:
            return {"top_10_sectors": pd.DataFrame(), "top_stocks_by_sector": {}}
        latest = enriched_df.sort_values("DATE").groupby("SYMBOL").tail(1).copy()
        sec_df = (
            latest.groupby("SECTOR", dropna=False)
            .agg(
                STOCKS=("SYMBOL", "nunique"),
                AVG_RSI=("RSI_14", "mean"),
                AVG_ADX=("ADX_14", "mean"),
                AVG_DELIV_PER=("DELIV_PER", "mean"),
            )
            .reset_index()
        )
        sec_df["ROTATION_SCORE"] = (
            0.40 * sec_df["AVG_RSI"].clip(0, 100)
            + 0.30 * (sec_df["AVG_ADX"].clip(0, 60) * (100.0 / 60.0))
            + 0.30 * sec_df["AVG_DELIV_PER"].clip(0, 100)
        ).round(2)
        sec_df = sec_df.sort_values("ROTATION_SCORE", ascending=False).reset_index(drop=True)
        n = len(sec_df)
        regimes = []
        for idx, row in sec_df.iterrows():
            if idx < max(1, n // 3) and row["AVG_ADX"] >= 20:
                regimes.append("Leading")
            elif idx >= max(1, (2 * n) // 3):
                regimes.append("Weak")
            else:
                regimes.append("Emerging")
        sec_df["REGIME"] = regimes
        top10 = sec_df.head(10)
        top_stocks: Dict[str, List[str]] = {}
        for sec in top10["SECTOR"]:
            sub = latest[latest["SECTOR"] == sec].sort_values(["RSI_14", "DELIV_PER"], ascending=False)
            top_stocks[str(sec)] = sub["SYMBOL"].head(top_n_stocks).tolist()
        return {"top_10_sectors": top10, "top_stocks_by_sector": top_stocks}
