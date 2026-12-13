"""
backtest_replay.py — Historical Replay System (Strict Zero Future Leakage),
Backtesting Engine, and Portfolio Monitoring Engine.
"""
from __future__ import annotations

from typing import Any, Dict
import numpy as np
import pandas as pd


class HistoricalReplaySystem:
    def slice_as_of(self, bhavcopy_df: pd.DataFrame, replay_date: str) -> pd.DataFrame:
        cutoff = pd.to_datetime(replay_date)
        return bhavcopy_df[pd.to_datetime(bhavcopy_df["DATE"]) <= cutoff].copy()


class BacktestingEngine:
    def run(
        self,
        bhavcopy_df: pd.DataFrame,
        holding_days: int = 10,
        stop_loss_pct: float = 5.0,
        target_pct: float = 12.0,
    ) -> Dict[str, Any]:
        empty_metrics = {
            "Win Rate (%)": 0.0,
            "Profit Factor": 0.0,
            "Max Drawdown (%)": 0.0,
            "CAGR (%)": 0.0,
            "Average Gain (%)": 0.0,
            "Average Loss (%)": 0.0,
            "Total Trades": 0,
        }
        if bhavcopy_df.empty:
            return {"trades": pd.DataFrame(), "metrics": empty_metrics}

        trades = []
        for sym, grp in bhavcopy_df.sort_values("DATE").groupby("SYMBOL"):
            grp = grp.reset_index(drop=True)
            if len(grp) <= holding_days + 15:
                continue
            for i in range(15, len(grp) - holding_days):
                entry = float(grp.loc[i, "CLOSE_PRICE"])
                if entry <= 0:
                    continue
                prior_high = float(grp.loc[max(0, i - 10) : i - 1, "HIGH_PRICE"].max())
                if entry <= prior_high:
                    continue
                sl = round(entry * (1.0 - stop_loss_pct / 100.0), 2)
                tgt = round(entry * (1.0 + target_pct / 100.0), 2)
                exit_p = float(grp.loc[i + holding_days, "CLOSE_PRICE"])
                exit_dt = grp.loc[i + holding_days, "DATE"]
                for j in range(i + 1, i + holding_days + 1):
                    if float(grp.loc[j, "LOW_PRICE"]) <= sl:
                        exit_p, exit_dt = sl, grp.loc[j, "DATE"]
                        break
                    if float(grp.loc[j, "HIGH_PRICE"]) >= tgt:
                        exit_p, exit_dt = tgt, grp.loc[j, "DATE"]
                        break
                ret = ((exit_p - entry) / entry) * 100.0
                trades.append(
                    {
                        "SYMBOL": sym,
                        "ENTRY_DATE": grp.loc[i, "DATE"],
                        "EXIT_DATE": exit_dt,
                        "ENTRY": round(entry, 2),
                        "STOP_LOSS": sl,
                        "TARGET": tgt,
                        "EXIT": round(exit_p, 2),
                        "RETURN_PCT": round(ret, 2),
                    }
                )

        tdf = pd.DataFrame(trades)
        if tdf.empty:
            return {"trades": tdf, "metrics": empty_metrics}

        gains = tdf[tdf["RETURN_PCT"] > 0]["RETURN_PCT"]
        losses = tdf[tdf["RETURN_PCT"] <= 0]["RETURN_PCT"]
        win_rate = round((len(gains) / len(tdf)) * 100.0, 2)
        gross_g = float(gains.sum()) if not gains.empty else 0.0
        gross_l = abs(float(losses.sum())) if not losses.empty else 0.0
        pf = round(gross_g / gross_l, 2) if gross_l > 0 else round(gross_g, 2)
        avg_g = round(float(gains.mean()), 2) if not gains.empty else 0.0
        avg_l = round(float(losses.mean()), 2) if not losses.empty else 0.0

        eq = (1.0 + tdf["RETURN_PCT"] / 100.0).cumprod()
        dd = ((eq - eq.cummax()) / eq.cummax()) * 100.0
        max_dd = round(abs(float(dd.min())), 2)
        years = max(len(tdf) / 25.0, 0.25)
        cagr = round(((float(eq.iloc[-1]) ** (1.0 / years)) - 1.0) * 100.0, 2)

        return {
            "trades": tdf,
            "metrics": {
                "Win Rate (%)": win_rate,
                "Profit Factor": pf,
                "Max Drawdown (%)": max_dd,
                "CAGR (%)": cagr,
                "Average Gain (%)": avg_g,
                "Average Loss (%)": avg_l,
                "Total Trades": int(len(tdf)),
            },
        }


class PortfolioMonitor:
    def evaluate(self, holdings_df: pd.DataFrame, latest_prices_df: pd.DataFrame) -> Dict[str, Any]:
        if holdings_df is None or holdings_df.empty:
            return {"positions": pd.DataFrame(), "sector_exposure": pd.DataFrame(), "portfolio_health_score": 0.0}
        merged = holdings_df.merge(latest_prices_df[["SYMBOL", "CLOSE_PRICE", "SECTOR"]], on="SYMBOL", how="left")
        merged["CURRENT_PRICE"] = merged["CLOSE_PRICE"].fillna(merged["HOLDING_PRICE"])
        if "SECTOR_x" in merged.columns:
            merged["SECTOR"] = merged["SECTOR_x"].fillna(merged["SECTOR_y"]).fillna("General")
        merged["RETURN_PCT"] = ((merged["CURRENT_PRICE"] - merged["HOLDING_PRICE"]) / merged["HOLDING_PRICE"].replace(0, np.nan)) * 100.0
        merged["VALUE"] = merged["QTY"] * merged["CURRENT_PRICE"]
        merged["RISK"] = np.where(merged["RETURN_PCT"] <= -8.0, "High", np.where(merged["RETURN_PCT"] <= -3.0, "Medium", "Low"))

        total_val = max(float(merged["VALUE"].sum()), 1.0)
        sec_exp = merged.groupby("SECTOR")["VALUE"].sum().reset_index()
        sec_exp["EXPOSURE_PCT"] = (sec_exp["VALUE"] / total_val * 100.0).round(2)
        max_exp = float(sec_exp["EXPOSURE_PCT"].max()) if not sec_exp.empty else 100.0
        win_ratio = float((merged["RETURN_PCT"] > 0).mean() * 100.0)
        health = round(min(100.0, 0.5 * win_ratio + max(0.0, 50.0 - max(0.0, max_exp - 30.0))), 2)
        return {
            "positions": merged[["SYMBOL", "SECTOR", "QTY", "HOLDING_PRICE", "CURRENT_PRICE", "RETURN_PCT", "RISK"]],
            "sector_exposure": sec_exp,
            "portfolio_health_score": health,
        }
