"""
platform_orchestrator.py — End-to-End MMR Scanner Orchestrator
Pipeline:
  Data Layer -> Indicator Layer -> Scanner Layer -> AI Ranking Layer
  -> Backtesting Layer -> Excel Reports -> Telegram Alerts -> Streamlit Dashboard
"""
from __future__ import annotations

import os
from pathlib import Path
from typing import Any, Dict, Optional
import pandas as pd

from rukomarscreener.mmr_platform.ai_scoring import AIScoringEngine
from rukomarscreener.mmr_platform.backtest_replay import (
    BacktestingEngine,
    HistoricalReplaySystem,
    PortfolioMonitor,
)
from rukomarscreener.mmr_platform.data_engine import DataLoader, DataUpdater, DataValidator
from rukomarscreener.mmr_platform.indicator_engine import IndicatorEngine
from rukomarscreener.mmr_platform.intelligence_engines import (
    BlockDealEngine,
    BulkDealEngine,
    DeliveryAnalysisEngine,
    InsiderActivityEngine,
    SectorRotationEngine,
)
from rukomarscreener.mmr_platform.reporting_engine import MMRReportGenerator
from rukomarscreener.mmr_platform.scanner_engine import ScannerEngine


class MMRPlatformOrchestrator:
    def __init__(
        self,
        parquet_path: str = "data/master_bhavcopy.parquet",
        report_path: str = "results/MMR_Scanner_Report.xlsx",
        pkscreener_ref_path: str = "../pkjmesra-pkscreener-8a5edab282632443",
    ):
        self.parquet_path = parquet_path
        self.report_path = report_path
        self.pkscreener_ref_path = pkscreener_ref_path
        self.loader = DataLoader(parquet_path=parquet_path)
        self.validator = DataValidator()
        self.updater = DataUpdater(parquet_path=parquet_path)
        self.indicators = IndicatorEngine()
        self.delivery = DeliveryAnalysisEngine()
        self.block_deals = BlockDealEngine()
        self.bulk_deals = BulkDealEngine()
        self.insider = InsiderActivityEngine()
        self.sector_rotation = SectorRotationEngine()
        self.scanners = ScannerEngine()
        self.ai_ranker = AIScoringEngine()
        self.replay = HistoricalReplaySystem()
        self.backtester = BacktestingEngine()
        self.portfolio = PortfolioMonitor()
        self.reporter = MMRReportGenerator()

    def build_sample_bhavcopy(self) -> pd.DataFrame:
        dates = pd.bdate_range("2025-01-01", periods=95)
        universe = [
            ("RELIANCE", "Energy", 1260.0),
            ("TCS", "IT", 3880.0),
            ("HDFCBANK", "Banking", 1680.0),
            ("SUNPHARMA", "Pharma", 1740.0),
            ("HAL", "Defense", 4150.0),
            ("BEL", "Defense", 295.0),
            ("RVNL", "Railway", 440.0),
            ("NTPC", "PSU", 365.0),
            ("LT", "Capital Goods", 3520.0),
            ("M&M", "Auto", 2890.0),
        ]
        rows = []
        for sym, sec, base in universe:
            for i, dt in enumerate(dates):
                drift = 0.0032 if sym in {"HAL", "BEL", "HDFCBANK", "M&M"} else 0.0012
                boost = 0.025 if (i > 86 and sym in {"HAL", "BEL", "HDFCBANK"}) else 0.0
                c = base * (1.0 + drift * i + boost)
                rows.append(
                    {
                        "SYMBOL": sym,
                        "SECTOR": sec,
                        "DATE": dt,
                        "OPEN_PRICE": round(c * 0.994, 2),
                        "HIGH_PRICE": round(c * 1.016, 2),
                        "LOW_PRICE": round(c * 0.986, 2),
                        "CLOSE_PRICE": round(c, 2),
                        "VOLUME": 2_200_000 if i > 86 else 950_000,
                        "DELIV_QTY": 1_400_000 if i > 86 else 450_000,
                        "DELIV_PER": 64.5 if i > 86 else 47.0,
                    }
                )
        return pd.DataFrame(rows)

    def run_full_pipeline(
        self,
        raw_df: Optional[pd.DataFrame] = None,
        as_of_date: Optional[str] = None,
        block_df: Optional[pd.DataFrame] = None,
        bulk_df: Optional[pd.DataFrame] = None,
        insider_df: Optional[pd.DataFrame] = None,
        holdings_df: Optional[pd.DataFrame] = None,
        export_excel: bool = True,
    ) -> Dict[str, Any]:
        if raw_df is None:
            raw_df = self.loader.load_bhavcopy()
            if raw_df.empty:
                raw_df = self.build_sample_bhavcopy()

        clean_df, quality_report = self.validator.validate_records(raw_df)
        if as_of_date and not clean_df.empty:
            clean_df = self.replay.slice_as_of(clean_df, as_of_date)

        enriched_parts = []
        deliv_rows = []
        for _, grp in clean_df.groupby("SYMBOL"):
            ind = self.indicators.compute_all(grp)
            enriched_parts.append(ind)
            deliv_rows.append(self.delivery.analyze_symbol(ind))

        enriched_df = pd.concat(enriched_parts, ignore_index=True) if enriched_parts else pd.DataFrame()
        deliv_df = pd.DataFrame(deliv_rows)

        scanned_df = self.scanners.run_all(enriched_df)
        if not scanned_df.empty and not deliv_df.empty:
            scanned_df = scanned_df.merge(deliv_df[["SYMBOL", "DELIVERY_STATE", "DELIVERY_PATTERN"]], on="SYMBOL", how="left")

        blk_out = self.block_deals.evaluate(block_df)
        bulk_out = self.bulk_deals.evaluate(bulk_df, as_of_date=as_of_date)
        ins_out = self.insider.evaluate(insider_df)
        sec_out = self.sector_rotation.compute(enriched_df)

        ranked_df = self.ai_ranker.rank(scanned_df, blk_out, bulk_out, ins_out)
        buy_df = ranked_df[ranked_df["AI_RATING"].isin(["Strong Buy", "Buy"])].copy() if not ranked_df.empty else pd.DataFrame()
        watch_df = ranked_df[ranked_df["AI_RATING"] == "Watch"].copy() if not ranked_df.empty else pd.DataFrame()
        avoid_df = ranked_df[ranked_df["AI_RATING"] == "Avoid"].copy() if not ranked_df.empty else pd.DataFrame()

        bt_out = self.backtester.run(clean_df)
        latest_px = scanned_df[["SYMBOL", "CLOSE_PRICE", "SECTOR"]].copy() if not scanned_df.empty else pd.DataFrame(columns=["SYMBOL", "CLOSE_PRICE", "SECTOR"])
        port_out = self.portfolio.evaluate(holdings_df, latest_px)

        excel_file = ""
        if export_excel:
            dash_df = pd.DataFrame(
                [
                    {
                        "As_Of_Date": as_of_date or "Latest",
                        "PKScreener_Reference_Mode": "Untouched Read-Only Reference",
                        "Ranked_Stocks": len(ranked_df),
                        "Buy_Candidates": len(buy_df),
                        "Watchlist": len(watch_df),
                        "Avoid": len(avoid_df),
                        "Backtest_Win_Rate_Pct": bt_out["metrics"]["Win Rate (%)"],
                        "Backtest_Profit_Factor": bt_out["metrics"]["Profit Factor"],
                        "Portfolio_Health_Score": port_out["portfolio_health_score"],
                    }
                ]
            )
            payload = {
                "Dashboard": dash_df,
                "Buy Candidates": buy_df,
                "Watchlist": watch_df,
                "Avoid": avoid_df,
                "Delivery Analysis": deliv_df,
                "Sector Leaders": sec_out["top_10_sectors"],
                "Block Deals": blk_out,
                "Bulk Deals": bulk_out,
                "Insider Trades": ins_out,
                "Backtest Results": bt_out["trades"],
                "Data Quality": pd.DataFrame([quality_report]),
            }
            excel_file = self.reporter.generate_excel(payload, output_path=self.report_path)

        return {
            "quality": quality_report,
            "ranked": ranked_df,
            "buy_candidates": buy_df,
            "watchlist": watch_df,
            "avoid": avoid_df,
            "delivery": deliv_df,
            "sector_rotation": sec_out,
            "block_deals": blk_out,
            "bulk_deals": bulk_out,
            "insider_trades": ins_out,
            "backtest": bt_out,
            "portfolio": port_out,
            "excel_path": excel_file,
        }
