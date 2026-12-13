"""
data_engine.py — DataLoader, DataValidator, DataUpdater & Market/Alternative Data Hub
Manages master_bhavcopy.parquet (2019 -> Current) + Yahoo, Google, NSE, BSE, Bulk/Block/Insider/CA feeds.
"""
from __future__ import annotations

import logging
import os
from pathlib import Path
from typing import Any, Dict, Optional, Tuple

import numpy as np
import pandas as pd

logger = logging.getLogger("mmr.data_engine")

BHAVCOPY_COLUMNS = [
    "SYMBOL",
    "SECTOR",
    "DATE",
    "OPEN_PRICE",
    "HIGH_PRICE",
    "LOW_PRICE",
    "CLOSE_PRICE",
    "VOLUME",
    "DELIV_QTY",
    "DELIV_PER",
]


class DataLoader:
    def __init__(self, parquet_path: str = "data/master_bhavcopy.parquet", sector_tsv: str = "rukomarscreener/data/nse_sector_master.tsv"):
        self.parquet_path = Path(parquet_path)
        self.sector_tsv = Path(sector_tsv)

    def load_bhavcopy(self, as_of_date: Optional[str] = None) -> pd.DataFrame:
        if not self.parquet_path.exists():
            return pd.DataFrame(columns=BHAVCOPY_COLUMNS)
        df = pd.read_parquet(self.parquet_path)
        df["DATE"] = pd.to_datetime(df["DATE"])
        if as_of_date:
            df = df[df["DATE"] <= pd.to_datetime(as_of_date)].copy()
        return df.sort_values(["SYMBOL", "DATE"]).reset_index(drop=True)

    def load_sector_map(self) -> Dict[str, str]:
        mapping: Dict[str, str] = {}
        if self.sector_tsv.exists():
            sdf = pd.read_csv(self.sector_tsv, sep="\t", dtype=str)
            for _, r in sdf.iterrows():
                sym = str(r.get("SYMBOL", "")).strip().upper()
                sec = str(r.get("Sector", "")).strip()
                if sym and sec and sec not in ("#FIELD!", "NAN", "NONE", "UNKNOWN"):
                    mapping[sym] = sec
        return mapping


class DataValidator:
    def remove_duplicates(self, df: pd.DataFrame) -> pd.DataFrame:
        if df.empty:
            return df
        return df.drop_duplicates(subset=["SYMBOL", "DATE"], keep="last").sort_values(["SYMBOL", "DATE"]).reset_index(drop=True)

    def validate_records(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, Dict[str, Any]]:
        report: Dict[str, Any] = {
            "input_rows": int(len(df)),
            "missing_columns": [c for c in BHAVCOPY_COLUMNS if c not in df.columns],
            "null_rows_dropped": 0,
            "invalid_ohlc_dropped": 0,
            "clamped_deliv_per": 0,
            "output_rows": 0,
        }
        if df.empty or report["missing_columns"]:
            report["output_rows"] = int(len(df))
            return df, report

        clean = df.copy()
        clean["SYMBOL"] = clean["SYMBOL"].astype(str).str.strip().str.upper()
        clean["DATE"] = pd.to_datetime(clean["DATE"], errors="coerce")
        for col in ["OPEN_PRICE", "HIGH_PRICE", "LOW_PRICE", "CLOSE_PRICE", "VOLUME", "DELIV_QTY", "DELIV_PER"]:
            clean[col] = pd.to_numeric(clean[col], errors="coerce")

        before = len(clean)
        clean = clean.dropna(subset=["SYMBOL", "DATE", "CLOSE_PRICE"])
        report["null_rows_dropped"] = int(before - len(clean))

        before_ohlc = len(clean)
        mask = (
            (clean["CLOSE_PRICE"] > 0)
            & (clean["HIGH_PRICE"] >= clean["LOW_PRICE"])
            & (clean["VOLUME"].fillna(0) >= 0)
            & (clean["DELIV_QTY"].fillna(0) >= 0)
        )
        clean = clean[mask].copy()
        report["invalid_ohlc_dropped"] = int(before_ohlc - len(clean))

        dp = clean["DELIV_PER"].fillna(0.0)
        report["clamped_deliv_per"] = int(((dp < 0) | (dp > 100)).sum())
        clean["DELIV_PER"] = dp.clip(0.0, 100.0)
        clean = self.remove_duplicates(clean)
        report["output_rows"] = int(len(clean))
        return clean, report


class DataUpdater:
    def __init__(self, parquet_path: str = "data/master_bhavcopy.parquet", sector_tsv: str = "rukomarscreener/data/nse_sector_master.tsv"):
        self.parquet_path = Path(parquet_path)
        self.loader = DataLoader(parquet_path, sector_tsv)
        self.validator = DataValidator()

    def create_parquet(self, df: pd.DataFrame) -> Path:
        self.parquet_path.parent.mkdir(parents=True, exist_ok=True)
        clean, _ = self.validator.validate_records(df)
        clean.to_parquet(self.parquet_path, index=False)
        return self.parquet_path

    def update_daily_data(self, daily_df: pd.DataFrame) -> Tuple[pd.DataFrame, Dict[str, Any]]:
        existing = self.loader.load_bhavcopy()
        sec_map = self.loader.load_sector_map()
        inc = daily_df.copy()
        if not inc.empty and "SYMBOL" in inc.columns:
            inc["SYMBOL"] = inc["SYMBOL"].astype(str).str.strip().str.upper()
            if "SECTOR" not in inc.columns or inc["SECTOR"].isna().all():
                inc["SECTOR"] = inc["SYMBOL"].map(sec_map).fillna("NSE_EQUITY")
        merged = pd.concat([existing, inc], ignore_index=True)
        clean, report = self.validator.validate_records(merged)
        self.parquet_path.parent.mkdir(parents=True, exist_ok=True)
        clean.to_parquet(self.parquet_path, index=False)
        return clean, report
