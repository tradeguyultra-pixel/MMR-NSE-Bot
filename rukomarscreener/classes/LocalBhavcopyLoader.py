import glob
import os
import re
from typing import Dict, List, Optional
import numpy as np
import pandas as pd
from rukomarscreener.classes.SectorMaster import SectorMaster


class LocalBhavcopyLoader:
    _memory_cache: Dict[str, Dict[str, pd.DataFrame]] = {}

    EXPLICIT_FY_FILES = [
        "bhavcopy_combined_FY_2019-20.csv",
        "bhavcopy_combined_FY_2020-21.csv",
        "bhavcopy_combined_FY_2021-22.csv",
        "bhavcopy_combined_FY_2022-23.csv",
        "bhavcopy_combined_FY_2023-24.csv",
        "bhavcopy_combined_FY_2024-25.csv",
        "bhavcopy_combined_FY_2025-26.csv",
        "bhavcopy_combined_FY_2026-27.csv",
    ]

    COL_MAP = {
        "SYMBOL": "Symbol", "TCKRSYMB": "Symbol", "SECTOR": "Sector", "SECT": "Sector",
        "INDUSTRY": "Sector", "DATE": "Date", "TIMESTAMP": "Date", "TRADDT": "Date",
        "PREV_CLOSE": "PrevClose", "OPEN_PRICE": "Open", "OPEN": "Open",
        "HIGH_PRICE": "High", "HIGH": "High", "LOW_PRICE": "Low", "LOW": "Low",
        "CLOSE_PRICE": "Close", "CLOSE": "Close", "AVG_PRICE": "AvgPrice",
        "TTL_TRD_QNTY": "Volume", "TOTTRDQTY": "Volume", "TURNOVER_LACS": "TurnoverLacs",
        "DELIV_QTY": "DelivQty", "DELIV_PER": "DelivPer",
    }

    def __init__(
        self,
        data_dir: str = r"E:\bhav copy\FY_Combined\With_Sector",
        sect_symbol_path: str = r"E:\bhav copy\FY_Combined\SECT _SYMBOL.xlsx",
        use_parquet_cache: bool = True,
        force_rebuild: bool = False,
        sector_master: Optional[SectorMaster] = None,
    ):
        self.data_dir = data_dir
        self.sect_symbol_path = sect_symbol_path
        self.use_parquet_cache = use_parquet_cache
        self.force_rebuild = force_rebuild
        self.sector_master = sector_master or SectorMaster(excel_override_path=sect_symbol_path)
        root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        self.cache_dir = os.path.join(root, "cache")
        os.makedirs(self.cache_dir, exist_ok=True)
        self.parquet_cache_path = os.path.join(self.cache_dir, "master_bhavcopy.parquet")

    @staticmethod
    def normalize_symbol(val: object) -> str:
        if val is None:
            return ""
        s = str(val).replace("\xa0", " ").strip().upper()
        if not s or s in ("NAN", "NONE", "NULL"):
            return ""
        if ":" in s:
            s = s.split(":")[-1].strip()
        s = re.sub(r"\.(NS|BO|NSE|BSE)$", "", s)
        s = re.sub(r"-(EQ|BE|BZ|SM|ST)$", "", s)
        return s.strip()

    def _build_index(self) -> Dict[str, pd.DataFrame]:
        if self.data_dir in self._memory_cache and not self.force_rebuild:
            return self._memory_cache[self.data_dir]
        if not self.data_dir or not os.path.isdir(self.data_dir):
            self._memory_cache[self.data_dir] = {}
            return {}

        sector_map = self.sector_master.load()
        csv_files = [
            os.path.join(self.data_dir, f)
            for f in self.EXPLICIT_FY_FILES
            if os.path.isfile(os.path.join(self.data_dir, f))
        ] or sorted(glob.glob(os.path.join(self.data_dir, "bhavcopy_combined_FY_*.csv")))
        if not csv_files:
            self._memory_cache[self.data_dir] = {}
            return {}

        master = None
        if self.use_parquet_cache and not self.force_rebuild and os.path.isfile(self.parquet_cache_path):
            try:
                master = pd.read_parquet(self.parquet_cache_path)
            except Exception:
                master = None

        if master is None:
            frames = []
            keep_cols = ["Symbol", "Sector", "Date", "PrevClose", "Open", "High", "Low", "Close", "AvgPrice", "Volume", "TurnoverLacs", "DelivPer"]
            for fpath in csv_files:
                try:
                    df = pd.read_csv(fpath, low_memory=False)
                    df.columns = [str(c).strip().upper() for c in df.columns]
                    df = df.rename(columns={k: v for k, v in self.COL_MAP.items() if k in df.columns})
                    df["Symbol"] = df["Symbol"].map(self.normalize_symbol)
                    df = df[df["Symbol"] != ""]
                    for col in keep_cols:
                        if col not in df.columns:
                            df[col] = np.nan if col != "Sector" else ""
                    frames.append(df[keep_cols])
                except Exception:
                    continue
            if not frames:
                self._memory_cache[self.data_dir] = {}
                return {}
            master = pd.concat(frames, ignore_index=True)
            master["Date"] = pd.to_datetime(master["Date"], format="mixed", errors="coerce")
            for nc in ["PrevClose", "Open", "High", "Low", "Close", "AvgPrice", "Volume", "TurnoverLacs", "DelivPer"]:
                master[nc] = pd.to_numeric(master[nc], errors="coerce")
            master["Sector"] = master["Symbol"].map(sector_map).fillna(master["Sector"]).fillna("NSE_EQUITY")
            master = master.dropna(subset=["Symbol", "Date", "Close"]).sort_values(["Symbol", "Date"]).drop_duplicates(subset=["Symbol", "Date"], keep="last")
            if self.use_parquet_cache:
                try:
                    master.to_parquet(self.parquet_cache_path, index=False)
                except Exception:
                    pass

        symbol_map: Dict[str, pd.DataFrame] = {}
        value_cols = [c for c in master.columns if c != "Symbol"]
        for sym, grp in master.groupby("Symbol", sort=False):
            symbol_map[str(sym)] = grp[value_cols].set_index("Date")
        self._memory_cache[self.data_dir] = symbol_map
        self.force_rebuild = False
        return symbol_map

    def get_available_symbols(self) -> List[str]:
        return sorted(self._build_index().keys())

    def load_symbol(self, symbol: str) -> pd.DataFrame:
        idx = self._build_index()
        df = idx.get(self.normalize_symbol(symbol))
        return df.copy() if df is not None else pd.DataFrame()
