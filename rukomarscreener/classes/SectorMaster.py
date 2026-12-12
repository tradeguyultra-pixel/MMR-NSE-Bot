import os
from typing import Dict, List
import pandas as pd


class SectorMaster:
    """
    Loads the embedded 2,340+ NSE Equity -> Sector directory (nse_sector_master.tsv)
    and optionally merges E:\bhav copy\FY_Combined\SECT _SYMBOL.xlsx when running locally.
    Provides instant symbol->sector lookup and sector->symbols filtering for both
    Local Windows and 24/7 Cloud Hosting.
    """

    _sym_to_sec: Dict[str, str] = {}
    _loaded: bool = False

    def __init__(self, excel_override_path: str = ""):
        self.root_dir = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        self.tsv_path = os.path.join(self.root_dir, "rukomarscreener", "data", "nse_sector_master.tsv")
        self.excel_override_path = excel_override_path

    def load(self) -> Dict[str, str]:
        if self._loaded and self._sym_to_sec:
            return self._sym_to_sec

        mapping: Dict[str, str] = {}
        if os.path.isfile(self.tsv_path):
            df = pd.read_csv(self.tsv_path, sep="\t", dtype=str)
            for _, row in df.iterrows():
                sym = str(row.get("SYMBOL", "")).strip().upper()
                sec = str(row.get("Sector", "")).strip()
                if sym and sec and sec not in ("#FIELD!", "NAN", "NONE", "UNKNOWN"):
                    mapping[sym] = sec

        if self.excel_override_path and os.path.isfile(self.excel_override_path):
            try:
                xl = pd.ExcelFile(self.excel_override_path)
                for sheet in xl.sheet_names:
                    sdf = xl.parse(sheet)
                    if sdf is None or sdf.empty:
                        continue
                    sdf.columns = [str(c).strip().upper() for c in sdf.columns]
                    sym_col = next((c for c in sdf.columns if "SYMBOL" in c), sdf.columns[0])
                    sec_col = next((c for c in sdf.columns if "SECT" in c or "INDUST" in c), None)
                    if sec_col:
                        for _, row in sdf.iterrows():
                            sym = str(row.get(sym_col, "")).strip().upper().replace(".NS", "")
                            sec = str(row.get(sec_col, "")).strip()
                            if sym and sec and sec.upper() not in ("#FIELD!", "NAN", "NONE", "UNKNOWN"):
                                mapping[sym] = sec
            except Exception:
                pass

        SectorMaster._sym_to_sec = mapping
        SectorMaster._loaded = True
        return mapping

    def get_sector(self, symbol: str) -> str:
        clean = symbol.replace(".NS", "").strip().upper()
        return self.load().get(clean, "NSE_EQUITY")

    def get_all_sectors(self) -> List[str]:
        return sorted(set(self.load().values()))

    def get_symbols_by_sector(self, keyword: str) -> List[str]:
        q = keyword.strip().upper()
        if not q:
            return []
        return sorted([sym for sym, sec in self.load().items() if q in sec.upper()])
