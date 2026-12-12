from datetime import datetime
from typing import List, Optional
import pandas as pd
from rukomarscreener.classes.ConfigManager import ConfigManager
from rukomarscreener.classes.GoogleYahooLiveClient import GoogleYahooLiveClient
from rukomarscreener.classes.LocalBhavcopyLoader import LocalBhavcopyLoader
from rukomarscreener.classes.SectorMaster import SectorMaster

NIFTY_50 = [
    "ADANIENT", "ADANIPORTS", "APOLLOHOSP", "ASIANPAINT", "AXISBANK",
    "BAJAJ-AUTO", "BAJFINANCE", "BAJAJFINSV", "BEL", "BHARTIARTL",
    "BPCL", "BRITANNIA", "CIPLA", "COALINDIA", "DRREDDY",
    "EICHERMOT", "ETERNAL", "GRASIM", "HCLTECH", "HDFCBANK",
    "HDFCLIFE", "HEROMOTOCO", "HINDALCO", "HINDUNILVR", "ICICIBANK",
    "INDUSINDBK", "INFY", "ITC", "JIOFIN", "JSWSTEEL",
    "KOTAKBANK", "LT", "M&M", "MARUTI", "NESTLEIND",
    "NTPC", "ONGC", "POWERGRID", "RELIANCE", "SBILIFE",
    "SBIN", "SHRIRAMFIN", "SUNPHARMA", "TATACONSUM", "TMPV",
    "TMCV", "TATASTEEL", "TCS", "TECHM", "TITAN", "TRENT", "ULTRACEMCO", "WIPRO"
]


class ScreenerFetcher:
    def __init__(self, config: Optional[ConfigManager] = None):
        self.config = config or ConfigManager()
        bhav_dir = self.config.get("localbhavcopydir", r"E:\bhav copy\FY_Combined\With_Sector")
        sect_file = self.config.get("sectsymbolfile", r"E:\bhav copy\FY_Combined\SECT _SYMBOL.xlsx")
        use_pq = self.config.get_bool("useparquetcache", True)
        self.sector_master = SectorMaster(excel_override_path=sect_file)
        self.local_loader = LocalBhavcopyLoader(
            data_dir=bhav_dir,
            sect_symbol_path=sect_file,
            use_parquet_cache=use_pq,
            sector_master=self.sector_master,
        )
        self.gy_client = GoogleYahooLiveClient(
            use_google_live=self.config.get_bool("usegooglefinancelive", True),
            sector_master=self.sector_master,
        )

    def fetchLiveIndicesBanner(self) -> str:
        return self.gy_client.fetch_live_indices_banner()

    def prefetchLiveUniverse(self, symbols: List[str]):
        self.gy_client.prefetch_universe(
            symbols,
            period=self.config.get("period", "365d"),
            duration=self.config.get("duration", "1d"),
        )

    def fetchStockCodes(
        self,
        menu_choice: str = "12",
        custom_symbols: str = "",
        sector_filter: str = "",
    ) -> List[str]:
        if menu_choice == "0" and custom_symbols:
            return [s.strip().upper() for s in custom_symbols.split(",") if s.strip()]
        if menu_choice == "S" and sector_filter:
            # Works in BOTH Cloud (embedded 2,340-symbol master) and Local Windows!
            sec_syms = self.sector_master.get_symbols_by_sector(sector_filter)
            return [s for s in sec_syms if s not in self.gy_client.DEAD_TICKERS]
        local_syms = self.local_loader.get_available_symbols()
        if menu_choice == "1":
            return [s for s in NIFTY_50 if s in set(local_syms)] if local_syms else NIFTY_50
        if local_syms:
            return [s for s in local_syms if s not in self.gy_client.DEAD_TICKERS]
        return NIFTY_50

    def fetchStockData(
        self,
        stockCode: str,
        period: Optional[str] = None,
        duration: Optional[str] = None,
    ) -> pd.DataFrame:
        duration = duration or self.config.get("duration", "1d")

        if self.config.get_bool("cachestockdata", fallback=True) and duration == "1d":
            local_df = self.local_loader.load_symbol(stockCode)
            if not local_df.empty:
                gf_q = self.gy_client._google_ltp_cache.get(stockCode.strip().upper())
                if gf_q and gf_q.get("Close", 0) > 0:
                    today_ts = pd.Timestamp(datetime.now().date())
                    last_idx = local_df.index[-1]
                    ltp = float(gf_q["Close"])
                    if today_ts > last_idx:
                        new_row = pd.DataFrame(
                            {
                                "Sector": [self.sector_master.get_sector(stockCode)],
                                "PrevClose": [gf_q.get("PrevClose", ltp)],
                                "Open": [ltp],
                                "High": [ltp],
                                "Low": [ltp],
                                "Close": [ltp],
                                "AvgPrice": [ltp],
                                "Volume": [local_df["Volume"].iloc[-1]],
                                "TurnoverLacs": [(ltp * local_df["Volume"].iloc[-1]) / 100000.0],
                                "DelivPer": [local_df["DelivPer"].iloc[-1] if "DelivPer" in local_df.columns else 0.0],
                            },
                            index=[today_ts],
                        )
                        local_df = pd.concat([local_df, new_row])
                    elif today_ts == last_idx:
                        local_df.loc[today_ts, "Close"] = ltp
                return local_df

        return self.gy_client.get_combined_ohlcv(stockCode)
