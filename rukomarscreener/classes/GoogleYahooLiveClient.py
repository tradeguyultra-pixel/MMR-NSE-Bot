import logging
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from typing import Dict, List, Optional
import pandas as pd
import requests
import yfinance as yf
from rukomarscreener.classes.SectorMaster import SectorMaster

# Silence noisy yfinance 404 logs for delisted/migrated tickers
logging.getLogger("yfinance").setLevel(logging.CRITICAL)


class GoogleYahooLiveClient:
    HEADERS = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
        ),
        "Accept-Language": "en-US,en;q=0.9",
    }

    # Skip known delisted/suspended symbols on Yahoo Finance
    DEAD_TICKERS = {"ASHIKA", "EXCEL", "TATAMOTORS", "DEEPA", "DEEPAKNITRITE_OLD"}

    def __init__(self, use_google_live: bool = True, sector_master: Optional[SectorMaster] = None):
        self.use_google_live = use_google_live
        self.sector_master = sector_master or SectorMaster()
        self._google_ltp_cache: Dict[str, dict] = {}
        self._yahoo_hist_cache: Dict[str, pd.DataFrame] = {}

    def fetch_google_quote(self, gf_ticker: str) -> Optional[dict]:
        if not self.use_google_live:
            return None
        url = f"https://www.google.com/finance/quote/{gf_ticker}"
        try:
            resp = requests.get(url, headers=self.HEADERS, timeout=6)
            if resp.status_code != 200:
                return None
            html = resp.text
            m_price = re.search(r'data-last-price="([0-9.]+)"', html)
            m_prev = re.search(r'data-previous-close="([0-9.]+)"', html)
            if m_price:
                ltp = float(m_price.group(1))
                prev = float(m_prev.group(1)) if m_prev else ltp
                return {"Close": ltp, "PrevClose": prev}
        except Exception:
            pass
        return None

    def fetch_live_indices_banner(self) -> str:
        now_dt = datetime.now().strftime("%Y-%m-%d | %H:%M")
        nifty_str = f"NIFTY 50 (N/A | {now_dt})"
        sensex_str = f"SENSEX (N/A | {now_dt})"

        gf_nifty = self.fetch_google_quote("NIFTY_50:INDEXNSE")
        gf_sensex = self.fetch_google_quote("SENSEX:INDEXBOM")

        if gf_nifty and gf_nifty["Close"] > 0:
            c, p = gf_nifty["Close"], gf_nifty["PrevClose"]
            pct = ((c - p) / p * 100.0) if p else 0.0
            nifty_str = f"NIFTY 50 ({c:.2f} | {'+' if pct >= 0 else ''}{pct:.2f}% | {now_dt})"

        if gf_sensex and gf_sensex["Close"] > 0:
            c, p = gf_sensex["Close"], gf_sensex["PrevClose"]
            pct = ((c - p) / p * 100.0) if p else 0.0
            sensex_str = f"SENSEX ({c:.2f} | {'+' if pct >= 0 else ''}{pct:.2f}% | {now_dt})"

        if "N/A" in nifty_str or "N/A" in sensex_str:
            try:
                for idx_sym, label in [("^NSEI", "NIFTY 50"), ("^BSESN", "SENSEX")]:
                    df = yf.download(idx_sym, period="5d", interval="1d", progress=False, auto_adjust=False)
                    if df is not None and len(df) >= 2:
                        if isinstance(df.columns, pd.MultiIndex):
                            df.columns = df.columns.get_level_values(0)
                        c_now = float(df["Close"].iloc[-1])
                        c_prev = float(df["Close"].iloc[-2])
                        pct = ((c_now - c_prev) / c_prev) * 100.0
                        formatted = f"{label} ({c_now:.2f} | {'+' if pct >= 0 else ''}{pct:.2f}% | {now_dt})"
                        if label == "NIFTY 50" and "N/A" in nifty_str:
                            nifty_str = formatted
                        elif label == "SENSEX" and "N/A" in sensex_str:
                            sensex_str = formatted
            except Exception:
                pass

        return f"{nifty_str} | {sensex_str} [Google Finance + Yahoo]"

    def prefetch_universe(self, symbols: List[str], period: str = "365d", duration: str = "1d"):
        clean_syms = [
            s.replace(".NS", "").strip().upper()
            for s in symbols
            if s.strip() and s.replace(".NS", "").strip().upper() not in self.DEAD_TICKERS
        ]
        if not clean_syms:
            return

        # Batch in chunks of 120 so large sector/index lists don't time out
        for i in range(0, len(clean_syms), 120):
            batch = clean_syms[i : i + 120]
            yf_tickers = [f"{s}.NS" for s in batch]
            try:
                raw = yf.download(
                    yf_tickers,
                    period=period,
                    interval=duration,
                    group_by="ticker",
                    auto_adjust=False,
                    progress=False,
                    threads=True,
                )
                if raw is not None and not raw.empty:
                    if len(yf_tickers) == 1:
                        sym = batch[0]
                        sub = raw.copy()
                        if isinstance(sub.columns, pd.MultiIndex):
                            sub.columns = sub.columns.get_level_values(0)
                        req = ["Open", "High", "Low", "Close", "Volume"]
                        if all(c in sub.columns for c in req):
                            self._yahoo_hist_cache[sym] = sub[req].dropna()
                    else:
                        top_cols = set(raw.columns.get_level_values(0))
                        for sym in batch:
                            tk = f"{sym}.NS"
                            if tk in top_cols:
                                sub = raw[tk].dropna()
                                req = ["Open", "High", "Low", "Close", "Volume"]
                                if all(c in sub.columns for c in req) and not sub.empty:
                                    self._yahoo_hist_cache[sym] = sub[req].copy()
            except Exception:
                pass

        # Overlay Google Finance live LTP for symbols that returned valid Yahoo history (up to 150 symbols)
        live_targets = [s for s in clean_syms if s in self._yahoo_hist_cache][:150]
        if self.use_google_live and live_targets:
            with ThreadPoolExecutor(max_workers=12) as pool:
                future_map = {
                    pool.submit(self.fetch_google_quote, f"{sym}:NSE"): sym
                    for sym in live_targets
                }
                for fut in as_completed(future_map):
                    sym = future_map[fut]
                    q = fut.result()
                    if q and q.get("Close", 0) > 0:
                        self._google_ltp_cache[sym] = q

    def get_combined_ohlcv(self, symbol: str) -> pd.DataFrame:
        clean = symbol.replace(".NS", "").strip().upper()
        if clean in self.DEAD_TICKERS:
            return pd.DataFrame()

        df = self._yahoo_hist_cache.get(clean)
        if df is None or df.empty:
            try:
                ydf = yf.download(f"{clean}.NS", period="365d", interval="1d", progress=False, auto_adjust=False)
                if ydf is not None and not ydf.empty:
                    if isinstance(ydf.columns, pd.MultiIndex):
                        ydf.columns = ydf.columns.get_level_values(0)
                    df = ydf[["Open", "High", "Low", "Close", "Volume"]].dropna()
                    self._yahoo_hist_cache[clean] = df
            except Exception:
                return pd.DataFrame()

        if df is None or df.empty:
            return pd.DataFrame()

        out = df.copy()
        gf_q = self._google_ltp_cache.get(clean)
        if gf_q and gf_q.get("Close", 0) > 0:
            live_ltp = float(gf_q["Close"])
            last_idx = out.index[-1]
            out.loc[last_idx, "Close"] = live_ltp
            if live_ltp > float(out.loc[last_idx, "High"]):
                out.loc[last_idx, "High"] = live_ltp
            if live_ltp < float(out.loc[last_idx, "Low"]):
                out.loc[last_idx, "Low"] = live_ltp

        out["Sector"] = self.sector_master.get_sector(clean)
        out["DelivPer"] = 0.0
        out["TurnoverLacs"] = (out["Close"] * out["Volume"]) / 100000.0
        out["AvgPrice"] = (out["Open"] + out["High"] + out["Low"] + out["Close"]) / 4.0
        return out
