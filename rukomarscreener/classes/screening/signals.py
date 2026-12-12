import numpy as np
import pandas as pd


class SignalEvaluator:
    @staticmethod
    def compute_rsi(series: pd.Series, period: int = 14) -> pd.Series:
        delta = series.diff()
        gain = delta.clip(lower=0).ewm(alpha=1 / period, adjust=False).mean()
        loss = (-delta.clip(upper=0)).ewm(alpha=1 / period, adjust=False).mean()
        rs = gain / loss.replace(0, np.nan)
        return 100 - (100 / (1 + rs))

    @staticmethod
    def compute_cci(df: pd.DataFrame, period: int = 20) -> pd.Series:
        tp = (df["High"] + df["Low"] + df["Close"]) / 3.0
        sma = tp.rolling(period).mean()
        mad = tp.rolling(period).apply(lambda x: np.mean(np.abs(x - np.mean(x))), raw=True)
        return (tp - sma) / (0.015 * mad.replace(0, np.nan))

    @staticmethod
    def compute_atr(df: pd.DataFrame, period: int = 14) -> pd.Series:
        high_low = df["High"] - df["Low"]
        high_close = (df["High"] - df["Close"].shift()).abs()
        low_close = (df["Low"] - df["Close"].shift()).abs()
        tr = pd.concat([high_low, high_close, low_close], axis=1).max(axis=1)
        return tr.rolling(period).mean()

    @staticmethod
    def compute_mfi(df: pd.DataFrame, period: int = 14) -> pd.Series:
        tp = (df["High"] + df["Low"] + df["Close"]) / 3.0
        mf = tp * df["Volume"]
        pos_mf = mf.where(tp > tp.shift(1), 0.0).rolling(period).sum()
        neg_mf = mf.where(tp < tp.shift(1), 0.0).rolling(period).sum()
        mfr = pos_mf / neg_mf.replace(0, np.nan)
        return 100 - (100 / (1 + mfr))

    def enrich(self, df: pd.DataFrame) -> pd.DataFrame:
        d = df.copy()
        d["SMA10"] = d["Close"].rolling(10).mean()
        d["SMA20"] = d["Close"].rolling(20).mean()
        d["SMA50"] = d["Close"].rolling(50).mean()
        d["SMA200"] = d["Close"].rolling(200).mean()
        d["EMA12"] = d["Close"].ewm(span=12, adjust=False).mean()
        d["EMA26"] = d["Close"].ewm(span=26, adjust=False).mean()
        d["MACD"] = d["EMA12"] - d["EMA26"]
        d["MACD_SIG"] = d["MACD"].ewm(span=9, adjust=False).mean()
        d["MACD_HIST"] = d["MACD"] - d["MACD_SIG"]
        d["VOL_SMA20"] = d["Volume"].rolling(20).mean()
        d["VOL_RATIO"] = d["Volume"] / d["VOL_SMA20"].replace(0, np.nan)
        d["RSI14"] = self.compute_rsi(d["Close"], 14)
        d["CCI20"] = self.compute_cci(d, 20)
        d["ATR14"] = self.compute_atr(d, 14)
        d["MFI14"] = self.compute_mfi(d, 14)
        d["RANGE"] = d["High"] - d["Low"]
        d["MIN_RANGE_4"] = d["RANGE"].rolling(4).min()
        d["HIGH_10"] = d["High"].rolling(10).max().shift(1)
        d["LOW_10"] = d["Low"].rolling(10).min().shift(1)
        d["HIGH_20"] = d["High"].rolling(20).max().shift(1)
        d["LOW_20"] = d["Low"].rolling(20).min().shift(1)
        d["HIGH_52W"] = d["High"].rolling(252, min_periods=20).max()
        d["LOW_52W"] = d["Low"].rolling(252, min_periods=20).min()
        d["MIN_VOL_20"] = d["Volume"].rolling(20).min()
        tp = (d["High"] + d["Low"] + d["Close"]) / 3.0
        d["VWAP_REF"] = (tp * d["Volume"]).rolling(20).sum() / d["Volume"].rolling(20).sum().replace(0, np.nan)
        return d

    def compute_score(self, d: pd.DataFrame) -> float:
        last = d.iloc[-1]
        ltp = float(last["Close"])
        sma20 = float(last["SMA20"]) if pd.notna(last["SMA20"]) else ltp
        sma50 = float(last["SMA50"]) if pd.notna(last["SMA50"]) else ltp
        sma200 = float(last["SMA200"]) if pd.notna(last["SMA200"]) else sma50
        vol_ratio = float(last["VOL_RATIO"]) if pd.notna(last["VOL_RATIO"]) else 1.0
        rsi = float(last["RSI14"]) if pd.notna(last["RSI14"]) else 50.0
        vwap_ref = float(last["VWAP_REF"]) if pd.notna(last["VWAP_REF"]) else ltp

        score = 0.0
        if ltp > sma20 > sma50 > sma200:
            score += 35.0
        elif ltp > sma50 > sma200:
            score += 25.0
        elif ltp > sma20:
            score += 15.0

        if len(d) >= 63:
            ret_3m = ((ltp - float(d.iloc[-63]["Close"])) / float(d.iloc[-63]["Close"])) * 100.0
            score += min(30.0, max(0.0, ret_3m))
        else:
            score += 12.0

        if vol_ratio >= 2.5:
            score += 20.0
        elif vol_ratio >= 1.5:
            score += 12.0
        if ltp > vwap_ref:
            score += 8.0
        if 55.0 <= rsi <= 75.0:
            score += 7.0

        return round(min(100.0, score), 1)

    def check_criterion(self, d: pd.DataFrame, crit_id: str, inst_score: float, config=None) -> tuple[bool, str]:
        last = d.iloc[-1]
        prev = d.iloc[-2]
        ltp = float(last["Close"])
        prev_close = float(prev["Close"])
        chg_pct = ((ltp - prev_close) / prev_close) * 100.0
        vol = float(last["Volume"])
        vol_ratio = float(last["VOL_RATIO"]) if pd.notna(last["VOL_RATIO"]) else 0.0
        rsi = float(last["RSI14"]) if pd.notna(last["RSI14"]) else 50.0
        cci = float(last["CCI20"]) if pd.notna(last["CCI20"]) else 0.0
        mfi = float(last["MFI14"]) if pd.notna(last["MFI14"]) else 50.0
        atr = float(last["ATR14"]) if pd.notna(last["ATR14"]) else 0.0
        sma20 = float(last["SMA20"]) if pd.notna(last["SMA20"]) else ltp
        sma50 = float(last["SMA50"]) if pd.notna(last["SMA50"]) else ltp
        sma200 = float(last["SMA200"]) if pd.notna(last["SMA200"]) else sma50
        high_10 = float(last["HIGH_10"]) if pd.notna(last["HIGH_10"]) else ltp
        low_10 = float(last["LOW_10"]) if pd.notna(last["LOW_10"]) else ltp
        high_20 = float(last["HIGH_20"]) if pd.notna(last["HIGH_20"]) else ltp
        low_20 = float(last["LOW_20"]) if pd.notna(last["LOW_20"]) else ltp
        high_52w = float(last["HIGH_52W"]) if pd.notna(last["HIGH_52W"]) else ltp
        low_52w = float(last["LOW_52W"]) if pd.notna(last["LOW_52W"]) else ltp
        vwap_ref = float(last["VWAP_REF"]) if pd.notna(last["VWAP_REF"]) else ltp
        vol_thresh = config.get_float("volumeratio", 2.5) if config else 2.5
        consol_pct = config.get_float("consolidationpercentage", 10.0) if config else 10.0

        range_20_pct = ((high_20 - low_20) / low_20 * 100.0) if low_20 > 0 else 999.0
        dist_52w = ((high_52w - ltp) / high_52w * 100.0) if high_52w > 0 else 999.0

        if crit_id == "0":
            return True, "Full Summary"
        elif crit_id in ("1", "2", "23", "32", "39"):
            return (ltp > high_20 and vol_ratio >= 1.2), "20D Breakout"
        elif crit_id == "3":
            return (range_20_pct <= consol_pct), f"VCP/Consolidating ({range_20_pct:.1f}%)"
        elif crit_id == "4":
            return (vol <= float(last["MIN_VOL_20"])), "Lowest 20D Vol"
        elif crit_id == "5":
            return (rsi <= 40 or rsi >= 65), f"RSI({rsi:.1f})"
        elif crit_id in ("6", "25"):
            is_engulf = prev_close < float(prev["Open"]) and ltp > float(last["Open"]) and ltp >= float(prev["Open"])
            return is_engulf, "Bullish Reversal"
        elif crit_id in ("7", "40", "41"):
            return (ltp > sma20 > sma50), "Chart Pattern/MA Support"
        elif crit_id == "8":
            return (cci <= -100 or cci >= 100), f"CCI({cci:.0f})"
        elif crit_id in ("9", "12", "29"):
            return (vol_ratio >= vol_thresh), f"Vol Gainer ({vol_ratio:.1f}x)"
        elif crit_id == "10":
            ret_3d = ((ltp - float(d.iloc[-4]["Close"])) / float(d.iloc[-4]["Close"])) * 100.0 if len(d) >= 4 else 0.0
            return (ret_3d >= 2.0 and chg_pct > 0), f"3D Gain ({ret_3d:.1f}%)"
        elif crit_id in ("11", "20", "28"):
            return (ltp > sma20 and float(last["Open"]) > prev_close), "Bullish Open/Trend"
        elif crit_id == "13":
            return (rsi > 55 and float(last["MACD"]) > float(last["MACD_SIG"])), "Bullish RSI+MACD"
        elif crit_id == "14":
            return bool(pd.notna(last["MIN_RANGE_4"]) and last["RANGE"] <= last["MIN_RANGE_4"]), "NR4 Daily"
        elif crit_id == "15":
            return (ltp <= low_52w * 1.005), "52W Low Breakdown"
        elif crit_id == "16":
            return (ltp < low_10), "10D Low Breakdown"
        elif crit_id == "17":
            return (ltp >= high_52w * 0.995), "52W High Breakout"
        elif crit_id == "18":
            return (ltp > high_10 and sma20 > sma50), "Aroon/Trend Cross"
        elif crit_id == "19":
            return (float(last["MACD_HIST"]) < 0 and float(prev["MACD_HIST"]) >= 0), "MACD Hist < 0"
        elif crit_id in ("24", "30"):
            return (ltp > sma20 and (ltp - float(last["Low"])) < 2.0 * atr), "ATR Trailing Bullish"
        elif crit_id == "27":
            return (float(last["RANGE"]) > 1.3 * atr and chg_pct > 0), "ATR Cross"
        elif crit_id == "31":
            return (rsi > 60 and mfi > 60 and cci > 100), "High Momentum (RSI/MFI/CCI)"
        elif crit_id == "33":
            return (inst_score >= 70.0), f"High Score ({inst_score})"
        elif crit_id == "34":
            return (ltp > vwap_ref and chg_pct > 0), "Close > VWAP"
        elif crit_id in ("35", "36", "37", "38", "45", "47"):
            return (ltp < sma20 < sma50 and rsi < 40), "Bearish / Short Setup"
        elif crit_id == "42":
            return (chg_pct >= 5.0), f"Super Gainer (+{chg_pct:.1f}%)"
        elif crit_id == "43":
            return (chg_pct <= -5.0), f"Super Loser ({chg_pct:.1f}%)"
        elif crit_id in ("44", "46"):
            return (ltp > sma20 > sma50 > sma200 and rsi > 55 and vol_ratio >= 1.3), "Strong Buy Stage-2"
        elif crit_id == "48":
            return (ltp > high_10), "10D High Breakout"
        elif crit_id == "49":
            return (dist_52w <= 5.0), f"Near 52W High ({dist_52w:.1f}%)"
        return True, f"Criterion {crit_id}"

    def evaluate_criteria_chain(self, symbol: str, df: pd.DataFrame, crit_ids: list[str], config=None) -> dict:
        if df is None or len(df) < 25:
            return {}

        min_price = config.get_float("minprice", 20.0) if config else 20.0
        max_price = config.get_float("maxprice", 50000.0) if config else 50000.0
        min_vol = config.get_int("minimumvolume", 10000) if config else 10000

        enriched = self.enrich(df)
        last = enriched.iloc[-1]
        prev = enriched.iloc[-2]
        ltp = float(last["Close"])
        vol = float(last["Volume"])
        turnover_lacs = (ltp * vol) / 100000.0

        if not (min_price <= ltp <= max_price) or vol < min_vol:
            return {}

        inst_score = self.compute_score(enriched)

        matched_labels = []
        for cid in crit_ids:
            ok, label = self.check_criterion(enriched, cid, inst_score=inst_score, config=config)
            if not ok:
                return {}
            matched_labels.append(label)

        chg_pct = ((ltp - float(prev["Close"])) / float(prev["Close"])) * 100.0
        vol_ratio = float(last["VOL_RATIO"]) if pd.notna(last["VOL_RATIO"]) else 0.0
        rsi = float(last["RSI14"]) if pd.notna(last["RSI14"]) else 50.0
        sector = str(last["Sector"]).strip() if ("Sector" in enriched.columns and pd.notna(last["Sector"])) else "NSE_EQUITY"

        return {
            "Stock": symbol,
            "Sector": sector,
            "Date": str(enriched.index[-1].date()),
            "LTP": round(ltp, 2),
            "%Chng": round(chg_pct, 2),
            "Turn(Lacs)": round(turnover_lacs, 1),
            "VolRatio": round(vol_ratio, 2),
            "RSI(14)": round(rsi, 1),
            "Score": inst_score,
            "Matched_Signals": " | ".join(dict.fromkeys(matched_labels)),
        }
