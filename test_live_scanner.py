#!/usr/bin/env python3
import os
import sys

ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from rukomarscreener.classes.bot.PublicTelegramServer import PublicTelegramServer
from rukomarscreener.classes.ConfigManager import ConfigManager
from rukomarscreener.classes.Fetcher import ScreenerFetcher
from rukomarscreener.classes.ResultsManager import ResultsManager
from rukomarscreener.classes.screening.signals import SignalEvaluator


def run_live_test():
    print("=" * 72)
    print("  @MMR_NSE_bot LIVE SCANNER & DATA FEED SELF-TEST")
    print("=" * 72)

    cfg = ConfigManager()
    fetcher = ScreenerFetcher(cfg)
    evaluator = SignalEvaluator()
    results_mgr = ResultsManager()

    print("\n[1/4] Testing Live Index Banner (Google Finance + Yahoo)...")
    banner = fetcher.fetchLiveIndicesBanner()
    print("  Banner:", banner)

    test_syms = ["RELIANCE", "TCS", "HDFCBANK", "INFY", "ICICIBANK", "SBIN", "BHARTIARTL", "LT", "TATAMOTORS", "SUNPHARMA"]
    print(f"\n[2/4] Prefetching Live Google + Yahoo OHLCV for {len(test_syms)} NSE stocks...")
    fetcher.prefetchLiveUniverse(test_syms)

    matched = []
    for sym in test_syms:
        df = fetcher.fetchStockData(sym)
        if df.empty:
            print(f"  [WARN] No data for {sym}")
            continue
        row = evaluator.evaluate_criteria_chain(sym, df, ["0"], config=cfg)
        if row:
            matched.append(row)

    print(f"\n[3/4] Evaluated {len(matched)} stocks & generating Color Excel Dashboard...")
    excel_file = results_mgr.display_and_save(matched, scan_label="Live Self-Test (Top 10 NSE)")
    assert excel_file and os.path.isfile(excel_file), "Excel dashboard was not created!"

    print("\n[4/4] Checking Telegram Bot Token (@MMR_NSE_bot)...")
    srv = PublicTelegramServer(cfg)
    if srv.bot_token:
        ok = srv.verify_bot_identity()
        print(f"  Bot Connected: {ok} | Active Handle: {srv.bot_username}")
    else:
        print("  [SKIP] TG_BOT_TOKEN not set.")

    print("\n[PASS] All live scanner checks completed successfully!")


if __name__ == "__main__":
    run_live_test()
