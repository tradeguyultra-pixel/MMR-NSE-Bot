import argparse
import os
import platform
import sys
from typing import List
from rukomarscreener.classes.alerts.AlertDispatcher import AlertDispatcher
from rukomarscreener.classes.ConfigManager import ConfigManager
from rukomarscreener.classes.Fetcher import ScreenerFetcher
from rukomarscreener.classes.MenuOptions import (
    INDEX_MENU_GRID,
    PIPED_SUBMENU,
    PREDEFINED_PIPES,
    SCAN_CRITERIA,
    TOP_MENU_ITEMS,
    VERSION_STR,
)
from rukomarscreener.classes.ResultsManager import ResultsManager
from rukomarscreener.classes.screening.signals import SignalEvaluator


class RukomarCliRunner:
    def __init__(self):
        self.config = ConfigManager()
        self.fetcher = ScreenerFetcher(self.config)
        self.evaluator = SignalEvaluator()
        self.results_mgr = ResultsManager()
        self.dispatcher = AlertDispatcher(self.config)
        self.saved_custom_pipes: dict[str, tuple[str, list[str]]] = {}

    def print_banner(self):
        py_ver = platform.python_version()
        sys_plat = f"{platform.system().lower()}_{platform.machine().lower()}"
        upi = self.config.get("upiid", "rukomar@apl")
        print(f"UPI: {upi} | Bot: @MMR_NSE_bot (NO OTP) | Feed: Google + Yahoo Finance")
        print(f"Python {py_ver}, {sys_plat}: {sys.platform} | Rukomar Screener {VERSION_STR}")
        print(self.fetcher.fetchLiveIndicesBanner())

    def print_top_menu(self):
        duration = self.config.get("duration", "1d")
        period = self.config.get("period", "365d")
        mode_tag = f"[Current ({period}, {duration})]"
        print("  [+] Select a menu option:\n")
        for key, label in TOP_MENU_ITEMS:
            if not key:
                print()
                continue
            if key == "T":
                print(f"     {key} > {label} {mode_tag} user configuration")
            else:
                print(f"     {key} > {label}")
        print("\n    Enter your choice > (default is P > Piped Scanners)")

    def print_index_menu(self):
        print("  [+] Select a menu option:\n")
        for row in INDEX_MENU_GRID:
            line = "     "
            for k, lbl in row:
                cell = f"{k} > {lbl}"
                line += f"{cell:<48}"
            print(line.rstrip())
        print("\n    Enter your choice > (default is 12 > All NSE Equities)")

    def print_criteria_menu(self):
        print("  [+] Select a Criterion for Stock Screening:\n")
        print(f"     0 > {SCAN_CRITERIA['0']}")
        for i in range(1, 50, 2):
            left = f"{i} > {SCAN_CRITERIA[str(i)]}"
            right = f"{i+1} > {SCAN_CRITERIA[str(i+1)]}" if (i + 1) <= 49 else ""
            print(f"    {left:<76} {right}")
        print("\n     M > Back to the Top/Main menu | Z > Exit")
        print("\n    Enter your choice > (default is 9 > Volume gainers)")

    def print_piped_menu(self):
        print("  [+] Select a menu option:\n")
        for k, v in PIPED_SUBMENU.items():
            print(f"     {k} > {v}")
        print("\n     M > Back to the Top/Main menu")
        print("\n    Enter your choice > (default is 1 > Predefined Piped Scanners)")

    def print_predefined_pipes(self):
        for k, (lbl, _) in PREDEFINED_PIPES.items():
            print(f"     {k} > {lbl}")
        print("\n     M > Back to the Top/Main menu")
        print("\n    Enter your choice > (default is 1)")

    def run_scan(
        self,
        index_choice: str,
        crit_ids: List[str],
        label: str,
        custom_syms: str = "",
        sector_filter: str = "",
        send_alerts: bool = True,
    ):
        symbols = self.fetcher.fetchStockCodes(
            menu_choice=index_choice,
            custom_symbols=custom_syms,
            sector_filter=sector_filter,
        )
        print(f"\n  [+] Fetching Google Finance + Yahoo Finance quotes for {len(symbols)} symbols...")
        self.fetcher.prefetchLiveUniverse(symbols)

        matched = []
        for sym in symbols:
            df = self.fetcher.fetchStockData(sym)
            if df.empty:
                continue
            row = self.evaluator.evaluate_criteria_chain(sym, df, crit_ids, config=self.config)
            if row:
                matched.append(row)

        excel_path = self.results_mgr.display_and_save(matched, scan_label=label)
        if matched and excel_path and send_alerts:
            self.dispatcher.dispatch_all(matched, excel_path=excel_path, scan_label=label)

    def parse_args(self, argv: List[str]):
        parser = argparse.ArgumentParser(prog="rukomar-screener")
        parser.add_argument("-a", "--answerdefault", default="")
        parser.add_argument("-o", "--options", default="")
        parser.add_argument("-e", "--exit", action="store_true")
        parser.add_argument("--no-alert", action="store_true")
        return parser.parse_args(argv)

    def run(self, argv: List[str]):
        args = self.parse_args(argv)
        if args.options:
            parts = [p.strip().upper() for p in args.options.split(":")]
            if parts[0] == "P":
                pipe_id = parts[2] if len(parts) > 2 else "1"
                label, cids = PREDEFINED_PIPES.get(pipe_id, PREDEFINED_PIPES["1"])
                self.run_scan("12", cids, f"Piped Scanner #{pipe_id}: {label}", send_alerts=not args.no_alert)
            else:
                idx = parts[1] if len(parts) > 1 else "12"
                cid = parts[2] if len(parts) > 2 else "9"
                self.run_scan(idx, [cid], SCAN_CRITERIA.get(cid, f"Criterion {cid}"), send_alerts=not args.no_alert)
            return

        while True:
            self.print_banner()
            self.print_top_menu()
            choice = input("  [+] Select option: ").strip().upper() or "P"

            if choice == "Z":
                break
            elif choice == "T":
                print(f"  [+] Toggled to: {self.config.toggle_timeframe()}")
            elif choice == "Y":
                for k, v in self.config.config["config"].items():
                    print(f"      {k} = {v}")
            elif choice == "E":
                k = input("  [+] Enter config key: ").strip().lower()
                if k:
                    v = input(f"  [+] Enter new value for {k}: ").strip()
                    self.config.set_value(k, v)
                    self.fetcher = ScreenerFetcher(self.config)
            elif choice == "X":
                self.print_index_menu()
                idx_choice = input("  [+] Select universe [12]: ").strip().upper() or "12"
                if idx_choice in ("M", "Z"):
                    if idx_choice == "Z":
                        break
                    continue
                custom_syms = input("  [+] Comma-separated symbols: ").strip() if idx_choice == "0" else ""
                sector_filter = input("  [+] Sector keyword: ").strip() if idx_choice == "S" else ""

                self.print_criteria_menu()
                crit_choice = input("  [+] Select criterion [9]: ").strip().upper() or "9"
                if crit_choice in ("M", "Z"):
                    if crit_choice == "Z":
                        break
                    continue
                self.run_scan(
                    idx_choice,
                    [crit_choice],
                    SCAN_CRITERIA.get(crit_choice, f"Scan {crit_choice}"),
                    custom_syms=custom_syms,
                    sector_filter=sector_filter,
                    send_alerts=not args.no_alert,
                )
                if args.exit:
                    break
            elif choice == "P":
                self.print_piped_menu()
                p_sub = input("  [+] Select option [1]: ").strip().upper() or "1"
                if p_sub == "M":
                    continue
                if p_sub == "2":
                    raw_chain = input("  [+] Enter comma-separated criterion IDs (e.g. 9,31,23): ").strip()
                    cids = [c.strip() for c in raw_chain.split(",") if c.strip() in SCAN_CRITERIA]
                    if cids:
                        lbl = " | ".join(SCAN_CRITERIA[c] for c in cids)
                        self.saved_custom_pipes["1"] = (lbl, cids)
                        self.run_scan("12", cids, f"Custom Pipe: {lbl}", send_alerts=not args.no_alert)
                    continue
                if p_sub == "3":
                    if "1" in self.saved_custom_pipes:
                        lbl, cids = self.saved_custom_pipes["1"]
                        self.run_scan("12", cids, f"Saved Custom Pipe: {lbl}", send_alerts=not args.no_alert)
                    continue

                self.print_predefined_pipes()
                pipe_id = input("  [+] Select pipe ID [1]: ").strip().upper() or "1"
                if pipe_id == "M":
                    continue
                lbl, cids = PREDEFINED_PIPES.get(pipe_id, PREDEFINED_PIPES["1"])
                self.run_scan("12", cids, f"Piped Scanner #{pipe_id}: {lbl}", send_alerts=not args.no_alert)
                if args.exit:
                    break
