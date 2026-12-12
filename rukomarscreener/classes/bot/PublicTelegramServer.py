import os
import time
from datetime import datetime
from typing import Dict, List
import pandas as pd
import requests
from rukomarscreener.classes.ConfigManager import ConfigManager
from rukomarscreener.classes.Fetcher import ScreenerFetcher
from rukomarscreener.classes.MenuOptions import PREDEFINED_PIPES, SCAN_CRITERIA
from rukomarscreener.classes.ResultsManager import ResultsManager
from rukomarscreener.classes.screening.signals import SignalEvaluator


class PublicTelegramServer:
    def __init__(self, config: ConfigManager = None):
        self.config = config or ConfigManager()
        self.bot_cfg = self.config.load_bot_config()
        self.tg_cfg = self.bot_cfg.get("telegram_alerts", {})
        self.bot_token = str(self.tg_cfg.get("bot_token", "")).strip()
        self.bot_username = str(self.tg_cfg.get("bot_username", "@MMR_NSE_bot")).strip()
        self.max_daily = int(self.tg_cfg.get("max_scans_per_user_per_day", 30))
        self.base_url = f"https://api.telegram.org/bot{self.bot_token}"

        self.fetcher = ScreenerFetcher(self.config)
        self.evaluator = SignalEvaluator()
        self.results_mgr = ResultsManager()
        self.offset = 0
        self.user_usage: Dict[str, int] = {}

    def _api_post(self, method: str, payload: dict, timeout: int = 15) -> dict:
        try:
            r = requests.post(f"{self.base_url}/{method}", json=payload, timeout=timeout)
            return r.json() if r.status_code == 200 else {}
        except Exception:
            return {}

    def verify_bot_identity(self) -> bool:
        try:
            r = requests.get(f"{self.base_url}/getMe", timeout=10)
            if r.status_code == 200 and r.json().get("ok"):
                uname = r.json()["result"].get("username", "")
                if uname:
                    self.bot_username = f"@{uname}"
                return True
        except Exception:
            pass
        return False

    def _send_message(self, chat_id: int | str, text: str, reply_markup: dict = None):
        payload = {
            "chat_id": chat_id,
            "text": text[:4000],
            "parse_mode": "HTML",
        }
        if reply_markup:
            payload["reply_markup"] = reply_markup
        self._api_post("sendMessage", payload)

    def _send_document(self, chat_id: int | str, file_path: str, caption: str):
        if not file_path or not os.path.isfile(file_path):
            return
        try:
            with open(file_path, "rb") as f:
                requests.post(
                    f"{self.base_url}/sendDocument",
                    data={"chat_id": chat_id, "caption": caption[:1024]},
                    files={"document": (os.path.basename(file_path), f)},
                    timeout=30,
                )
        except Exception as e:
            print(f"  [!] Failed sending document to {chat_id}: {e}")

    def _main_keyboard(self) -> dict:
        return {
            "inline_keyboard": [
                [
                    {"text": "Volume Gainers (X:12:9)", "callback_data": "SCAN:12:9"},
                    {"text": "20D Breakouts (X:12:1)", "callback_data": "SCAN:12:1"},
                ],
                [
                    {"text": "Stage-2 Uptrend (X:12:44)", "callback_data": "SCAN:12:44"},
                    {"text": "Near 52W High (X:12:49)", "callback_data": "SCAN:12:49"},
                ],
                [
                    {"text": "Pipe #1: Vol+Mom+Breakout+ATR", "callback_data": "PIPE:1"},
                ],
                [
                    {"text": "Pipe #14: Minervini VCP + MA", "callback_data": "PIPE:14"},
                ],
                [
                    {"text": "Banking Sector", "callback_data": "SECTOR:BANKING"},
                    {"text": "IT Sector", "callback_data": "SECTOR:SOFTWARE"},
                    {"text": "Pharma Sector", "callback_data": "SECTOR:PHARMA"},
                ],
                [
                    {"text": "All Sectors List", "callback_data": "HELP:SECTORS"},
                    {"text": "All 50 Scanners", "callback_data": "HELP:SCANS"},
                ],
            ]
        }

    def _check_rate_limit(self, chat_id: int | str) -> bool:
        today_key = f"{datetime.now().strftime('%Y-%m-%d')}:{chat_id}"
        count = self.user_usage.get(today_key, 0)
        if count >= self.max_daily:
            return False
        self.user_usage[today_key] = count + 1
        return True

    def _execute_and_reply(
        self,
        chat_id: int | str,
        user_name: str,
        crit_ids: List[str],
        label: str,
        custom_syms: str = "",
        sector_filter: str = "",
    ):
        if not self._check_rate_limit(chat_id):
            self._send_message(chat_id, f"Daily scan limit ({self.max_daily} scans/day) reached. Try again tomorrow.")
            return

        self._send_message(chat_id, f"<b>Running {label}</b>...\nFetching Google Finance + Yahoo Finance NSE quotes...")

        idx_choice = "0" if custom_syms else ("S" if sector_filter else "12")
        symbols = self.fetcher.fetchStockCodes(
            menu_choice=idx_choice,
            custom_symbols=custom_syms,
            sector_filter=sector_filter,
        )
        if not symbols:
            self._send_message(chat_id, f"No symbols found for <b>{label}</b>. Try <code>/sector</code> to see valid sector names.", reply_markup=self._main_keyboard())
            return

        self.fetcher.prefetchLiveUniverse(symbols)

        matched = []
        for sym in symbols:
            df = self.fetcher.fetchStockData(sym)
            if df.empty:
                continue
            row = self.evaluator.evaluate_criteria_chain(sym, df, crit_ids, config=self.config)
            if row:
                matched.append(row)

        if not matched:
            self._send_message(chat_id, f"No NSE stocks matched <b>{label}</b> right now.", reply_markup=self._main_keyboard())
            return

        df_res = pd.DataFrame(matched).sort_values(by=["Score", "VolRatio", "%Chng"], ascending=False)
        excel_path = self.results_mgr.display_and_save(matched, scan_label=label, silent=True)

        lines = [
            f"<b>{self.bot_username} — {label}</b>",
            f"Matched: <b>{len(df_res)}</b> / {len(symbols)} NSE Stocks | By: {user_name}",
            "----------------------------------------",
        ]
        for _, r in df_res.head(15).iterrows():
            lines.append(
                f"<b>{r['Stock']}</b> [{r.get('Sector', 'NSE')}] | LTP: <b>{r['LTP']}</b> ({r['%Chng']:+.2f}%) | "
                f"Vol: {r['VolRatio']}x | Score: <b>{r['Score']}</b>"
            )
        if len(df_res) > 15:
            lines.append(f"\n<i>Showing top 15 of {len(df_res)}. Full color-coded Excel Dashboard attached below.</i>")

        self._send_message(chat_id, "\n".join(lines), reply_markup=self._main_keyboard())
        self._send_document(chat_id, excel_path, f"{self.bot_username}: {label} ({len(df_res)} matches)")

    def handle_text(self, chat_id: int | str, user_name: str, text: str):
        cmd = text.strip()
        up = cmd.upper()

        if up in ("/START", "/HELP", "HI", "HELLO", "MENU"):
            welcome = (
                f"<b>Welcome to {self.bot_username} (Rukomar NSE Screener)</b>\n\n"
                "Public 24/7 NSE stock & sector screener (Google Finance + Yahoo Finance) — <b>No OTP required</b>.\n"
                "Tap any button below or send a command:\n"
                "• <code>/sector BANKING</code> — Screen any NSE sector (e.g. PHARMA, SOFTWARE, CHEMICALS, AUTOMOBILES, METALS)\n"
                "• <code>/sector BANKING 9</code> — Screen Banking stocks with Scanner #9 (Volume Gainers)\n"
                "• <code>/scan 9</code> — Run Scanner ID (0 to 49)\n"
                "• <code>/pipe 14</code> — Run Piped Scanner ID (1 to 37)\n"
                "• <code>/stock RELIANCE,TCS,ICICIBANK</code> — Live price, sector & technical score"
            )
            self._send_message(chat_id, welcome, reply_markup=self._main_keyboard())
        elif up.startswith("/SECTOR"):
            raw_arg = cmd[7:].strip()
            if not raw_arg:
                secs = self.fetcher.sector_master.get_all_sectors()
                self._send_message(
                    chat_id,
                    f"<b>Available NSE Sectors ({len(secs)}):</b>\n"
                    + "\n".join(f"• <code>{s}</code>" for s in secs[:35])
                    + "\n\nExample: <code>/sector PHARMA</code> or <code>/sector BANKING 1</code>",
                )
            else:
                tokens = raw_arg.split()
                cid = "0"
                if len(tokens) >= 2 and tokens[-1] in SCAN_CRITERIA:
                    cid = tokens[-1]
                    sec_kw = " ".join(tokens[:-1])
                else:
                    sec_kw = raw_arg
                crit_lbl = SCAN_CRITERIA.get(cid, "Full Summary")
                self._execute_and_reply(
                    chat_id,
                    user_name,
                    [cid],
                    f"Sector [{sec_kw.upper()}] — {crit_lbl}",
                    sector_filter=sec_kw,
                )
        elif up.startswith("/SCAN"):
            parts = up.split()
            cid = parts[1] if len(parts) > 1 and parts[1] in SCAN_CRITERIA else "9"
            self._execute_and_reply(chat_id, user_name, [cid], f"Scanner #{cid}: {SCAN_CRITERIA[cid]}")
        elif up.startswith("/PIPE"):
            parts = up.split()
            pid = parts[1] if len(parts) > 1 and parts[1] in PREDEFINED_PIPES else "1"
            lbl, cids = PREDEFINED_PIPES[pid]
            self._execute_and_reply(chat_id, user_name, cids, f"Pipe #{pid}: {lbl}")
        elif up.startswith("/STOCK"):
            syms = cmd[6:].strip().upper()
            if not syms:
                self._send_message(chat_id, "Usage: <code>/stock RELIANCE,TCS,HDFCBANK</code>")
            else:
                self._execute_and_reply(chat_id, user_name, ["0"], f"Stock Check: {syms}", custom_syms=syms)
        else:
            self._send_message(chat_id, "Select a scanner or sector from the menu below or send <code>/start</code>:", reply_markup=self._main_keyboard())

    def handle_callback(self, callback: dict):
        cb_id = callback.get("id")
        msg = callback.get("message", {})
        chat_id = msg.get("chat", {}).get("id")
        user_name = callback.get("from", {}).get("first_name", "Trader")
        data = callback.get("data", "")

        self._api_post("answerCallbackQuery", {"callback_query_id": cb_id})
        if not chat_id:
            return

        if data.startswith("SCAN:"):
            _, _, cid = data.split(":")
            self._execute_and_reply(chat_id, user_name, [cid], f"Scanner #{cid}: {SCAN_CRITERIA.get(cid, cid)}")
        elif data.startswith("PIPE:"):
            _, pid = data.split(":")
            lbl, cids = PREDEFINED_PIPES.get(pid, PREDEFINED_PIPES["1"])
            self._execute_and_reply(chat_id, user_name, cids, f"Pipe #{pid}: {lbl}")
        elif data.startswith("SECTOR:"):
            sec_kw = data.split(":", 1)[1]
            self._execute_and_reply(chat_id, user_name, ["0"], f"Sector [{sec_kw}] — Full Summary", sector_filter=sec_kw)
        elif data == "HELP:SECTORS":
            secs = self.fetcher.sector_master.get_all_sectors()
            self._send_message(
                chat_id,
                f"<b>NSE Sectors ({len(secs)} total):</b>\n"
                + "\n".join(f"• <code>/sector {s.split()[0]}</code> ({s})" for s in secs[:30]),
            )
        elif data == "HELP:SCANS":
            scan_lines = [f"<code>/scan {k}</code> — {v}" for k, v in list(SCAN_CRITERIA.items())[:35]]
            self._send_message(chat_id, "<b>Available Scanners (sample):</b>\n" + "\n".join(scan_lines))
        elif data == "HELP:PIPES":
            pipe_lines = [f"<code>/pipe {k}</code> — {v[0]}" for k, v in list(PREDEFINED_PIPES.items())[:25]]
            self._send_message(chat_id, "<b>Available Piped Scanners (1-25):</b>\n" + "\n".join(pipe_lines))

    def start_polling(self):
        if not self.bot_token:
            print("[!] Missing TG_BOT_TOKEN environment variable or bot_config.json token.")
            return
        token_ok = self.verify_bot_identity()
        self._api_post("deleteWebhook", {"drop_pending_updates": False})
        print("=" * 72)
        print(f"  {self.bot_username} PUBLIC BOT SERVER IS LIVE (GOOGLE + YAHOO + 2,340 SECTORS)")
        print(f"  BotFather Token Verified: {token_ok} | OTP Requirement: DISABLED")
        print("=" * 72)

        while True:
            try:
                resp = requests.get(
                    f"{self.base_url}/getUpdates",
                    params={"offset": self.offset, "timeout": 25},
                    timeout=35,
                )
                if resp.status_code != 200:
                    time.sleep(3)
                    continue

                updates = resp.json().get("result", [])
                for upd in updates:
                    self.offset = upd["update_id"] + 1
                    if "callback_query" in upd:
                        self.handle_callback(upd["callback_query"])
                    elif "message" in upd and "text" in upd["message"]:
                        m = upd["message"]
                        chat_id = m["chat"]["id"]
                        uname = m.get("from", {}).get("first_name", "Trader")
                        self.handle_text(chat_id, uname, m["text"])
            except KeyboardInterrupt:
                print(f"\nStopping {self.bot_username} server.")
                break
            except Exception as e:
                print(f"[!] Polling error: {e}")
                time.sleep(3)
