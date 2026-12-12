import os
import smtplib
from email.message import EmailMessage
from typing import Dict, List
import pandas as pd
import requests
from rukomarscreener.classes.ConfigManager import ConfigManager


class AlertDispatcher:
    def __init__(self, config: ConfigManager):
        self.config = config
        self.bot_cfg = config.load_bot_config()
        self.tg_cfg = self.bot_cfg.get("telegram_alerts", {})
        self.em_cfg = self.bot_cfg.get("email_alerts", {})

    def _build_summary_text(self, df: pd.DataFrame, scan_label: str) -> str:
        bot_name = str(self.tg_cfg.get("bot_username", "@MMR_NSE_bot")).strip()
        lines = [
            f"{bot_name} ALERT: {scan_label}",
            f"Total Matches: {len(df)} NSE Equities",
            "-" * 42,
        ]
        for _, r in df.head(15).iterrows():
            lines.append(
                f"{r['Stock']} ({r.get('Sector', 'N/A')}) | LTP: {r['LTP']} ({r['%Chng']:+.2f}%) | "
                f"Vol: {r['VolRatio']}x | Score: {r['Score']} | {r['Matched_Signals']}"
            )
        return "\n".join(lines)

    def send_telegram(self, df: pd.DataFrame, excel_path: str, scan_label: str) -> bool:
        if not self.tg_cfg.get("enabled", False):
            return False
        bot_token = str(self.tg_cfg.get("bot_token", "")).strip()
        chat_id = str(self.tg_cfg.get("admin_chat_id", "")).strip()
        bot_name = str(self.tg_cfg.get("bot_username", "@MMR_NSE_bot")).strip()
        if not bot_token or not chat_id:
            return False

        summary = self._build_summary_text(df, scan_label)
        base_url = f"https://api.telegram.org/bot{bot_token}"
        try:
            requests.post(
                f"{base_url}/sendMessage",
                json={"chat_id": chat_id, "text": summary[:4000]},
                timeout=12,
            )
            if excel_path and os.path.isfile(excel_path):
                with open(excel_path, "rb") as f:
                    resp = requests.post(
                        f"{base_url}/sendDocument",
                        data={"chat_id": chat_id, "caption": f"{bot_name}: {scan_label}"[:1024]},
                        files={"document": (os.path.basename(excel_path), f)},
                        timeout=25,
                    )
                return resp.status_code == 200
        except Exception:
            pass
        return False

    def send_gmail(self, df: pd.DataFrame, excel_path: str, scan_label: str) -> bool:
        if not self.em_cfg.get("enabled", False):
            return False
        sender = str(self.em_cfg.get("smtp_email", "")).strip()
        app_pass = str(self.em_cfg.get("smtp_app_password", "")).strip()
        recipients = self.em_cfg.get("recipients", [sender])
        bot_name = str(self.tg_cfg.get("bot_username", "@MMR_NSE_bot")).strip()
        if not sender or not app_pass or not recipients:
            return False

        msg = EmailMessage()
        msg["Subject"] = f"[{bot_name}] {scan_label} — {len(df)} Matches"
        msg["From"] = sender
        msg["To"] = ", ".join(recipients)
        msg.set_content(self._build_summary_text(df, scan_label))

        if excel_path and os.path.isfile(excel_path):
            with open(excel_path, "rb") as f:
                file_data = f.read()
            msg.add_attachment(
                file_data,
                maintype="application",
                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=os.path.basename(excel_path),
            )

        try:
            with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=20) as smtp:
                smtp.login(sender, app_pass)
                smtp.send_message(msg)
            return True
        except Exception:
            return False

    def dispatch_all(self, rows: List[Dict], excel_path: str, scan_label: str):
        if not rows:
            return
        df = pd.DataFrame(rows).sort_values(by=["Score", "VolRatio", "%Chng"], ascending=False)
        self.send_telegram(df, excel_path, scan_label)
        self.send_gmail(df, excel_path, scan_label)
