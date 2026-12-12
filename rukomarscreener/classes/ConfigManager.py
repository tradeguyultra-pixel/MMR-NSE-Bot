import configparser
import json
import os


class ConfigManager:
    def __init__(self, ini_path: str = None):
        self.root_dir = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        if ini_path is None:
            ini_path = os.path.join(self.root_dir, "rukomarscreener.ini")
        self.ini_path = ini_path
        self.config = configparser.ConfigParser()
        self.load()

    def load(self):
        if os.path.exists(self.ini_path):
            self.config.read(self.ini_path, encoding="utf-8")
        if "config" not in self.config:
            self.config["config"] = {}

    def get(self, key: str, fallback: str = "") -> str:
        return self.config["config"].get(key.lower(), fallback)

    def get_float(self, key: str, fallback: float = 0.0) -> float:
        try:
            return float(self.get(key, str(fallback)))
        except ValueError:
            return fallback

    def get_int(self, key: str, fallback: int = 0) -> int:
        try:
            return int(float(self.get(key, str(fallback))))
        except ValueError:
            return fallback

    def get_bool(self, key: str, fallback: bool = False) -> bool:
        val = self.get(key, "y" if fallback else "n").strip().lower()
        return val in ("y", "yes", "true", "1")

    def set_value(self, key: str, value: str):
        self.config["config"][key.lower()] = str(value)
        with open(self.ini_path, "w", encoding="utf-8") as f:
            self.config.write(f)

    def load_bot_config(self) -> dict:
        data = {}
        cfg_rel = self.get("botconfigfile", "bot_config.json")
        for path in [cfg_rel, os.path.join(self.root_dir, cfg_rel)]:
            if path and os.path.isfile(path):
                try:
                    with open(path, "r", encoding="utf-8") as f:
                        data = json.load(f)
                        break
                except Exception:
                    pass

        tg = data.setdefault("telegram_alerts", {})
        if not tg.get("bot_username"):
            tg["bot_username"] = "@MMR_NSE_bot"
        if os.environ.get("TG_BOT_TOKEN"):
            tg["bot_token"] = os.environ["TG_BOT_TOKEN"].strip()
            tg["enabled"] = True
        if os.environ.get("TG_BOT_USERNAME"):
            tg["bot_username"] = os.environ["TG_BOT_USERNAME"].strip()
        if os.environ.get("TG_ADMIN_CHAT_ID"):
            tg["admin_chat_id"] = os.environ["TG_ADMIN_CHAT_ID"].strip()

        em = data.setdefault("email_alerts", {})
        if os.environ.get("SMTP_EMAIL") and os.environ.get("SMTP_APP_PASSWORD"):
            em["enabled"] = True
            em["smtp_email"] = os.environ["SMTP_EMAIL"].strip()
            em["smtp_app_password"] = os.environ["SMTP_APP_PASSWORD"].strip()
            em["recipients"] = [em["smtp_email"]]

        return data

    def toggle_timeframe(self) -> str:
        current = self.get("duration", "1d").lower()
        if current == "1d":
            self.set_value("duration", "15m")
            self.set_value("period", "1mo")
            return "Intraday [Current (1mo, 15m)]"
        else:
            self.set_value("duration", "1d")
            self.set_value("period", "365d")
            return "Long-Term (Default) [Current (365d, 1d)]"
