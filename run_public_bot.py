#!/usr/bin/env python3
import os
import sys

ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from rukomarscreener.classes.bot.PublicTelegramServer import PublicTelegramServer

if __name__ == "__main__":
    server = PublicTelegramServer()
    server.start_polling()
