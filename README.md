# @MMR_NSE_bot — 24/7 Cloud NSE Sector & Stock Scanner Bot

Built for 24/7 cloud hosting (Render / Railway) and local Windows execution:
- **Embedded 2,340+ NSE Equity Sector Master (`rukomarscreener/data/nse_sector_master.tsv`)**: Every NSE stock is mapped to its exact sector (Banking Services, Pharmaceuticals, Software & IT Services, Chemicals, Automobiles & Auto Parts, etc.) both on Windows and in the Cloud.
- **New `/sector` Telegram Command + Inline Sector Menu**: Users can type `/sector BANKING` or `/sector PHARMA` or tap **Browse by Sector** directly inside `@MMR_NSE_bot`.
- **Clean Ticker List**: Removed delisted tickers (`TATAMOTORS`, `ASHIKA`, `EXCEL`) and added `TMPV` / `TMCV`.
- **Zero Hardcoded Secrets**: Reads `TG_BOT_TOKEN` from environment variables on Render/Railway.
