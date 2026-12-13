"""
streamlit_dashboard.py — Interactive MMR Scanner Platform Dashboard
Pages:
  1. Market Overview
  2. Scanner Results
  3. Sector Rotation
  4. Portfolio
  5. Backtesting
  6. AI Rankings
"""
import pandas as pd
import streamlit as st
from rukomarscreener.mmr_platform.platform_orchestrator import MMRPlatformOrchestrator

st.set_page_config(page_title="MMR Scanner Platform (@MMR_NSE_bot)", layout="wide")
st.title("MMR Scanner Platform — Independent NSE Research & AI Ranking Engine")
st.caption("Reference Engine: PKScreener (Untouched) | Data: master_bhavcopy.parquet + Yahoo/Google/NSE/BSE")

page = st.sidebar.radio(
    "Navigation",
    ["Market Overview", "Scanner Results", "Sector Rotation", "Portfolio", "Backtesting", "AI Rankings"],
)
replay_date = st.sidebar.text_input("Historical Replay Date (YYYY-MM-DD, optional)", value="")

orchestrator = MMRPlatformOrchestrator()
results = orchestrator.run_full_pipeline(as_of_date=replay_date.strip() or None, export_excel=True)

if page == "Market Overview":
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Ranked Equities", len(results["ranked"]))
    c2.metric("Buy Candidates", len(results["buy_candidates"]))
    c3.metric("Watchlist", len(results["watchlist"]))
    c4.metric("Backtest Win Rate", f"{results['backtest']['metrics']['Win Rate (%)']}%")
    st.subheader("Data Quality & Pipeline Health")
    st.json(results["quality"])

elif page == "Scanner Results":
    st.subheader("Multi-Scanner & Delivery Accumulation Matrix")
    st.dataframe(results["ranked"], use_container_width=True)

elif page == "Sector Rotation":
    st.subheader("Top 10 Rotating Sectors (Leading / Emerging / Weak)")
    st.dataframe(results["sector_rotation"]["top_10_sectors"], use_container_width=True)
    st.subheader("Top Ranked Stocks by Sector")
    st.json(results["sector_rotation"]["top_stocks_by_sector"])

elif page == "Portfolio":
    st.subheader("Portfolio Monitoring & Health Score")
    sample_holdings = pd.DataFrame(
        [
            {"SYMBOL": "HAL", "SECTOR": "Defense", "QTY": 10, "HOLDING_PRICE": 3800.0},
            {"SYMBOL": "HDFCBANK", "SECTOR": "Banking", "QTY": 25, "HOLDING_PRICE": 1610.0},
            {"SYMBOL": "TCS", "SECTOR": "IT", "QTY": 8, "HOLDING_PRICE": 3950.0},
        ]
    )
    latest_px = results["ranked"][["SYMBOL", "CLOSE_PRICE", "SECTOR"]] if not results["ranked"].empty else pd.DataFrame(columns=["SYMBOL", "CLOSE_PRICE", "SECTOR"])
    p_eval = orchestrator.portfolio.evaluate(sample_holdings, latest_px)
    st.metric("Portfolio Health Score", f"{p_eval['portfolio_health_score']} / 100")
    st.dataframe(p_eval["positions"], use_container_width=True)
    st.dataframe(p_eval["sector_exposure"], use_container_width=True)

elif page == "Backtesting":
    st.subheader("Zero-Leakage Historical Replay & Backtest Metrics")
    st.json(results["backtest"]["metrics"])
    st.dataframe(results["backtest"]["trades"], use_container_width=True)

elif page == "AI Rankings":
    st.subheader("AI Ranking Engine (0–100 Score: Strong Buy / Buy / Watch / Avoid)")
    st.dataframe(results["ranked"][["SYMBOL", "SECTOR", "CLOSE_PRICE", "DELIV_PER", "RSI_14", "AI_SCORE", "AI_RATING", "MATCHED_SCANNERS"]], use_container_width=True)
