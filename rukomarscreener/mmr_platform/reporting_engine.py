"""
reporting_engine.py — Generates MMR_Scanner_Report.xlsx (11 styled tabs) & PDF Summary
Sheets:
  Dashboard, Buy Candidates, Watchlist, Avoid, Delivery Analysis, Sector Leaders,
  Block Deals, Bulk Deals, Insider Trades, Backtest Results, Data Quality
"""
from __future__ import annotations

from pathlib import Path
from typing import Dict
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


class MMRReportGenerator:
    REQUIRED_SHEETS = [
        "Dashboard",
        "Buy Candidates",
        "Watchlist",
        "Avoid",
        "Delivery Analysis",
        "Sector Leaders",
        "Block Deals",
        "Bulk Deals",
        "Insider Trades",
        "Backtest Results",
        "Data Quality",
    ]

    def generate_excel(self, sheets_data: Dict[str, pd.DataFrame], output_path: str = "results/MMR_Scanner_Report.xlsx") -> str:
        out = Path(output_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        with pd.ExcelWriter(out, engine="openpyxl") as writer:
            for name in self.REQUIRED_SHEETS:
                df = sheets_data.get(name)
                if df is None or df.empty:
                    df = pd.DataFrame({"Info": [f"No {name} records for current run"]})
                df.to_excel(writer, sheet_name=name[:31], index=False)

        wb = load_workbook(out)
        hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        thin = Side(border_style="thin", color="D9E1F2")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for ws in wb.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.fill = hdr_fill
                cell.font = hdr_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border
            for col in ws.columns:
                max_len = max((len(str(c.value or "")) for c in col), default=10)
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 38)
        wb.save(out)
        return str(out)
