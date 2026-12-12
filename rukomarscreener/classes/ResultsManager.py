import os
from datetime import datetime
from typing import Dict, List
import pandas as pd
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from tabulate import tabulate


class ResultsManager:
    def __init__(self, output_dir: str = "results"):
        self.output_dir = output_dir
        os.makedirs(self.output_dir, exist_ok=True)
        self.last_results: List[Dict] = []

    def _style_excel_dashboard(self, out_file: str, df: pd.DataFrame, scan_label: str):
        from openpyxl import load_workbook

        wb = load_workbook(out_file)
        thin_side = Side(border_style="thin", color="D9E1F2")
        grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        navy_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        sub_navy_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
        green_row_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
        amber_row_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        kpi_card_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

        white_bold = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        body_font = Font(name="Calibri", size=10, color="111111")
        bold_body = Font(name="Calibri", size=10, bold=True, color="111111")

        ws_res = wb["Screener_Results"]
        ws_res.freeze_panes = "A2"
        ws_res.auto_filter.ref = ws_res.dimensions

        headers = [cell.value for cell in ws_res[1]]
        score_col_idx = headers.index("Score") + 1 if "Score" in headers else None
        chng_col_idx = headers.index("%Chng") + 1 if "%Chng" in headers else None
        vol_col_idx = headers.index("VolRatio") + 1 if "VolRatio" in headers else None

        for cell in ws_res[1]:
            cell.fill = navy_fill
            cell.font = white_bold
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = grid_border
        ws_res.row_dimensions[1].height = 24

        for r_idx in range(2, ws_res.max_row + 1):
            score_val = ws_res.cell(row=r_idx, column=score_col_idx).value if score_col_idx else 0
            row_fill = green_row_fill if (score_val and float(score_val) >= 75.0) else (
                amber_row_fill if (score_val and float(score_val) >= 55.0) else None
            )
            for c_idx in range(1, ws_res.max_column + 1):
                c = ws_res.cell(row=r_idx, column=c_idx)
                c.font = bold_body if c_idx == 1 else body_font
                c.border = grid_border
                if row_fill:
                    c.fill = row_fill

        for col_idx in [chng_col_idx, vol_col_idx, score_col_idx]:
            if col_idx and ws_res.max_row >= 3:
                col_let = get_column_letter(col_idx)
                rule = ColorScaleRule(
                    start_type="min", start_color="F8696B",
                    mid_type="percentile", mid_value=50, mid_color="FFEB84",
                    end_type="max", end_color="63BE7B",
                )
                ws_res.conditional_formatting.add(f"{col_let}2:{col_let}{ws_res.max_row}", rule)

        for col in ws_res.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws_res.column_dimensions[get_column_letter(col[0].column)].width = min(42, max(12, max_len + 3))

        ws_dash = wb.create_sheet(title="Executive_Dashboard", index=0)
        ws_dash.merge_cells("A1:J1")
        ws_dash["A1"] = f"@MMR_NSE_bot — LIVE GOOGLE & YAHOO FINANCE DASHBOARD ({scan_label})"
        ws_dash["A1"].fill = navy_fill
        ws_dash["A1"].font = title_font
        ws_dash["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_dash.row_dimensions[1].height = 30

        ws_dash.merge_cells("A2:J2")
        ws_dash["A2"] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S IST')} | Live Engine: Google Finance + Yahoo Finance"
        ws_dash["A2"].font = Font(name="Calibri", size=10, italic=True, color="333333")

        kpis = [
            ("Total Matches", len(df)),
            ("Avg Score", round(float(df["Score"].mean()), 1) if "Score" in df.columns else 0),
            ("Top Score", round(float(df["Score"].max()), 1) if "Score" in df.columns else 0),
            ("Avg Vol Ratio", round(float(df["VolRatio"].mean()), 2) if "VolRatio" in df.columns else 0),
            ("Total Turnover (Lacs)", round(float(df["Turn(Lacs)"].sum()), 1) if "Turn(Lacs)" in df.columns else 0),
        ]
        for idx, (k_lbl, k_val) in enumerate(kpis):
            col_start = idx * 2 + 1
            c_top = ws_dash.cell(row=4, column=col_start, value=k_lbl)
            c_bot = ws_dash.cell(row=5, column=col_start, value=k_val)
            c_top.fill = sub_navy_fill
            c_top.font = white_bold
            c_top.alignment = Alignment(horizontal="center")
            c_bot.fill = kpi_card_fill
            c_bot.font = Font(name="Calibri", size=13, bold=True, color="1F4E78")
            c_bot.alignment = Alignment(horizontal="center")
            c_top.border = grid_border
            c_bot.border = grid_border

        ws_dash["A7"] = "TOP 12 HIGH-CONVICTION STOCKS"
        ws_dash["A7"].font = Font(name="Calibri", size=11, bold=True, color="1F4E78")

        top12 = df.head(12)
        for c_i, h_name in enumerate(top12.columns, start=1):
            hc = ws_dash.cell(row=8, column=c_i, value=h_name)
            hc.fill = navy_fill
            hc.font = white_bold
            hc.border = grid_border

        for r_offset, (_, r_data) in enumerate(top12.iterrows(), start=9):
            s_val = float(r_data.get("Score", 0))
            r_fill = green_row_fill if s_val >= 75.0 else (amber_row_fill if s_val >= 55.0 else None)
            for c_i, val in enumerate(r_data.values, start=1):
                dc = ws_dash.cell(row=r_offset, column=c_i, value=val)
                dc.font = bold_body if c_i == 1 else body_font
                dc.border = grid_border
                if r_fill:
                    dc.fill = r_fill

        for col in ws_dash.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws_dash.column_dimensions[get_column_letter(col[0].column)].width = min(38, max(13, max_len + 3))

        wb.save(out_file)

    def display_and_save(self, rows: List[Dict], scan_label: str = "Scan", silent: bool = False) -> str:
        self.last_results = rows
        if not rows:
            if not silent:
                print("\n  [!] No stocks matched the selected criteria.")
            return ""

        df = pd.DataFrame(rows).sort_values(by=["Score", "VolRatio", "%Chng"], ascending=False)
        if not silent:
            print(f"\n  [+] @MMR_NSE_bot Results: {scan_label} ({len(df)} NSE Equities matched)")
            print(tabulate(df.head(50), headers="keys", tablefmt="grid", showindex=False))

        ts = datetime.now().strftime("%d%m%y_%H%M%S")
        out_file = os.path.join(self.output_dir, f"MMR_NSE_Bot_Dashboard_{ts}.xlsx")
        with pd.ExcelWriter(out_file, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Screener_Results", index=False)

        self._style_excel_dashboard(out_file, df, scan_label)
        if not silent:
            print(f"\n  [+] Saved Color-Coded Excel Dashboard: {out_file}")
        return out_file
