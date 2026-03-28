"""
PROJECT TRACKER — Powered by McFlow
Excel Project Tracking Tool with RAG Status
"""

import logging
import os
import threading
from pathlib import Path
from tkinter import (
    END, Frame, Label, StringVar,
    Text, Tk, Canvas, filedialog, ttk
)
import tkinter as tk

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("tracker")

# ── Color palette (same as ARGUS) ─────────────────────────────────────────────
C_BG_DEEP    = "#060D1A"
C_BG         = "#0A1628"
C_BG_CARD    = "#0F1F3A"
C_BORDER     = "#1A3A5C"
C_BORDER_LIT = "#1E5A8A"

C_CYAN       = "#00D4FF"
C_CYAN_DIM   = "#0099BB"
C_GREEN      = "#00E5A0"
C_AMBER      = "#FFB800"
C_RED        = "#FF4757"
C_PURPLE     = "#9B72CF"

C_TEXT       = "#E8F4FD"
C_TEXT_MID   = "#8BB8D4"
C_TEXT_DIM   = "#3D6A8A"
C_BTN_OFF    = "#0F2040"

RAG_GREEN  = "#00E5A0"
RAG_AMBER  = "#FFB800"
RAG_RED    = "#FF4757"


class ProjectTrackerApp:

    def __init__(self):
        self.root = Tk()
        self._processing = False
        self.path_input = StringVar()
        self.path_output = StringVar(value=str(Path.home() / "ProjectTracker_Output"))
        self._setup_window()
        self._setup_styles()
        self._build_ui()

    def _setup_window(self):
        self.root.title("PROJECT TRACKER — Powered by McFlow")
        self.root.geometry("1100x720")
        self.root.minsize(960, 640)
        self.root.configure(bg=C_BG_DEEP)
        self.root.resizable(True, True)

    def _setup_styles(self):
        s = ttk.Style()
        s.theme_use("default")
        s.configure(
            "Cyan.Horizontal.TProgressbar",
            troughcolor=C_BG_CARD,
            background=C_CYAN,
            thickness=3, borderwidth=0,
        )
        s.configure(
            "TRACKER.Vertical.TScrollbar",
            troughcolor=C_BG_DEEP,
            background=C_BORDER,
            borderwidth=0, arrowcolor=C_TEXT_DIM,
        )

    def _build_ui(self):
        self._build_sidebar()
        self._build_main_area()
        self._build_statusbar()

    # ── Sidebar ───────────────────────────────────────────────────────────────
    def _build_sidebar(self):
        self._sidebar = Frame(self.root, bg=C_BG, width=300)
        self._sidebar.pack(side="left", fill="y")
        self._sidebar.pack_propagate(False)
        Frame(self._sidebar, bg=C_BORDER, width=1).pack(side="right", fill="y")

        content = Frame(self._sidebar, bg=C_BG)
        content.pack(fill="both", expand=True, padx=0)

        # Logo
        logo_f = Frame(content, bg=C_BG, pady=20)
        logo_f.pack(fill="x", padx=20)
        eye = Canvas(logo_f, width=40, height=40, bg=C_BG, highlightthickness=0)
        eye.pack(side="left")
        self._draw_icon(eye)
        txt = Frame(logo_f, bg=C_BG)
        txt.pack(side="left", padx=(10, 0))
        Label(txt, text="PROJECT TRACKER", bg=C_BG, fg=C_TEXT,
              font=("Courier New", 13, "bold")).pack(anchor="w")
        Label(txt, text="powered by McFlow", bg=C_BG, fg=C_CYAN_DIM,
              font=("Courier New", 7)).pack(anchor="w")

        Frame(content, bg=C_BORDER, height=1).pack(fill="x", padx=20, pady=(0, 14))

        # Step 01 — Load file
        self._build_step_panel(content)

        Frame(content, bg=C_BORDER, height=1).pack(fill="x", padx=20, pady=(10, 14))

        # Output folder
        out_f = Frame(content, bg=C_BG)
        out_f.pack(fill="x", padx=20)
        Label(out_f, text="OUTPUT FOLDER", bg=C_BG, fg=C_TEXT_DIM,
              font=("Courier New", 7)).pack(anchor="w")
        row = Frame(out_f, bg=C_BG)
        row.pack(fill="x", pady=(4, 0))
        self._out_entry = tk.Entry(row, textvariable=self.path_output,
                                   bg=C_BG_CARD, fg=C_TEXT_MID,
                                   insertbackground=C_CYAN,
                                   relief="flat", font=("Courier New", 7))
        self._out_entry.pack(side="left", fill="x", expand=True)
        tk.Button(row, text="...", bg=C_BG_CARD, fg=C_CYAN,
                  relief="flat", font=("Courier New", 8),
                  command=self._browse_output, cursor="hand2").pack(side="left", padx=(4, 0))

        # Bottom buttons
        Frame(content, bg=C_BG).pack(fill="y", expand=True)
        bottom = Frame(content, bg=C_BG, pady=16)
        bottom.pack(fill="x", padx=20)
        tk.Button(bottom, text="⟳  RESET", bg=C_BG, fg=C_RED,
                  relief="flat", font=("Courier New", 8),
                  command=self._reset, cursor="hand2").pack(side="right")

        Label(content, text="v1.0.0  ·  Wave 1", bg=C_BG, fg=C_TEXT_DIM,
              font=("Courier New", 7)).pack(pady=(0, 10))

    def _draw_icon(self, canvas):
        canvas.create_rectangle(8, 8, 32, 32, outline=C_CYAN, width=1)
        canvas.create_rectangle(12, 14, 22, 26, fill=C_CYAN, outline="")
        canvas.create_rectangle(24, 14, 30, 18, fill=C_GREEN, outline="")
        canvas.create_rectangle(24, 20, 30, 24, fill=C_AMBER, outline="")
        canvas.create_rectangle(24, 26, 30, 30, fill=C_RED, outline="")

    def _build_step_panel(self, parent):
        panel = Frame(parent, bg=C_BG)
        panel.pack(fill="x", padx=20)

        header = Frame(panel, bg=C_BG)
        header.pack(fill="x")
        Label(header, text="01", bg=C_BG, fg=C_CYAN,
              font=("Courier New", 18, "bold")).pack(side="left")
        info = Frame(header, bg=C_BG)
        info.pack(side="left", padx=(10, 0))
        Label(info, text="PROJECT DATA", bg=C_BG, fg=C_TEXT,
              font=("Courier New", 9, "bold")).pack(anchor="w")
        Label(info, text="Load · analyse · generate RAG report",
              bg=C_BG, fg=C_TEXT_DIM, font=("Courier New", 7)).pack(anchor="w")

        # File input
        file_row = Frame(panel, bg=C_BG)
        file_row.pack(fill="x", pady=(10, 0))
        self._file_entry = tk.Entry(file_row, textvariable=self.path_input,
                                    bg=C_BG_CARD, fg=C_TEXT_MID,
                                    insertbackground=C_CYAN,
                                    relief="flat", font=("Courier New", 7))
        self._file_entry.pack(side="left", fill="x", expand=True)
        tk.Button(file_row, text="LOAD", bg=C_BG_CARD, fg=C_CYAN,
                  relief="flat", font=("Courier New", 8),
                  command=self._browse_input, cursor="hand2").pack(side="left", padx=(6, 0))

        # Progress bar
        self._pb = ttk.Progressbar(panel, style="Cyan.Horizontal.TProgressbar",
                                    mode="indeterminate", length=260)
        self._pb.pack(fill="x", pady=(8, 0))

        # Process button
        self._btn = tk.Button(panel, text="▶  PROCESS  [ ANALYSE & EXPORT ]",
                               bg=C_BTN_OFF, fg=C_CYAN,
                               relief="flat", font=("Courier New", 9, "bold"),
                               pady=10, command=self._run_analysis, cursor="hand2")
        self._btn.pack(fill="x", pady=(8, 0))

    # ── Main area ─────────────────────────────────────────────────────────────
    def _build_main_area(self):
        main = Frame(self.root, bg=C_BG_DEEP)
        main.pack(side="left", fill="both", expand=True)

        # Metrics bar
        metrics_bar = Frame(main, bg=C_BG, height=50)
        metrics_bar.pack(fill="x")
        metrics_bar.pack_propagate(False)
        Frame(metrics_bar, bg=C_BORDER, height=1).pack(fill="x", side="bottom")

        inner = Frame(metrics_bar, bg=C_BG)
        inner.pack(fill="both", expand=True, padx=20)

        self._metrics = {}
        for key, label, color in [
            ("total",   "PROJECTS",   C_CYAN),
            ("green",   "ON TRACK",   C_GREEN),
            ("amber",   "AT RISK",    C_AMBER),
            ("red",     "OVER BUDGET",C_RED),
            ("savings", "TOTAL MARGIN", C_PURPLE),
        ]:
            col = Frame(inner, bg=C_BG)
            col.pack(side="left", padx=20)
            val_label = Label(col, text="---", bg=C_BG, fg=color,
                              font=("Courier New", 16, "bold"))
            val_label.pack()
            Label(col, text=label, bg=C_BG, fg=C_TEXT_DIM,
                  font=("Courier New", 7)).pack()
            self._metrics[key] = val_label

        # Header
        hdr = Frame(main, bg=C_BG_DEEP)
        hdr.pack(fill="x", padx=20, pady=(14, 6))
        Label(hdr, text="SYSTEM LOG", bg=C_BG_DEEP, fg=C_TEXT_DIM,
              font=("Courier New", 8)).pack(side="left")

        # Terminal
        term_frame = Frame(main, bg=C_BG_CARD)
        term_frame.pack(fill="both", expand=True, padx=20, pady=(0, 10))

        # Terminal title bar
        title_bar = Frame(term_frame, bg="#0D1B2E", pady=6)
        title_bar.pack(fill="x")
        for col, _ in [("#FF5F57",""), ("#FEBC2E",""), ("#28C840","")]:
            Canvas(title_bar, width=12, height=12, bg="#0D1B2E",
                   highlightthickness=0).pack(side="left", padx=(8,2))
        Label(title_bar, text="tracker — process monitor", bg="#0D1B2E",
              fg=C_TEXT_DIM, font=("Courier New", 8)).pack(side="left", padx=10)

        # Scrolled text
        txt_frame = Frame(term_frame, bg=C_BG_CARD)
        txt_frame.pack(fill="both", expand=True, padx=2, pady=2)

        scrollbar = ttk.Scrollbar(txt_frame, style="TRACKER.Vertical.TScrollbar")
        scrollbar.pack(side="right", fill="y")

        self._log = Text(txt_frame, bg=C_BG_CARD, fg=C_GREEN,
                         font=("Courier New", 9), relief="flat",
                         state="disabled", wrap="word",
                         yscrollcommand=scrollbar.set,
                         insertbackground=C_CYAN, padx=12, pady=10)
        self._log.pack(fill="both", expand=True)
        scrollbar.config(command=self._log.yview)

        # Configure text tags
        self._log.tag_config("cyan",   foreground=C_CYAN)
        self._log.tag_config("green",  foreground=C_GREEN)
        self._log.tag_config("amber",  foreground=C_AMBER)
        self._log.tag_config("red",    foreground=C_RED)
        self._log.tag_config("dim",    foreground=C_TEXT_DIM)
        self._log.tag_config("white",  foreground=C_TEXT)
        self._log.tag_config("purple", foreground=C_PURPLE)

        self._log_line("tracker@mcflow:~$ system reset  ·  ready for new session", "dim")

    def _build_statusbar(self):
        bar = Frame(self.root, bg=C_BG, height=24)
        bar.pack(fill="x", side="bottom")
        bar.pack_propagate(False)
        Frame(bar, bg=C_BORDER, height=1).pack(fill="x", side="top")
        self._status_var = StringVar(value="IDLE")
        Label(bar, textvariable=self._status_var, bg=C_BG, fg=C_TEXT_DIM,
              font=("Courier New", 7)).pack(side="right", padx=16)

    # ── Actions ───────────────────────────────────────────────────────────────
    def _browse_input(self):
        path = filedialog.askopenfilename(
            title="Select Project Data File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if path:
            self.path_input.set(path)
            self._log_line(f"  ✓ File loaded: {Path(path).name}", "cyan")

    def _browse_output(self):
        path = filedialog.askdirectory(title="Select Output Folder")
        if path:
            self.path_output.set(path)

    def _reset(self):
        self.path_input.set("")
        self._processing = False
        self._pb.stop()
        self._btn.config(bg=C_BTN_OFF, fg=C_CYAN,
                         text="▶  PROCESS  [ ANALYSE & EXPORT ]")
        for key in self._metrics:
            self._metrics[key].config(text="---")
        self._status_var.set("IDLE")
        self._log.config(state="normal")
        self._log.delete("1.0", END)
        self._log.config(state="disabled")
        self._log_line("tracker@mcflow:~$ system reset  ·  ready for new session", "dim")

    def _run_analysis(self):
        if self._processing:
            return
        if not self.path_input.get():
            self._log_line("  ✗ No file selected. Please load a project Excel file.", "red")
            return
        self._processing = True
        self._pb.start(12)
        self._btn.config(bg=C_BG_CARD, fg=C_TEXT_DIM, text="⏳  PROCESSING...")
        self._status_var.set("PROCESSING")
        threading.Thread(target=self._analyse, daemon=True).start()

    def _analyse(self):
        try:
            self._log_line("\n  ── STARTING ANALYSIS ──────────────────────────", "cyan")
            self._log_line(f"  → Reading file: {Path(self.path_input.get()).name}", "white")

            df = self._load_data(self.path_input.get())
            if df is None:
                return

            self._log_line(f"  ✓ {len(df)} projects loaded", "green")
            self._log_line("  → Calculating margins and RAG status...", "white")

            df = self._calculate_rag(df)
            self._log_line("  ✓ RAG status assigned", "green")

            # Summary
            total  = len(df)
            green  = len(df[df["RAG"] == "GREEN"])
            amber  = len(df[df["RAG"] == "AMBER"])
            red    = len(df[df["RAG"] == "RED"])
            margin = df["Margin_EUR"].sum()

            self._log_line(f"\n  ── PROJECT SUMMARY ────────────────────────────", "cyan")
            self._log_line(f"  Total projects   : {total}", "white")
            self._log_line(f"  ✓ On track (GREEN): {green}", "green")
            self._log_line(f"  ⚠ At risk  (AMBER): {amber}", "amber")
            self._log_line(f"  ✗ Over budget (RED): {red}", "red")
            self._log_line(f"  Total margin     : €{margin:,.0f}", "purple")

            self._log_line("\n  ── PROJECT DETAIL ─────────────────────────────", "cyan")
            for _, row in df.iterrows():
                color = "green" if row["RAG"] == "GREEN" else ("amber" if row["RAG"] == "AMBER" else "red")
                symbol = "✓" if row["RAG"] == "GREEN" else ("⚠" if row["RAG"] == "AMBER" else "✗")
                self._log_line(
                    f"  {symbol} {str(row.get('Project',''))[:28]:<28} "
                    f"Budget: €{row.get('Budget_EUR',0):>7,.0f}  "
                    f"Spent: €{row.get('Spent_EUR',0):>7,.0f}  "
                    f"Margin: €{row.get('Margin_EUR',0):>7,.0f}  "
                    f"[{row['RAG']}]",
                    color
                )

            # Export
            self._log_line("\n  → Exporting RAG report to Excel...", "white")
            out_path = self._export(df)
            self._log_line(f"  ✓ Report saved: {out_path}", "green")
            self._log_line("\n  ── ANALYSIS COMPLETE ───────────────────────────", "cyan")

            # Update metrics
            self.root.after(0, lambda: self._update_metrics(total, green, amber, red, margin))
            self.root.after(0, lambda: self._btn.config(
                bg="#0A2818", fg=C_GREEN, text="✓  COMPLETE — REPORT EXPORTED"))

        except Exception as e:
            self._log_line(f"  ✗ Error: {e}", "red")
            logger.exception(e)
            self.root.after(0, lambda: self._btn.config(
                bg=C_BTN_OFF, fg=C_CYAN, text="▶  PROCESS  [ ANALYSE & EXPORT ]"))
        finally:
            self._processing = False
            self.root.after(0, self._pb.stop)
            self.root.after(0, lambda: self._status_var.set("IDLE"))

    def _load_data(self, path):
        try:
            df = pd.read_excel(path)
            df.columns = [str(c).strip() for c in df.columns]

            # Auto-detect columns (flexible mapping)
            col_map = {}
            for col in df.columns:
                cl = col.lower().strip()
                if any(k in cl for k in ["project", "job", "name", "task"]):
                    col_map["Project"] = col
                elif any(k in cl for k in ["budget", "value", "contract", "price"]):
                    col_map["Budget_EUR"] = col
                elif any(k in cl for k in ["spent", "cost", "actual", "used", "days worked", "worked"]):
                    col_map["Spent_EUR"] = col
                elif any(k in cl for k in ["specialist", "assigned", "resource", "person"]):
                    col_map["Specialist"] = col
                elif any(k in cl for k in ["budget days", "allowed", "planned days", "days budget"]):
                    col_map["Days_Budget"] = col
                elif any(k in cl for k in ["days worked", "actual days", "days spent"]):
                    if "Spent_EUR" not in col_map:
                        col_map["Days_Worked"] = col

            if not col_map:
                self._log_line("  ✗ Could not detect columns. Using first columns as fallback.", "amber")
                df.columns = ["Project"] + list(df.columns[1:])
                col_map["Project"] = "Project"

            # Rename detected columns
            rename = {v: k for k, v in col_map.items()}
            df = df.rename(columns=rename)

            # Ensure required columns exist
            for c in ["Budget_EUR", "Spent_EUR"]:
                if c not in df.columns:
                    df[c] = 0

            if "Project" not in df.columns:
                df["Project"] = [f"Project {i+1}" for i in range(len(df))]

            df["Budget_EUR"] = pd.to_numeric(df["Budget_EUR"], errors="coerce").fillna(0)
            df["Spent_EUR"]  = pd.to_numeric(df["Spent_EUR"],  errors="coerce").fillna(0)

            return df

        except Exception as e:
            self._log_line(f"  ✗ Failed to read file: {e}", "red")
            return None

    def _calculate_rag(self, df):
        df = df.copy()
        df["Margin_EUR"]   = df["Budget_EUR"] - df["Spent_EUR"]
        df["Margin_Pct"]   = df.apply(
            lambda r: (r["Margin_EUR"] / r["Budget_EUR"] * 100) if r["Budget_EUR"] > 0 else 0,
            axis=1
        )
        df["Spend_Pct"]    = df.apply(
            lambda r: (r["Spent_EUR"] / r["Budget_EUR"] * 100) if r["Budget_EUR"] > 0 else 0,
            axis=1
        )

        def rag(row):
            pct = row["Spend_Pct"]
            if pct <= 85:
                return "GREEN"
            elif pct <= 100:
                return "AMBER"
            else:
                return "RED"

        df["RAG"] = df.apply(rag, axis=1)
        return df

    def _export(self, df):
        out_dir = Path(self.path_output.get())
        out_dir.mkdir(parents=True, exist_ok=True)
        out_path = out_dir / "ProjectTracker_RAG_Report.xlsx"

        wb = Workbook()
        ws = wb.active
        ws.title = "RAG Report"

        # Colors
        HDR_FILL  = PatternFill("solid", fgColor="0A1628")
        GREEN_FILL = PatternFill("solid", fgColor="0A2818")
        AMBER_FILL = PatternFill("solid", fgColor="1A1200")
        RED_FILL   = PatternFill("solid", fgColor="1A0A0A")
        GREY_FILL  = PatternFill("solid", fgColor="0F1F3A")

        thin = Side(style="thin", color="1A3A5C")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        # Title row
        ws.merge_cells("A1:H1")
        title_cell = ws["A1"]
        title_cell.value = "PROJECT TRACKER — RAG STATUS REPORT"
        title_cell.font = Font(name="Courier New", bold=True, size=13, color="00D4FF")
        title_cell.fill = PatternFill("solid", fgColor="060D1A")
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 32

        # Headers
        headers = ["Project", "Specialist", "Budget (€)", "Spent (€)",
                   "Margin (€)", "Margin %", "Spend %", "RAG STATUS"]
        header_cols = ["Project", "Specialist", "Budget_EUR", "Spent_EUR",
                       "Margin_EUR", "Margin_Pct", "Spend_Pct", "RAG"]

        for col_idx, (h, _) in enumerate(zip(headers, header_cols), 1):
            cell = ws.cell(row=2, column=col_idx, value=h)
            cell.font = Font(name="Courier New", bold=True, size=9, color="8BB8D4")
            cell.fill = HDR_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        ws.row_dimensions[2].height = 22

        # Data rows
        for row_idx, (_, row) in enumerate(df.iterrows(), 3):
            rag = row.get("RAG", "GREEN")
            fill = GREEN_FILL if rag == "GREEN" else (AMBER_FILL if rag == "AMBER" else RED_FILL)
            rag_color = "00E5A0" if rag == "GREEN" else ("FFB800" if rag == "AMBER" else "FF4757")
            symbol = "✓" if rag == "GREEN" else ("⚠" if rag == "AMBER" else "✗")

            values = [
                row.get("Project", ""),
                row.get("Specialist", "N/A"),
                row.get("Budget_EUR", 0),
                row.get("Spent_EUR", 0),
                row.get("Margin_EUR", 0),
                row.get("Margin_Pct", 0),
                row.get("Spend_Pct", 0),
                f"{symbol}  {rag}",
            ]

            for col_idx, val in enumerate(values, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.fill = fill if col_idx == 8 else GREY_FILL
                cell.border = border
                cell.font = Font(name="Courier New", size=9,
                                  color=rag_color if col_idx == 8 else "E8F4FD")
                cell.alignment = Alignment(horizontal="center" if col_idx in [2,8] else "left",
                                            vertical="center")
                if col_idx in [3, 4, 5]:
                    cell.number_format = '€#,##0'
                if col_idx in [6, 7]:
                    cell.number_format = '0.0"%"'

            ws.row_dimensions[row_idx].height = 20

        # Summary row
        summary_row = len(df) + 4
        ws.merge_cells(f"A{summary_row}:B{summary_row}")
        ws.cell(row=summary_row, column=1, value="TOTAL / SUMMARY").font = \
            Font(name="Courier New", bold=True, size=9, color="00D4FF")
        ws.cell(row=summary_row, column=1).fill = HDR_FILL

        total_budget = df["Budget_EUR"].sum()
        total_spent  = df["Spent_EUR"].sum()
        total_margin = df["Margin_EUR"].sum()
        total_margin_pct = (total_margin / total_budget * 100) if total_budget > 0 else 0

        for col_idx, val in enumerate([total_budget, total_spent, total_margin,
                                        total_margin_pct, "", ""], 3):
            cell = ws.cell(row=summary_row, column=col_idx, value=val if val != "" else None)
            cell.fill = HDR_FILL
            cell.font = Font(name="Courier New", bold=True, size=9, color="00D4FF")
            cell.alignment = Alignment(horizontal="left")
            cell.border = border
            if col_idx in [3, 4, 5]:
                cell.number_format = '€#,##0'
            if col_idx == 6:
                cell.number_format = '0.0"%"'

        # Column widths
        widths = [30, 18, 14, 14, 14, 12, 12, 18]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

        # Freeze top rows
        ws.freeze_panes = "A3"

        # RAG Legend sheet
        ws2 = wb.create_sheet("Legend")
        ws2["A1"] = "RAG LOGIC"
        ws2["A1"].font = Font(name="Courier New", bold=True, color="00D4FF")
        ws2["A3"] = "GREEN"
        ws2["B3"] = "Spend <= 85% of budget — On track"
        ws2["A3"].font = Font(name="Courier New", color="00E5A0", bold=True)
        ws2["A4"] = "AMBER"
        ws2["B4"] = "Spend between 85% and 100% — At risk"
        ws2["A4"].font = Font(name="Courier New", color="FFB800", bold=True)
        ws2["A5"] = "RED"
        ws2["B5"] = "Spend > 100% of budget — Over budget"
        ws2["A5"].font = Font(name="Courier New", color="FF4757", bold=True)
        for row in [ws2["A3"], ws2["A4"], ws2["A5"]]:
            pass
        ws2.column_dimensions["A"].width = 12
        ws2.column_dimensions["B"].width = 40

        wb.save(out_path)
        return out_path

    def _update_metrics(self, total, green, amber, red, margin):
        self._metrics["total"].config(text=str(total))
        self._metrics["green"].config(text=str(green))
        self._metrics["amber"].config(text=str(amber))
        self._metrics["red"].config(text=str(red))
        self._metrics["savings"].config(text=f"€{margin:,.0f}")

    def _log_line(self, text, tag="white"):
        def _write():
            self._log.config(state="normal")
            self._log.insert(END, text + "\n", tag)
            self._log.see(END)
            self._log.config(state="disabled")
        self.root.after(0, _write)

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    app = ProjectTrackerApp()
    app.run()
