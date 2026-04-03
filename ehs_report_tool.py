"""
Automated EHS Reporting Tool
Supports: Excel/CSV, PDF, and Manual Data Entry inputs
Outputs: Excel workbook, PDF report
"""

import os
import sys
import json
import argparse
from datetime import datetime
import pandas as pd
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                               GradientFill)
from openpyxl.chart import BarChart, Reference, PieChart
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table,
                                 TableStyle, HRFlowable, PageBreak)
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT

# ─── Color Palette ────────────────────────────────────────────────────────────
DARK_GREEN   = "1B5E20"
MID_GREEN    = "2E7D32"
LIGHT_GREEN  = "A5D6A7"
PALE_GREEN   = "E8F5E9"
ACCENT_ORANGE= "E65100"
ACCENT_RED   = "B71C1C"
ACCENT_BLUE  = "1565C0"
HEADER_GREY  = "F5F5F5"
WHITE        = "FFFFFF"
DARK_TEXT    = "212121"

# ─── Category Definitions ─────────────────────────────────────────────────────
CATEGORIES = {
    "Safety Incidents": {
        "fields": ["date","department","incident_type","severity","injuries","near_misses","root_cause","corrective_action","status"],
        "severity_order": ["Critical","High","Medium","Low"],
        "kpi_targets": {"TRIR": 1.5, "Near Miss Rate": 5.0, "Closure Rate (%)": 90},
    },
    "Environmental Metrics": {
        "fields": ["date","department","metric_type","value","unit","limit","exceedance","notes"],
        "kpi_targets": {"Exceedances": 0, "Waste Diverted (%)": 75, "Energy Use (kWh)": None},
    },
    "Health & Hygiene": {
        "fields": ["date","department","assessment_type","workers_assessed","at_risk","controls_implemented","follow_up_date","status"],
        "kpi_targets": {"At-Risk (%)": 5, "Assessment Coverage (%)": 95, "Overdue Follow-ups": 0},
    },
    "Compliance & Audits": {
        "fields": ["date","department","audit_type","findings_critical","findings_major","findings_minor","actions_open","actions_closed","compliance_score"],
        "kpi_targets": {"Compliance Score (%)": 90, "Open Critical Findings": 0, "Closure Rate (%)": 85},
    },
}

# ─── Data Ingestion ───────────────────────────────────────────────────────────
def load_excel_csv(filepath: str, category: str, sheet: str = None) -> pd.DataFrame:
    """Load data from Excel or CSV file."""
    ext = os.path.splitext(filepath)[1].lower()
    try:
        if ext in [".xlsx", ".xls"]:
            df = pd.read_excel(filepath, sheet_name=sheet)
        elif ext == ".csv":
            df = pd.read_csv(filepath)
        else:
            raise ValueError(f"Unsupported file type: {ext}")
        df = _normalise_columns(df, category)
        return df
    except Exception as e:
        print(f"  [WARN] Could not load {filepath}: {e}")
        return pd.DataFrame()


def load_pdf(filepath: str, category: str) -> pd.DataFrame:
    """Extract tabular data from a PDF file."""
    rows = []
    try:
        with pdfplumber.open(filepath) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()
                for table in tables:
                    if table and len(table) > 1:
                        headers = [str(h).strip().lower().replace(" ", "_") if h else f"col_{i}"
                                   for i, h in enumerate(table[0])]
                        for row in table[1:]:
                            rows.append(dict(zip(headers, row)))
    except Exception as e:
        print(f"  [WARN] PDF extraction error for {filepath}: {e}")
    df = pd.DataFrame(rows) if rows else pd.DataFrame()
    if not df.empty:
        df = _normalise_columns(df, category)
    return df


def manual_entry_form(category: str) -> pd.DataFrame:
    """Interactive CLI form for manual data entry."""
    fields = CATEGORIES[category]["fields"]
    print(f"\n  Manual Entry — {category}")
    print(f"  Fields: {', '.join(fields)}")
    print("  Enter values (press Enter to skip, type 'done' to finish):\n")
    records = []
    while True:
        record = {}
        for field in fields:
            val = input(f"    {field}: ").strip()
            if val.lower() == "done":
                if record:
                    records.append(record)
                return pd.DataFrame(records)
            record[field] = val if val else None
        records.append(record)
        more = input("  Add another record? (y/n): ").strip().lower()
        if more != "y":
            break
    return pd.DataFrame(records)


def _normalise_columns(df: pd.DataFrame, category: str) -> pd.DataFrame:
    """Rename columns to match expected field names (fuzzy match)."""
    expected = CATEGORIES[category]["fields"]
    rename_map = {}
    for col in df.columns:
        col_clean = str(col).strip().lower().replace(" ", "_")
        # Try exact match first
        if col_clean in expected:
            rename_map[col] = col_clean
            continue
        # Try fuzzy matches: check if field is contained in column or vice versa
        for exp in expected:
            if exp in rename_map.values():
                # Skip if already mapped
                continue
            if col_clean == exp:
                rename_map[col] = exp
                break
            # Fuzzy: prefer longer strings to avoid false matches
            # e.g., prefer "follow_up_date" over "date"
            elif col_clean in exp or (exp in col_clean and len(exp) > 4):
                rename_map[col] = exp
                break
    df = df.rename(columns=rename_map)
    # Add missing columns
    for exp in expected:
        if exp not in df.columns:
            df[exp] = None
    return df[expected]


# ─── Data Cleaning ────────────────────────────────────────────────────────────
def clean_data(df: pd.DataFrame, category: str) -> pd.DataFrame:
    """Clean and standardize EHS data."""
    if df.empty:
        return df
    df = df.dropna(how="all")
    df = df.drop_duplicates()

    # Standardize date column
    if "date" in df.columns:
        df["date"] = pd.to_datetime(df["date"], errors="coerce")
        df = df.dropna(subset=["date"])
        df = df.sort_values("date", ascending=False)

    # Numeric coercion for known numeric fields
    numeric_cols = {
        "Safety Incidents": ["injuries", "near_misses"],
        "Environmental Metrics": ["value", "limit"],
        "Health & Hygiene": ["workers_assessed", "at_risk"],
        "Compliance & Audits": ["findings_critical","findings_major","findings_minor",
                                "actions_open","actions_closed","compliance_score"],
    }
    for col in numeric_cols.get(category, []):
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    # Title-case text fields
    text_cols = ["department","incident_type","severity","status","assessment_type","audit_type","metric_type"]
    for col in text_cols:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip().str.title()
            df[col] = df[col].replace("Nan", None)

    return df.reset_index(drop=True)


# ─── KPI Computation ──────────────────────────────────────────────────────────
def compute_kpis(data: dict[str, pd.DataFrame]) -> dict:
    """Compute summary KPIs for each category."""
    kpis = {}

    # Safety Incidents
    si = data.get("Safety Incidents", pd.DataFrame())
    if not si.empty:
        total = len(si)
        injuries = si["injuries"].sum() if "injuries" in si.columns else 0
        near_misses = si["near_misses"].sum() if "near_misses" in si.columns else 0
        closed = (si["status"].str.lower() == "closed").sum() if "status" in si.columns else 0
        kpis["Safety Incidents"] = {
            "Total Incidents": int(total),
            "Total Injuries": int(injuries),
            "Near Misses": int(near_misses),
            "Closed (%)": round(closed / total * 100, 1) if total else 0,
            "Critical Count": int((si["severity"].str.lower() == "critical").sum()) if "severity" in si.columns else 0,
        }

    # Environmental Metrics
    em = data.get("Environmental Metrics", pd.DataFrame())
    if not em.empty:
        exceedances = (em["exceedance"].astype(str).str.lower().isin(["yes","true","1"])).sum() if "exceedance" in em.columns else 0
        kpis["Environmental Metrics"] = {
            "Total Records": len(em),
            "Exceedances": int(exceedances),
            "Departments Monitored": em["department"].nunique() if "department" in em.columns else 0,
        }

    # Health & Hygiene
    hh = data.get("Health & Hygiene", pd.DataFrame())
    if not hh.empty:
        assessed = hh["workers_assessed"].sum() if "workers_assessed" in hh.columns else 0
        at_risk = hh["at_risk"].sum() if "at_risk" in hh.columns else 0
        kpis["Health & Hygiene"] = {
            "Workers Assessed": int(assessed),
            "At-Risk Workers": int(at_risk),
            "At-Risk (%)": round(at_risk / assessed * 100, 1) if assessed else 0,
            "Overdue Follow-ups": int((hh["status"].str.lower() == "overdue").sum()) if "status" in hh.columns else 0,
        }

    # Compliance & Audits
    ca = data.get("Compliance & Audits", pd.DataFrame())
    if not ca.empty:
        avg_score = ca["compliance_score"].mean() if "compliance_score" in ca.columns else 0
        open_critical = ca["findings_critical"].sum() if "findings_critical" in ca.columns else 0
        total_actions = (ca["actions_open"].sum() + ca["actions_closed"].sum()) if "actions_open" in ca.columns else 0
        closed_actions = ca["actions_closed"].sum() if "actions_closed" in ca.columns else 0
        kpis["Compliance & Audits"] = {
            "Audits Conducted": len(ca),
            "Avg Compliance Score (%)": round(float(avg_score), 1),
            "Open Critical Findings": int(open_critical),
            "Action Closure Rate (%)": round(closed_actions / total_actions * 100, 1) if total_actions else 0,
        }

    return kpis


# ─── Excel Report ─────────────────────────────────────────────────────────────
def _cell_style(ws, cell_ref, bold=False, bg=None, fg=DARK_TEXT, fontsize=11,
                align="left", border=False, wrap=False):
    cell = ws[cell_ref]
    cell.font = Font(name="Arial", bold=bold, color=fg, size=fontsize)
    if bg:
        cell.fill = PatternFill("solid", start_color=bg)
    halign = {"left":"left","center":"center","right":"right"}.get(align,"left")
    cell.alignment = Alignment(horizontal=halign, vertical="center", wrap_text=wrap)
    if border:
        thin = Side(style="thin", color="BDBDBD")
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def _header_row(ws, row, headers, widths, bg=DARK_GREEN, fg=WHITE):
    thin = Side(style="thin", color="FFFFFF")
    for i, (h, w) in enumerate(zip(headers, widths), 1):
        col = get_column_letter(i)
        ws.column_dimensions[col].width = w
        cell = ws.cell(row=row, column=i, value=h)
        cell.font = Font(name="Arial", bold=True, color=fg, size=10)
        cell.fill = PatternFill("solid", start_color=bg)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.row_dimensions[row].height = 22


def build_excel(data: dict, kpis: dict, output_path: str, report_meta: dict):
    wb = Workbook()
    wb.remove(wb.active)  # remove default sheet

    _build_dashboard(wb, kpis, data, report_meta)
    for cat, df in data.items():
        if not df.empty:
            _build_category_sheet(wb, cat, df)
    _build_data_entry_template(wb)

    wb.save(output_path)
    print(f"  [OK] Excel saved: {output_path}")


def _build_dashboard(wb, kpis, data, meta):
    ws = wb.create_sheet("📊 Dashboard")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = DARK_GREEN

    # Title banner
    ws.merge_cells("A1:K1")
    ws["A1"] = "EHS INTEGRATED PERFORMANCE DASHBOARD"
    _cell_style(ws, "A1", bold=True, bg=DARK_GREEN, fg=WHITE, fontsize=18,
                align="center")
    ws.row_dimensions[1].height = 40

    # Subtitle
    ws.merge_cells("A2:K2")
    ws["A2"] = f"Reporting Period: {meta.get('period','—')}   |   Generated: {meta.get('date','—')}   |   Prepared by: {meta.get('author','EHS Team')}"
    _cell_style(ws, "A2", bold=False, bg=MID_GREEN, fg=WHITE, fontsize=10,
                align="center")
    ws.row_dimensions[2].height = 20

    ws.row_dimensions[3].height = 10

    col_start = 1
    row_kpi = 4

    category_icons = {
        "Safety Incidents": "🦺",
        "Environmental Metrics": "🌿",
        "Health & Hygiene": "🏥",
        "Compliance & Audits": "📋",
    }

    for cat, metrics in kpis.items():
        icon = category_icons.get(cat, "")
        # Category header
        end_col = col_start + len(metrics) - 1
        start_letter = get_column_letter(col_start)
        end_letter = get_column_letter(end_col)
        ws.merge_cells(f"{start_letter}{row_kpi}:{end_letter}{row_kpi}")
        ws[f"{start_letter}{row_kpi}"] = f"{icon}  {cat}"
        _cell_style(ws, f"{start_letter}{row_kpi}", bold=True, bg=MID_GREEN,
                    fg=WHITE, fontsize=11, align="center")
        ws.row_dimensions[row_kpi].height = 24

        # KPI boxes
        for j, (kname, kval) in enumerate(metrics.items()):
            col = col_start + j
            col_l = get_column_letter(col)
            ws.column_dimensions[col_l].width = 18

            # Value
            ws.cell(row_kpi+1, col, kval)
            c = ws.cell(row_kpi+1, col)
            c.font = Font(name="Arial", bold=True, size=22, color=DARK_GREEN)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.fill = PatternFill("solid", start_color=PALE_GREEN)
            ws.row_dimensions[row_kpi+1].height = 40

            # Label
            ws.cell(row_kpi+2, col, kname)
            c2 = ws.cell(row_kpi+2, col)
            c2.font = Font(name="Arial", size=9, color="555555")
            c2.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c2.fill = PatternFill("solid", start_color=HEADER_GREY)
            ws.row_dimensions[row_kpi+2].height = 30

            thin = Side(style="thin", color="BDBDBD")
            for r in [row_kpi+1, row_kpi+2]:
                ws.cell(r, col).border = Border(left=thin, right=thin, top=thin, bottom=thin)

        col_start = end_col + 2
        if col_start > 10:
            col_start = 1
            row_kpi += 6
        else:
            row_kpi = 4  # keep same row if space

    # Overall status row at bottom
    bottom_row = 16
    ws.row_dimensions[bottom_row] = ws.row_dimensions.get(bottom_row) or ws.row_dimensions[bottom_row]
    ws.merge_cells(f"A{bottom_row}:K{bottom_row}")
    ws[f"A{bottom_row}"] = f"✅  Report generated successfully for all {len(kpis)} EHS categories"
    _cell_style(ws, f"A{bottom_row}", bold=True, bg=LIGHT_GREEN, fg=DARK_GREEN,
                fontsize=11, align="center")
    ws.row_dimensions[bottom_row].height = 24


def _build_category_sheet(wb, category, df):
    short = {"Safety Incidents":"🦺 Safety","Environmental Metrics":"🌿 Environment",
             "Health & Hygiene":"🏥 Health","Compliance & Audits":"📋 Compliance"}
    ws = wb.create_sheet(short.get(category, category))
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = MID_GREEN

    # Title
    last_col = get_column_letter(len(df.columns))
    ws.merge_cells(f"A1:{last_col}1")
    ws["A1"] = category.upper()
    _cell_style(ws, "A1", bold=True, bg=DARK_GREEN, fg=WHITE, fontsize=14, align="center")
    ws.row_dimensions[1].height = 32

    ws.merge_cells(f"A2:{last_col}2")
    ws["A2"] = f"Total Records: {len(df)}   |   Last Updated: {datetime.now().strftime('%d %b %Y')}"
    _cell_style(ws, "A2", bg=LIGHT_GREEN, fg=DARK_GREEN, fontsize=10, align="center")
    ws.row_dimensions[2].height = 18

    # Column headers
    headers = [c.replace("_", " ").title() for c in df.columns]
    widths = [max(16, len(h)+4) for h in headers]
    _header_row(ws, 3, headers, widths)

    # Data rows
    thin = Side(style="thin", color="E0E0E0")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    for i, (_, row) in enumerate(df.iterrows(), 4):
        bg = WHITE if i % 2 == 0 else PALE_GREEN
        for j, val in enumerate(row, 1):
            if pd.isna(val) or val is None:
                val = ""
            elif hasattr(val, "strftime"):
                val = val.strftime("%d/%m/%Y")
            c = ws.cell(i, j, val)
            c.font = Font(name="Arial", size=10, color=DARK_TEXT)
            c.fill = PatternFill("solid", start_color=bg)
            c.alignment = Alignment(vertical="center", wrap_text=True)
            c.border = bdr
        ws.row_dimensions[i].height = 18

    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{last_col}{3+len(df)}"


def _build_data_entry_template(wb):
    ws = wb.create_sheet("📝 Data Entry")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = ACCENT_BLUE

    ws.merge_cells("A1:H1")
    ws["A1"] = "MANUAL DATA ENTRY TEMPLATE"
    _cell_style(ws, "A1", bold=True, bg=ACCENT_BLUE, fg=WHITE, fontsize=14, align="center")
    ws.row_dimensions[1].height = 32

    row = 3
    for cat, cfg in CATEGORIES.items():
        ws.merge_cells(f"A{row}:H{row}")
        ws[f"A{row}"] = cat
        _cell_style(ws, f"A{row}", bold=True, bg=MID_GREEN, fg=WHITE, fontsize=11, align="left")
        ws.row_dimensions[row].height = 22
        row += 1

        fields = cfg["fields"]
        _header_row(ws, row, [f.replace("_"," ").title() for f in fields],
                    [16]*len(fields), bg=LIGHT_GREEN, fg=DARK_GREEN)
        row += 1
        # 5 blank entry rows
        for _ in range(5):
            thin = Side(style="thin", color="BDBDBD")
            bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
            for j in range(1, len(fields)+1):
                c = ws.cell(row, j, "")
                c.border = bdr
                c.fill = PatternFill("solid", start_color=WHITE)
                c.font = Font(name="Arial", size=10)
            ws.row_dimensions[row].height = 18
            row += 1
        row += 1

    for col in range(1, 9):
        ws.column_dimensions[get_column_letter(col)].width = 18


# ─── PDF Report ───────────────────────────────────────────────────────────────
def build_pdf(data: dict, kpis: dict, output_path: str, report_meta: dict):
    doc = SimpleDocTemplate(output_path, pagesize=A4,
                            leftMargin=2*cm, rightMargin=2*cm,
                            topMargin=2*cm, bottomMargin=2*cm)
    styles = getSampleStyleSheet()
    story = []

    # Custom styles
    title_style = ParagraphStyle("EHSTitle", parent=styles["Title"],
                                  fontSize=22, textColor=colors.HexColor(f"#{DARK_GREEN}"),
                                  spaceAfter=6, alignment=TA_CENTER)
    sub_style = ParagraphStyle("EHSSub", parent=styles["Normal"],
                                fontSize=11, textColor=colors.HexColor(f"#{MID_GREEN}"),
                                spaceAfter=4, alignment=TA_CENTER)
    section_style = ParagraphStyle("Section", parent=styles["Heading2"],
                                    fontSize=13, textColor=colors.white,
                                    backColor=colors.HexColor(f"#{DARK_GREEN}"),
                                    spaceBefore=14, spaceAfter=6,
                                    leftIndent=-6, rightIndent=-6,
                                    borderPad=6)
    body_style = ParagraphStyle("Body", parent=styles["Normal"],
                                 fontSize=10, leading=14,
                                 textColor=colors.HexColor(f"#{DARK_TEXT}"))
    kpi_label_style = ParagraphStyle("KPILabel", parent=styles["Normal"],
                                      fontSize=8, textColor=colors.grey,
                                      alignment=TA_CENTER)
    kpi_val_style = ParagraphStyle("KPIVal", parent=styles["Normal"],
                                    fontSize=18, fontName="Helvetica-Bold",
                                    textColor=colors.HexColor(f"#{DARK_GREEN}"),
                                    alignment=TA_CENTER)

    # ── Cover ──
    story.append(Spacer(1, 1.5*cm))
    story.append(Paragraph("EHS INTEGRATED REPORT", title_style))
    story.append(Paragraph("Environment · Health · Safety · Compliance", sub_style))
    story.append(HRFlowable(width="100%", thickness=2,
                             color=colors.HexColor(f"#{DARK_GREEN}"), spaceAfter=12))
    meta_data = [
        ["Reporting Period:", report_meta.get("period", "—")],
        ["Date Generated:", report_meta.get("date", "—")],
        ["Prepared By:", report_meta.get("author", "EHS Team")],
        ["Organisation:", report_meta.get("org", "—")],
        ["Report Version:", "1.0"],
    ]
    meta_table = Table(meta_data, colWidths=[5*cm, 10*cm])
    meta_table.setStyle(TableStyle([
        ("FONTNAME", (0,0),(-1,-1), "Helvetica"),
        ("FONTSIZE", (0,0),(-1,-1), 10),
        ("FONTNAME", (0,0),(0,-1), "Helvetica-Bold"),
        ("TEXTCOLOR", (0,0),(0,-1), colors.HexColor(f"#{DARK_GREEN}")),
        ("ROWBACKGROUNDS", (0,0),(-1,-1), [colors.HexColor(f"#{PALE_GREEN}"), colors.white]),
        ("GRID", (0,0),(-1,-1), 0.5, colors.HexColor(f"#{LIGHT_GREEN}")),
        ("TOPPADDING", (0,0),(-1,-1), 6),
        ("BOTTOMPADDING", (0,0),(-1,-1), 6),
    ]))
    story.append(meta_table)
    story.append(PageBreak())

    # ── Executive Summary ──
    story.append(Paragraph("Executive Summary", section_style))
    total_records = sum(len(df) for df in data.values())
    story.append(Paragraph(
        f"This report covers <b>{total_records}</b> EHS records across <b>{len(data)}</b> categories "
        f"for the period <b>{report_meta.get('period','—')}</b>. Key findings are summarised below.",
        body_style))
    story.append(Spacer(1, 0.4*cm))

    # KPI summary grid
    cat_icons = {"Safety Incidents":"🦺","Environmental Metrics":"🌿",
                 "Health & Hygiene":"🏥","Compliance & Audits":"📋"}
    for cat, metrics in kpis.items():
        story.append(Paragraph(f"{cat_icons.get(cat,'')} {cat}", section_style))
        kpi_items = list(metrics.items())
        cols = 4
        for i in range(0, len(kpi_items), cols):
            batch = kpi_items[i:i+cols]
            # Value row
            vals = [[Paragraph(str(v), kpi_val_style)] for _, v in batch]
            labs = [[Paragraph(k, kpi_label_style)] for k, _ in batch]
            col_w = 15.5*cm / cols
            t_vals = Table(vals, colWidths=[col_w]*len(batch))
            t_labs = Table(labs, colWidths=[col_w]*len(batch))
            t_vals.setStyle(TableStyle([
                ("BACKGROUND", (0,0),(-1,-1), colors.HexColor(f"#{PALE_GREEN}")),
                ("GRID", (0,0),(-1,-1), 0.5, colors.HexColor(f"#{LIGHT_GREEN}")),
                ("TOPPADDING",(0,0),(-1,-1), 8),
                ("BOTTOMPADDING",(0,0),(-1,-1), 8),
            ]))
            t_labs.setStyle(TableStyle([
                ("BACKGROUND", (0,0),(-1,-1), colors.HexColor(f"#{HEADER_GREY}")),
                ("GRID", (0,0),(-1,-1), 0.5, colors.HexColor(f"#{LIGHT_GREEN}")),
                ("TOPPADDING",(0,0),(-1,-1), 4),
                ("BOTTOMPADDING",(0,0),(-1,-1), 4),
            ]))
            story.append(t_vals)
            story.append(t_labs)
            story.append(Spacer(1, 0.3*cm))

    story.append(PageBreak())

    # ── Detailed Sections ──
    for cat, df in data.items():
        if df.empty:
            continue
        story.append(Paragraph(f"{cat_icons.get(cat,'')} {cat} — Detailed Data", section_style))
        story.append(Paragraph(f"Total records: <b>{len(df)}</b>", body_style))
        story.append(Spacer(1, 0.2*cm))

        headers = [c.replace("_"," ").title() for c in df.columns]
        table_data = [headers]
        for _, row in df.head(30).iterrows():  # cap at 30 rows per section
            r = []
            for v in row:
                if pd.isna(v) or v is None:
                    r.append("")
                elif hasattr(v, "strftime"):
                    r.append(v.strftime("%d/%m/%Y"))
                else:
                    r.append(str(v)[:30])
            table_data.append(r)

        n_cols = len(headers)
        col_w = 15.5*cm / n_cols
        t = Table(table_data, colWidths=[col_w]*n_cols, repeatRows=1)
        row_backgrounds = []
        for i in range(1, len(table_data)):
            bg = colors.HexColor(f"#{PALE_GREEN}") if i % 2 == 0 else colors.white
            row_backgrounds.append(("BACKGROUND", (0,i),(-1,i), bg))

        t.setStyle(TableStyle([
            ("BACKGROUND", (0,0),(-1,0), colors.HexColor(f"#{DARK_GREEN}")),
            ("TEXTCOLOR", (0,0),(-1,0), colors.white),
            ("FONTNAME", (0,0),(-1,0), "Helvetica-Bold"),
            ("FONTSIZE", (0,0),(-1,-1), 8),
            ("FONTNAME", (0,1),(-1,-1), "Helvetica"),
            ("TEXTCOLOR", (0,1),(-1,-1), colors.HexColor(f"#{DARK_TEXT}")),
            ("GRID", (0,0),(-1,-1), 0.4, colors.HexColor(f"#{LIGHT_GREEN}")),
            ("TOPPADDING", (0,0),(-1,-1), 5),
            ("BOTTOMPADDING", (0,0),(-1,-1), 5),
            ("ROWBACKGROUNDS", (0,1),(-1,-1),
             [colors.white, colors.HexColor(f"#{PALE_GREEN}")]),
            ("VALIGN", (0,0),(-1,-1), "MIDDLE"),
        ] + row_backgrounds))
        story.append(t)
        if len(df) > 30:
            story.append(Paragraph(f"  ⚠  Showing first 30 of {len(df)} records. See Excel file for full data.",
                                   ParagraphStyle("note", parent=body_style, fontSize=8,
                                                  textColor=colors.grey, spaceAfter=4)))
        story.append(PageBreak())

    # ── Footer page ──
    story.append(Paragraph("Report Notes & Disclaimers", section_style))
    story.append(Paragraph(
        "This EHS Integrated Report was automatically generated by the EHS Reporting Tool. "
        "All data has been cleaned and validated. For queries, contact the EHS department. "
        "This document is confidential and intended for authorised personnel only.",
        body_style))

    doc.build(story)
    print(f"  [OK] PDF saved: {output_path}")


# ─── CLI Entry Point ───────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(
        description="Automated EHS Reporting Tool — One-Click Workflow",
        formatter_class=argparse.RawTextHelpFormatter
    )
    parser.add_argument("--period", default=datetime.now().strftime("%B %Y"),
                        help="Reporting period label (e.g. 'Q1 2025')")
    parser.add_argument("--author", default="EHS Team", help="Report author name")
    parser.add_argument("--org", default="Your Organisation", help="Organisation name")
    parser.add_argument("--output-dir", default=".", help="Output directory")
    parser.add_argument("--config", default=None,
                        help="JSON config file with data sources per category")
    parser.add_argument("--demo", action="store_true",
                        help="Run with built-in demo data (no files needed)")
    args = parser.parse_args()

    print("\n" + "="*60)
    print("  🌿  EHS AUTOMATED REPORTING TOOL")
    print("="*60)

    report_meta = {
        "period": args.period,
        "date": datetime.now().strftime("%d %B %Y %H:%M"),
        "author": args.author,
        "org": args.org,
    }

    data = {}

    if args.demo:
        print("\n  [DEMO] Loading built-in sample data...\n")
        data = _generate_demo_data()
    elif args.config:
        with open(args.config) as f:
            config = json.load(f)
        for cat, sources in config.items():
            if cat not in CATEGORIES:
                continue
            frames = []
            for src in sources:
                src_type = src.get("type", "excel")
                path = src.get("path", "")
                sheet = src.get("sheet", None)
                if src_type == "excel" and os.path.exists(path):
                    print(f"  Loading Excel/CSV: {path}")
                    frames.append(load_excel_csv(path, cat, sheet=sheet))
                elif src_type == "pdf" and os.path.exists(path):
                    print(f"  Loading PDF: {path}")
                    frames.append(load_pdf(path, cat))
                elif src_type == "manual":
                    frames.append(manual_entry_form(cat))
            if frames:
                combined = pd.concat([f for f in frames if not f.empty], ignore_index=True)
                data[cat] = clean_data(combined, cat)
    else:
        print("\n  No --config or --demo flag provided.")
        print("  Run with --demo for a quick demo, or supply a --config JSON file.")
        print("\n  Example config.json:")
        example = {
            "Safety Incidents": [{"type":"excel","path":"safety_data.xlsx"}],
            "Environmental Metrics": [{"type":"csv","path":"env_data.csv"}],
            "Health & Hygiene": [{"type":"manual"}],
            "Compliance & Audits": [{"type":"pdf","path":"audit_report.pdf"}],
        }
        print(json.dumps(example, indent=4))
        sys.exit(0)

    # Clean data
    for cat in list(data.keys()):
        if not data[cat].empty:
            data[cat] = clean_data(data[cat], cat)
            print(f"  ✔  {cat}: {len(data[cat])} records cleaned")

    # Compute KPIs
    kpis = compute_kpis(data)
    print(f"\n  📊  KPIs computed for {len(kpis)} categories")

    # Generate outputs
    os.makedirs(args.output_dir, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M")
    xlsx_path = os.path.join(args.output_dir, f"EHS_Report_{timestamp}.xlsx")
    pdf_path  = os.path.join(args.output_dir, f"EHS_Report_{timestamp}.pdf")

    print("\n  Generating reports...")
    build_excel(data, kpis, xlsx_path, report_meta)
    build_pdf(data, kpis, pdf_path, report_meta)

    print("\n" + "="*60)
    print("  ✅  REPORT GENERATION COMPLETE")
    print(f"  📗  Excel : {xlsx_path}")
    print(f"  📕  PDF   : {pdf_path}")
    print("="*60 + "\n")


# ─── Demo Data ────────────────────────────────────────────────────────────────
def _generate_demo_data() -> dict[str, pd.DataFrame]:
    from datetime import timedelta
    import random
    random.seed(42)
    base = datetime(2025, 1, 1)

    def rand_date(n): return [(base + timedelta(days=random.randint(0,364))).strftime("%Y-%m-%d") for _ in range(n)]
    depts = ["Operations","Maintenance","Logistics","HR","Production","Quality"]
    severities = ["Critical","High","Medium","Low"]
    statuses = ["Open","In Progress","Closed"]

    si = pd.DataFrame({
        "date": rand_date(20),
        "department": random.choices(depts, k=20),
        "incident_type": random.choices(["Slip/Fall","Chemical Exposure","Equipment Failure","Fire","Near Miss"], k=20),
        "severity": random.choices(severities, weights=[1,3,6,10], k=20),
        "injuries": [random.randint(0,3) for _ in range(20)],
        "near_misses": [random.randint(0,5) for _ in range(20)],
        "root_cause": random.choices(["Human Error","Equipment","Procedure","Environment"], k=20),
        "corrective_action": ["Action taken" if random.random()>0.3 else None for _ in range(20)],
        "status": random.choices(statuses, weights=[2,3,5], k=20),
    })

    em = pd.DataFrame({
        "date": rand_date(15),
        "department": random.choices(depts, k=15),
        "metric_type": random.choices(["Noise (dB)","Air Quality (PM2.5)","Wastewater (BOD)","Energy (kWh)","Waste (kg)"], k=15),
        "value": [round(random.uniform(10,200), 2) for _ in range(15)],
        "unit": random.choices(["dB","µg/m³","mg/L","kWh","kg"], k=15),
        "limit": [round(random.uniform(80,150), 2) for _ in range(15)],
        "exceedance": random.choices(["Yes","No"], weights=[2,8], k=15),
        "notes": ["Monitoring ongoing"]*15,
    })

    hh = pd.DataFrame({
        "date": rand_date(12),
        "department": random.choices(depts, k=12),
        "assessment_type": random.choices(["Ergonomic","Chemical Exposure","Noise","Biological"], k=12),
        "workers_assessed": [random.randint(5,50) for _ in range(12)],
        "at_risk": [random.randint(0,10) for _ in range(12)],
        "controls_implemented": random.choices(["PPE","Engineering","Admin","None"], k=12),
        "follow_up_date": rand_date(12),
        "status": random.choices(["Complete","Pending","Overdue"], weights=[5,3,2], k=12),
    })

    ca = pd.DataFrame({
        "date": rand_date(8),
        "department": random.choices(depts, k=8),
        "audit_type": random.choices(["Internal","External","Regulatory","ISO 14001","OHSAS 45001"], k=8),
        "findings_critical": [random.randint(0,2) for _ in range(8)],
        "findings_major": [random.randint(0,5) for _ in range(8)],
        "findings_minor": [random.randint(1,10) for _ in range(8)],
        "actions_open": [random.randint(0,8) for _ in range(8)],
        "actions_closed": [random.randint(2,15) for _ in range(8)],
        "compliance_score": [random.randint(65,100) for _ in range(8)],
    })

    return {
        "Safety Incidents": si,
        "Environmental Metrics": em,
        "Health & Hygiene": hh,
        "Compliance & Audits": ca,
    }


if __name__ == "__main__":
    main()
