# Automated EHS Reporting Tool

One-click tool to clean, analyse, and report on EHS data across four categories:
**Safety Incidents · Environmental Metrics · Health & Hygiene · Compliance & Audits**

## Setup

```bash
pip install pandas openpyxl reportlab pdfplumber
```

## Quick Start — Demo Mode

```bash
python ehs_report_tool.py --demo
```
Generates `EHS_Report_<timestamp>.xlsx` and `EHS_Report_<timestamp>.pdf` with sample data.

## Usage with Real Data

1. **Create a config.json** specifying your data sources per category:

```json
{
  "Safety Incidents":      [{"type": "excel", "path": "safety_data.xlsx"}],
  "Environmental Metrics": [{"type": "csv",   "path": "env_data.csv"}],
  "Health & Hygiene":      [{"type": "manual"}],
  "Compliance & Audits":   [{"type": "pdf",   "path": "audit_report.pdf"}]
}
```

2. **Run the tool:**

```bash
python ehs_report_tool.py \
  --config config.json \
  --period "Q1 2025" \
  --author "Ahmad Zaki" \
  --org "Acme Manufacturing Sdn Bhd" \
  --output-dir ./reports
```

## Data Source Types

| Type | Description |
|------|-------------|
| `excel` | `.xlsx` or `.xls` file |
| `csv`   | `.csv` file |
| `pdf`   | PDF with tabular data (uses pdfplumber) |
| `manual`| Interactive CLI form — prompts for each field |

You can mix multiple sources per category — they are merged automatically.

## Output Reports

### Excel Workbook (`.xlsx`)
- **📊 Dashboard** — KPI tiles for all 4 categories
- **🦺 Safety / 🌿 Environment / 🏥 Health / 📋 Compliance** — cleaned data tables with auto-filter
- **📝 Data Entry** — blank template for manual input

### PDF Report (`.pdf`)
- Cover page with report metadata
- Executive summary with KPI grids
- Detailed data tables for each category
- Notes & disclaimers page

## CLI Arguments

| Argument | Default | Description |
|----------|---------|-------------|
| `--demo` | off | Run with built-in sample data |
| `--config` | — | Path to JSON config file |
| `--period` | Current month/year | Reporting period label |
| `--author` | EHS Team | Preparer name |
| `--org` | Your Organisation | Organisation name |
| `--output-dir` | `.` | Where to save output files |

## Expected Column Names (auto-mapped)

### Safety Incidents
`date, department, incident_type, severity, injuries, near_misses, root_cause, corrective_action, status`

### Environmental Metrics
`date, department, metric_type, value, unit, limit, exceedance, notes`

### Health & Hygiene
`date, department, assessment_type, workers_assessed, at_risk, controls_implemented, follow_up_date, status`

### Compliance & Audits
`date, department, audit_type, findings_critical, findings_major, findings_minor, actions_open, actions_closed, compliance_score`

> Column names are fuzzy-matched — partial matches and different capitalisations are handled automatically.
