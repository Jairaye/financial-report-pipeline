"""
Financial Indicators Report Pipeline
=====================================
Automated pipeline that ingests FRED economic data, validates inputs,
calculates period-over-period changes, flags anomalies, and generates
a formatted Excel report with audit logging.

Author: Joshua Adams | github.com/jairaye/financial-report-pipeline
"""

import requests
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import (PatternFill, Font, Alignment, Border, Side,
                              GradientFill)
from openpyxl.utils import get_column_letter
from datetime import datetime
import logging
import os
import sys

# ── Configuration ──────────────────────────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, 'output')
LOG_DIR = os.path.join(BASE_DIR, 'logs')
os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(LOG_DIR, exist_ok=True)

REPORT_DATE = datetime.today().strftime('%Y-%m-%d')
OUTPUT_FILE = os.path.join(OUTPUT_DIR, f'Financial_Indicators_Report_{REPORT_DATE}.xlsx')
LOG_FILE = os.path.join(LOG_DIR, f'pipeline_run_{REPORT_DATE}.log')

# FRED Series to pull
FRED_SERIES = {
    'FEDFUNDS':   'Federal Funds Rate (%)',
    'CPIAUCSL':   'Consumer Price Index',
    'UNRATE':     'Unemployment Rate (%)',
    'TOTALSL':    'Total Consumer Credit ($M)',
    'DRCCLACBS':  'CC Delinquency Rate (%)',
    'TERMCBCCALLNS': 'CC Interest Rate (%)',
}

# Alert thresholds -- flag if MoM change exceeds these
THRESHOLDS = {
    'Federal Funds Rate (%)':      0.25,
    'Consumer Price Index':        0.50,
    'Unemployment Rate (%)':       0.20,
    'Total Consumer Credit ($M)':  1.00,
    'CC Delinquency Rate (%)':     0.10,
    'CC Interest Rate (%)':        0.25,
}

START_DATE = '2023-01-01'
END_DATE   = '2024-12-31'

# ── Logging Setup ──────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s | %(levelname)s | %(message)s',
    handlers=[
        logging.FileHandler(LOG_FILE),
        logging.StreamHandler(sys.stdout)
    ]
)
log = logging.getLogger(__name__)

# ── Step 1: Data Ingestion ─────────────────────────────────────────────────────
def fetch_fred_series(series_id, label, start, end):
    """Pull a single FRED series and return a clean dataframe."""
    url = f"https://fred.stlouisfed.org/graph/fredgraph.csv?id={series_id}"
    try:
        df = pd.read_csv(url)
        df.columns = ['date', label]
        df['date'] = pd.to_datetime(df['date'])
        df = df[(df['date'] >= start) & (df['date'] <= end)].copy()
        df[label] = pd.to_numeric(df[label], errors='coerce')
        log.info(f"Ingested: {label} -- {len(df)} records")
        return df
    except Exception as e:
        log.error(f"Failed to fetch {label}: {e}")
        return None

def ingest_all_series():
    """Pull all configured FRED series and merge to monthly."""
    log.info("=" * 55)
    log.info("PIPELINE START")
    log.info(f"Report Date: {REPORT_DATE}")
    log.info(f"Data Range:  {START_DATE} to {END_DATE}")
    log.info("=" * 55)
    log.info("STEP 1: Data Ingestion")

    frames = []
    for series_id, label in FRED_SERIES.items():
        df = fetch_fred_series(series_id, label, START_DATE, END_DATE)
        if df is not None:
            df = df.set_index('date').resample('ME').last().reset_index()
            frames.append(df.set_index('date'))

    if not frames:
        log.error("No data retrieved. Pipeline aborted.")
        sys.exit(1)

    merged = pd.concat(frames, axis=1).reset_index()
    merged = merged.sort_values('date').reset_index(drop=True)
    log.info(f"Merged dataset: {len(merged)} rows x {len(merged.columns)} columns")
    return merged

# ── Step 2: Data Validation ────────────────────────────────────────────────────
def validate_data(df):
    """Check for missing values and log validation results."""
    log.info("STEP 2: Data Validation")
    issues = []

    for col in df.columns:
        if col == 'date':
            continue
        null_count = df[col].isna().sum()
        if null_count > 0:
            msg = f"WARNING: {col} has {null_count} missing values"
            log.warning(msg)
            issues.append(msg)
        else:
            log.info(f"Validated: {col} -- no missing values")

    if not issues:
        log.info("Validation passed -- no missing values detected")
    else:
        log.warning(f"Validation completed with {len(issues)} warning(s)")

    return df, issues

# ── Step 3: Analysis & Metrics ─────────────────────────────────────────────────
def calculate_metrics(df):
    """Calculate MoM and YoY changes, generate scorecard and flags."""
    log.info("STEP 3: Metrics Calculation")

    metrics = df.copy()
    flags = []

    for col in FRED_SERIES.values():
        if col not in metrics.columns:
            continue

        # Forward fill quarterly series
        metrics[col] = metrics[col].ffill()

        # MoM change
        metrics[f'{col} MoM'] = metrics[col].diff()

        # YoY change
        metrics[f'{col} YoY'] = metrics[col].diff(12)

        # Flag if latest MoM exceeds threshold
        threshold = THRESHOLDS.get(col, 0.5)
        latest_mom = metrics[f'{col} MoM'].iloc[-1]

        if pd.notna(latest_mom) and abs(latest_mom) > threshold:
            direction = 'INCREASE' if latest_mom > 0 else 'DECREASE'
            flag = {
                'Indicator': col,
                'Latest Value': round(metrics[col].iloc[-1], 3),
                'MoM Change': round(latest_mom, 3),
                'Threshold': threshold,
                'Direction': direction,
                'Status': 'FLAGGED'
            }
            flags.append(flag)
            log.warning(f"FLAGGED: {col} MoM change {latest_mom:+.3f} exceeds threshold {threshold}")
        else:
            log.info(f"Normal: {col} MoM change within threshold")

    log.info(f"Metrics complete -- {len(flags)} indicator(s) flagged")
    flags_df = pd.DataFrame(flags) if flags else pd.DataFrame(
        columns=['Indicator', 'Latest Value', 'MoM Change', 'Threshold', 'Direction', 'Status'])

    return metrics, flags_df

# ── Step 4: Scorecard ──────────────────────────────────────────────────────────
def build_scorecard(metrics):
    """Build a one-row-per-indicator summary scorecard."""
    rows = []
    latest = metrics.iloc[-1]
    prev = metrics.iloc[-2] if len(metrics) > 1 else metrics.iloc[-1]
    year_ago = metrics.iloc[-13] if len(metrics) > 12 else metrics.iloc[0]

    for col in FRED_SERIES.values():
        if col not in metrics.columns:
            continue
        rows.append({
            'Indicator': col,
            'Latest Value': round(latest.get(col, np.nan), 3),
            'Prior Month': round(prev.get(col, np.nan), 3),
            'MoM Change': round(latest.get(f'{col} MoM', np.nan), 3),
            'Year Ago': round(year_ago.get(col, np.nan), 3),
            'YoY Change': round(latest.get(f'{col} YoY', np.nan), 3),
            'As of Date': latest['date'].strftime('%b %Y')
        })

    return pd.DataFrame(rows)

# ── Step 5: Excel Report Generation ───────────────────────────────────────────
def generate_excel_report(scorecard, metrics, flags_df, validation_issues):
    """Write formatted Excel report with scorecard, data, and flags tabs."""
    log.info("STEP 4: Report Generation")

    wb = Workbook()

    # Color palette
    DARK_BLUE  = "1E3A5F"
    MID_BLUE   = "2563EB"
    LIGHT_BLUE = "DBEAFE"
    RED        = "DC2626"
    LIGHT_RED  = "FEE2E2"
    GREEN      = "16A34A"
    LIGHT_GREEN= "DCFCE7"
    GRAY       = "6B7280"
    LIGHT_GRAY = "F3F4F6"
    WHITE      = "FFFFFF"

    header_font   = Font(name='Arial', bold=True, color=WHITE, size=11)
    title_font    = Font(name='Arial', bold=True, color=DARK_BLUE, size=14)
    subhead_font  = Font(name='Arial', bold=True, color=DARK_BLUE, size=10)
    body_font     = Font(name='Arial', size=10)
    small_font    = Font(name='Arial', size=9, color=GRAY)
    header_fill   = PatternFill("solid", fgColor=DARK_BLUE)
    alt_fill      = PatternFill("solid", fgColor=LIGHT_GRAY)
    flag_fill     = PatternFill("solid", fgColor=LIGHT_RED)
    ok_fill       = PatternFill("solid", fgColor=LIGHT_GREEN)

    thin = Side(style='thin', color="D1D5DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ── TAB 1: Scorecard ──
    ws1 = wb.active
    ws1.title = "Scorecard"
    ws1.sheet_view.showGridLines = False

    ws1.merge_cells('A1:G1')
    ws1['A1'] = 'Financial Indicators Report -- Executive Scorecard'
    ws1['A1'].font = title_font
    ws1['A1'].alignment = Alignment(horizontal='left', vertical='center')
    ws1.row_dimensions[1].height = 30

    ws1.merge_cells('A2:G2')
    ws1['A2'] = f'Generated: {REPORT_DATE}  |  Data Range: {START_DATE} to {END_DATE}  |  Source: FRED'
    ws1['A2'].font = small_font
    ws1.row_dimensions[2].height = 16

    ws1.append([])

    headers = ['Indicator', 'Latest Value', 'Prior Month',
                'MoM Change', 'Year Ago', 'YoY Change', 'As of Date']
    ws1.append(headers)
    header_row = ws1.max_row
    for col_idx, _ in enumerate(headers, 1):
        cell = ws1.cell(row=header_row, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border
    ws1.row_dimensions[header_row].height = 20

    for i, row in scorecard.iterrows():
        ws1.append(list(row))
        data_row = ws1.max_row
        fill = alt_fill if i % 2 == 0 else PatternFill("solid", fgColor=WHITE)
        for col_idx in range(1, len(headers) + 1):
            cell = ws1.cell(row=data_row, column=col_idx)
            cell.font = body_font
            cell.fill = fill
            cell.alignment = Alignment(horizontal='center' if col_idx > 1 else 'left',
                                       vertical='center')
            cell.border = border
        ws1.row_dimensions[data_row].height = 18

    col_widths = [35, 14, 14, 12, 12, 12, 12]
    for i, width in enumerate(col_widths, 1):
        ws1.column_dimensions[get_column_letter(i)].width = width

    # ── TAB 2: Data ──
    ws2 = wb.create_sheet("Data")
    ws2.sheet_view.showGridLines = False

    data_cols = ['date'] + list(FRED_SERIES.values())
    data_export = metrics[[c for c in data_cols if c in metrics.columns]].copy()
    data_export['date'] = data_export['date'].dt.strftime('%Y-%m-%d')

    ws2.append(data_export.columns.tolist())
    header_row2 = ws2.max_row
    for col_idx in range(1, len(data_export.columns) + 1):
        cell = ws2.cell(row=header_row2, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
        cell.border = border

    for _, row in data_export.iterrows():
        ws2.append(list(row))
        data_row = ws2.max_row
        for col_idx in range(1, len(data_export.columns) + 1):
            cell = ws2.cell(row=data_row, column=col_idx)
            cell.font = body_font
            cell.alignment = Alignment(horizontal='center')
            cell.border = border

    ws2.column_dimensions['A'].width = 14
    for i in range(2, len(data_export.columns) + 1):
        ws2.column_dimensions[get_column_letter(i)].width = 22

    # ── TAB 3: Flags & Alerts ──
    ws3 = wb.create_sheet("Flags & Alerts")
    ws3.sheet_view.showGridLines = False

    ws3.merge_cells('A1:F1')
    ws3['A1'] = 'Anomaly Detection -- Indicators Exceeding Alert Thresholds'
    ws3['A1'].font = title_font
    ws3['A1'].alignment = Alignment(horizontal='left', vertical='center')
    ws3.row_dimensions[1].height = 28

    ws3.merge_cells('A2:F2')
    status_msg = f"{len(flags_df)} indicator(s) flagged as of {REPORT_DATE}"
    ws3['A2'] = status_msg
    ws3['A2'].font = Font(name='Arial', size=10,
                          color=RED if len(flags_df) > 0 else GREEN, bold=True)
    ws3.row_dimensions[2].height = 18
    ws3.append([])

    if len(flags_df) > 0:
        ws3.append(flags_df.columns.tolist())
        flag_header_row = ws3.max_row
        for col_idx in range(1, len(flags_df.columns) + 1):
            cell = ws3.cell(row=flag_header_row, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center')
            cell.border = border

        for _, row in flags_df.iterrows():
            ws3.append(list(row))
            data_row = ws3.max_row
            for col_idx in range(1, len(flags_df.columns) + 1):
                cell = ws3.cell(row=data_row, column=col_idx)
                cell.font = body_font
                cell.fill = flag_fill
                cell.alignment = Alignment(horizontal='center' if col_idx > 1 else 'left')
                cell.border = border
    else:
        ws3['A4'] = 'No indicators flagged -- all within normal thresholds.'
        ws3['A4'].font = Font(name='Arial', size=11, color=GREEN, bold=True)

    flag_widths = [35, 14, 14, 12, 14, 12]
    for i, width in enumerate(flag_widths, 1):
        ws3.column_dimensions[get_column_letter(i)].width = width

    # ── TAB 4: Run Log ──
    ws4 = wb.create_sheet("Run Log")
    ws4.sheet_view.showGridLines = False
    ws4.merge_cells('A1:C1')
    ws4['A1'] = f'Pipeline Run Log -- {REPORT_DATE}'
    ws4['A1'].font = title_font
    ws4.row_dimensions[1].height = 28
    ws4.append(['Timestamp', 'Level', 'Message'])
    log_header = ws4.max_row
    for col_idx in range(1, 4):
        cell = ws4.cell(row=log_header, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border

    if validation_issues:
        for issue in validation_issues:
            ws4.append([REPORT_DATE, 'WARNING', issue])
    ws4.append([REPORT_DATE, 'INFO',
                f'Pipeline completed -- {len(flags_df)} flag(s) generated'])
    ws4.column_dimensions['A'].width = 14
    ws4.column_dimensions['B'].width = 10
    ws4.column_dimensions['C'].width = 60

    wb.save(OUTPUT_FILE)
    log.info(f"Report saved: {OUTPUT_FILE}")

# ── Main ───────────────────────────────────────────────────────────────────────
def main():
    raw_data = ingest_all_series()
    validated_data, issues = validate_data(raw_data)
    metrics, flags_df = calculate_metrics(validated_data)
    scorecard = build_scorecard(metrics)
    generate_excel_report(scorecard, metrics, flags_df, issues)

    log.info("=" * 55)
    log.info("PIPELINE COMPLETE")
    log.info(f"Output: {OUTPUT_FILE}")
    log.info(f"Log:    {LOG_FILE}")
    log.info("=" * 55)

if __name__ == "__main__":
    main()