# Financial Indicators Report Pipeline
## Automated Data Ingestion, Validation & Excel Report Generation

**Data Source:** Federal Reserve Bank of St. Louis (FRED)  
**Tools:** Python, pandas, openpyxl, requests, logging  

---

## Project Summary

An automated Python pipeline that ingests live financial data from the FRED
API, validates inputs, calculates period-over-period metrics, flags anomalies
against configurable thresholds, and generates a formatted multi-tab Excel
report with a full audit log. The pipeline runs as a standalone script with
no manual intervention required.

This project demonstrates workflow automation, data validation, anomaly
detection, and production-oriented Python development in a financial
analytics context.

---

## Pipeline Architecture

| Step | Function | Description |
|---|---|---|
| 1 | Data Ingestion | Pulls 6 FRED series via API, resamples to monthly |
| 2 | Data Validation | Checks for missing values, logs warnings |
| 3 | Metrics Calculation | Computes MoM and YoY changes, flags anomalies |
| 4 | Report Generation | Writes formatted 4-tab Excel workbook |
| 5 | Audit Logging | Timestamped log file written to /logs |

---

## Indicators Monitored

| FRED Series | Indicator | Frequency | Alert Threshold |
|---|---|---|---|
| FEDFUNDS | Federal Funds Rate (%) | Monthly | 0.25pp MoM |
| CPIAUCSL | Consumer Price Index | Monthly | 0.50 MoM |
| UNRATE | Unemployment Rate (%) | Monthly | 0.20pp MoM |
| TOTALSL | Total Consumer Credit ($M) | Monthly | $1M MoM |
| DRCCLACBS | CC Delinquency Rate (%) | Quarterly | 0.10pp MoM |
| TERMCBCCALLNS | CC Interest Rate (%) | Quarterly | 0.25pp MoM |

---

## Report Output

The pipeline generates a date-stamped Excel workbook with four tabs:

- **Scorecard** -- Latest value, prior month, MoM change, year ago, YoY change per indicator
- **Data** -- Full monthly time series for all indicators
- **Flags & Alerts** -- Indicators exceeding alert thresholds, highlighted with direction and status
- **Run Log** -- Timestamped audit trail of pipeline execution including data quality warnings

---

## How to Run

```bash
python financial_report_pipeline.py
```

Output files written to:
- `output/Financial_Indicators_Report_YYYY-MM-DD.xlsx`
- `logs/pipeline_run_YYYY-MM-DD.log`

---

## Repository Structure

    financial-report-pipeline/
        financial_report_pipeline.py
        notebooks/
            02_financial_report_pipeline.ipynb
        output/
            Financial_Indicators_Report_2026-04-28.xlsx
        logs/
            pipeline_run_2026-04-28.log
        README.md

---

## Data Source

Federal Reserve Bank of St. Louis (FRED). All series publicly available
at fred.stlouisfed.org. No API key required for public series.

---

*Analysis conducted by Joshua Adams | github.com/jairaye/financial-report-pipeline*
