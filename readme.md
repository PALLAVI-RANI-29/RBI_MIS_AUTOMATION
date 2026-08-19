# RBI Automated MIS Report Generator
## With ML, Anomaly Detection & NPA Forecasting

![Python](https://img.shields.io/badge/Python-3.14-blue)
![ML](https://img.shields.io/badge/ML-XGBoost%20%7C%20Random%20Forest-green)
![Status](https://img.shields.io/badge/Status-Complete-brightgreen)

---

## Project Overview

An end-to-end automated pipeline that processes
official RBI Non-Performing Assets (NPA) data and
generates comprehensive supervisory MIS reports
with ML-powered risk predictions, anomaly detection,
and time series forecasting.

Built to demonstrate applicability in RBI's
Department of Supervision for automated regulatory
monitoring and policy analytics.

---

## Key Features

- **Data Engineering** — Automated ingestion,
  cleaning and validation of 1800+ rows of
  official RBI NPA data (2005-2025)

- **Anomaly Detection** — Dual method approach:
  Z-Score (statistical) + Isolation Forest
  (unsupervised ML) flagging 289 anomalous
  bank-year combinations

- **ML Risk Prediction** — XGBoost classifier
  achieving 99.16% accuracy in predicting
  High Risk banks requiring supervisory attention

- **K-Means Clustering** — Automatic segmentation
  of banks into 3 risk profiles without manual
  thresholds

- **ARIMA Forecasting** — Time series model
  projecting sector NPA trends for 2026-2028

- **Automated Reporting** — Generates formatted
  5-sheet Excel MIS report + PDF executive summary
  with AI-generated supervisory insights

- **Professional Logging** — Complete audit trail
  of every pipeline step with timestamps

---

## Tech Stack

| Category | Tools |
|---|---|
| Data Processing | Pandas, NumPy |
| Machine Learning | Scikit-learn, XGBoost |
| Statistical Analysis | SciPy, Statsmodels |
| Visualization | Matplotlib, Seaborn |
| Excel Reporting | OpenPyXL, XlsxWriter |
| PDF Generation | FPDF2 |
| Logging | Python logging module |

---

## Project Structure
RBI_MIS_Automation/

├── data/

│   └── NPA_Clean.xlsx        # RBI NPA data (2005-2025)

├── output/

│   ├── RBI_NPA_MIS_Report_YYYY-MM-DD.xlsx

│   └── RBI_NPA_MIS_Report_YYYY-MM-DD.pdf

├── charts/

│   ├── npa_trend.png

│   ├── top10_banks.png

│   ├── risk_distribution.png

│   ├── anomaly_detection.png

│   ├── npa_forecast.png

│   └── feature_importance.png

├── logs/

│   └── mis_log_YYYY-MM-DD.txt

├── rbi_mis_automation.py     # Main pipeline script

└── README.md
---

## Pipeline Flow
Raw Excel Data

|

v

Data Validation & Cleaning

|

v

MIS Metrics Calculation

(NPA Growth, Recovery Rate,

Net NPA Ratio, Stress Score)

|

v

Anomaly Detection

(Z-Score + Isolation Forest)

|

v

K-Means Risk Clustering

|

v

ML Risk Prediction

(Random Forest + XGBoost)

|

v

ARIMA NPA Forecasting

|

v

Chart Generation (6 charts)

|

v

Excel Report (5 sheets)

|

v

PDF Executive Summary

---

## Results

| Metric | Value |
|---|---|
| Data Points Processed | 1,786 bank-year records |
| Years Covered | 2005 - 2025 |
| Anomalies Detected | 289 |
| ML Model Accuracy | 99.16% (XGBoost) |
| High Risk Banks Identified | 39 |
| NPA Forecast Years | 2026, 2027, 2028 |

---

## How to Run

### Prerequisites
```bash
python -m pip install pandas numpy openpyxl 
matplotlib seaborn scipy fpdf2 scikit-learn 
statsmodels xgboost xlsxwriter
```

### Run Pipeline
```bash
python rbi_mis_automation.py
```

### Output
- Excel report in `/output/` folder
- PDF report in `/output/` folder
- Charts in `/charts/` folder
- Logs in `/logs/` folder

---

## Data Source

Official RBI NPA Data — Movement of
Non-Performing Assets of Scheduled
Commercial Banks
Source: Reserve Bank of India DBIE Portal
(https://dbie.rbi.org.in)

---

## Author
PALLAVI RANI
B.Tech Computer Science & IT
Skills: Python, Power BI, SQL, Machine Learning,
Data Analytics
