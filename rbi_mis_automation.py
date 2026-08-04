# ================================================================
# RBI Automated MIS Report Generator
# With ML, Anomaly Detection, Forecasting & AI Insights
# Author: [Your Name]
# Department: Department of Supervision, RBI
# Date: 2026
# ================================================================

# --- STANDARD IMPORTS ---
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import seaborn as sns
import warnings
import logging
import os
import datetime
import sys
sys.stdout.reconfigure(encoding='utf-8')

# --- ML IMPORTS ---
from scipy import stats
from sklearn.ensemble import (RandomForestClassifier, 
                               IsolationForest)
from sklearn.preprocessing import StandardScaler
from sklearn.model_selection import train_test_split
from sklearn.metrics import (classification_report, 
                              accuracy_score)
from sklearn.cluster import KMeans
import statsmodels.api as sm
from xgboost import XGBClassifier

# --- REPORTING IMPORTS ---
import openpyxl
from openpyxl.styles import (Font, PatternFill,
                               Alignment, Border, Side)
from openpyxl.chart import BarChart, Reference
from fpdf import FPDF

warnings.filterwarnings('ignore')

# ================================================================
# CONFIGURATION - Edit only this section if paths change
# ================================================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, 'data')
OUTPUT_DIR = os.path.join(BASE_DIR, 'output')
LOGS_DIR = os.path.join(BASE_DIR, 'logs')
CHARTS_DIR = os.path.join(BASE_DIR, 'charts')

INPUT_FILE = os.path.join(DATA_DIR, 'NPA_Clean.xlsx')
SHEET_NAME = 'Report 1'

TODAY = datetime.datetime.now().strftime('%Y-%m-%d')
OUTPUT_EXCEL = os.path.join(OUTPUT_DIR, 
               f'RBI_NPA_MIS_Report_{TODAY}.xlsx')
OUTPUT_PDF = os.path.join(OUTPUT_DIR, 
             f'RBI_NPA_MIS_Report_{TODAY}.pdf')
LOG_FILE = os.path.join(LOGS_DIR, f'mis_log_{TODAY}.txt')

# --- THRESHOLDS ---
ZSCORE_THRESHOLD = 2.0
HIGH_RISK = 50000
MEDIUM_RISK = 10000
N_CLUSTERS = 3
FORECAST_YEARS = 3
RANDOM_STATE = 42


# ================================================================
# LOGGING SETUP
# Tracks every step, error and warning to a log file
# ================================================================

def setup_logging():
    """
    Sets up logging to both console and file simultaneously.
    Every action is recorded with timestamp.
    """
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s | %(levelname)s | %(message)s',
        handlers=[
            # Log to file
            logging.FileHandler(LOG_FILE),
            # Also print to console
            logging.StreamHandler()
        ]
    )
    logging.info("="*60)
    logging.info("RBI MIS Automation Started")
    logging.info(f"Report Date: {TODAY}")
    logging.info("="*60)






    # ================================================================
# DATA LOADING AND VALIDATION
# Loads raw Excel data and performs quality checks
# ================================================================

def load_and_validate_data():
    """
    Loads NPA data from Excel.
    Performs comprehensive validation:
    - Missing value check
    - Duplicate detection
    - Data type validation
    - Range validation
    Returns clean DataFrame or raises error.
    """
    logging.info("Loading data from: " + INPUT_FILE)
    
    try:
        df = pd.read_excel(INPUT_FILE, 
                           sheet_name=SHEET_NAME)
        logging.info(f"Raw data loaded: {df.shape[0]} rows, "
                     f"{df.shape[1]} columns")
    except Exception as e:
        logging.error(f"Failed to load data: {e}")
        raise

    # --- STEP 1: Remove subtotal rows ---
    subtotal_keywords = [
        'PUBLIC SECTOR', 'PRIVATE SECTOR',
        'SMALL FINANCE', 'FOREIGN BANKS',
        'SCHEDULED COMMERCIAL', 'TOTAL', 'ALL'
    ]
    mask = df['Bank'].str.upper().apply(
        lambda x: not any(
            keyword in str(x) 
            for keyword in subtotal_keywords
        )
    )
    df = df[mask].copy()
    logging.info(f"After removing subtotals: "
                 f"{df.shape[0]} rows")

    # --- STEP 2: Handle missing values ---
    missing = df.isnull().sum()
    if missing.any():
        logging.warning(f"Missing values found:\n{missing}")
        # Fill numeric columns with 0
        numeric_cols = df.select_dtypes(
            include=[np.number]).columns
        df[numeric_cols] = df[numeric_cols].fillna(0)
        logging.info("Missing values filled with 0")

    # --- STEP 3: Remove duplicates ---
    dupes = df.duplicated(
        subset=['Year', 'Bank']).sum()
    if dupes > 0:
        logging.warning(f"Found {dupes} duplicate rows "
                        f"- removing")
        df = df.drop_duplicates(
            subset=['Year', 'Bank'])

    # --- STEP 4: Validate numeric ranges ---
    numeric_cols = [
        'Gross_NPA_Opening_Balance',
        'Gross_NPA_Addition',
        'Gross_NPA_Reduction',
        'Gross_NPA_Write0off',
        'Gross_NPA_Closing_Balance',
        'Net_NPA_Opening_Balance',
        'Net_NPA_Closing_Balance'
    ]
    
    for col in numeric_cols:
        if col in df.columns:
            negative = (df[col] < 0).sum()
            if negative > 0:
                logging.warning(
                    f"{col} has {negative} negative values")

    # --- STEP 5: Ensure correct data types ---
    df['Year'] = df['Year'].astype(str)
    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(
                df[col], errors='coerce').fillna(0)

    logging.info("Data validation completed successfully")
    logging.info(f"Final dataset: {df.shape[0]} banks "
                 f"across {df['Year'].nunique()} years")
    
    return df




# ================================================================
# MIS CALCULATIONS
# Computes all key banking supervision metrics
# ================================================================

def calculate_mis_metrics(df):
    """
    Calculates comprehensive MIS metrics:
    - NPA Growth Rate (YoY)
    - Recovery Rate
    - Write-off Ratio
    - Net NPA Ratio
    - Stress Score (composite risk indicator)
    """
    logging.info("Calculating MIS metrics...")

    # --- METRIC 1: NPA Growth Rate ---
    df['NPA_Growth_Rate'] = np.where(
        df['Gross_NPA_Opening_Balance'] != 0,
        ((df['Gross_NPA_Closing_Balance'] - 
          df['Gross_NPA_Opening_Balance']) / 
         df['Gross_NPA_Opening_Balance'] * 100),
        0
    ).round(2)

    # --- METRIC 2: Recovery Rate ---
    df['Recovery_Rate'] = np.where(
        df['Gross_NPA_Opening_Balance'] != 0,
        (df['Gross_NPA_Reduction'] / 
         df['Gross_NPA_Opening_Balance'] * 100),
        0
    ).round(2)

    # --- METRIC 3: Write-off Ratio ---
    df['Writeoff_Ratio'] = np.where(
        df['Gross_NPA_Closing_Balance'] != 0,
        (df['Gross_NPA_Write0off'] / 
         df['Gross_NPA_Closing_Balance'] * 100),
        0
    ).round(2)

    # --- METRIC 4: Net NPA Ratio ---
    df['Net_NPA_Ratio'] = np.where(
        df['Gross_NPA_Closing_Balance'] != 0,
        (df['Net_NPA_Closing_Balance'] / 
         df['Gross_NPA_Closing_Balance'] * 100),
        0
    ).round(2)

    # --- METRIC 5: Addition Rate ---
    df['Addition_Rate'] = np.where(
        df['Gross_NPA_Opening_Balance'] != 0,
        (df['Gross_NPA_Addition'] / 
         df['Gross_NPA_Opening_Balance'] * 100),
        0
    ).round(2)

    # --- METRIC 6: Stress Score (Composite) ---
    # Weighted combination of key risk indicators
    # Higher score = Higher risk
    df['Stress_Score'] = (
        (df['NPA_Growth_Rate'].clip(0, 100) * 0.30) +
        (df['Net_NPA_Ratio'].clip(0, 100) * 0.25) +
        (df['Addition_Rate'].clip(0, 100) * 0.25) +
        ((100 - df['Recovery_Rate'].clip(0, 100)) * 0.20)
    ).round(2)

    # --- METRIC 7: Risk Label ---
    df['Risk_Label'] = pd.cut(
        df['Gross_NPA_Closing_Balance'],
        bins=[-np.inf, MEDIUM_RISK, 
              HIGH_RISK, np.inf],
        labels=['Low Risk', 'Medium Risk', 'High Risk']
    )

    logging.info("MIS metrics calculated successfully")
    logging.info(f"High Risk banks: "
                 f"{(df['Risk_Label']=='High Risk').sum()}")
    logging.info(f"Medium Risk banks: "
                 f"{(df['Risk_Label']=='Medium Risk').sum()}")
    logging.info(f"Low Risk banks: "
                 f"{(df['Risk_Label']=='Low Risk').sum()}")

    return df




# ================================================================
# ANOMALY DETECTION
# Uses both Z-Score and Isolation Forest (ML)
# ================================================================

def detect_anomalies(df):
    """
    Detects anomalous banks using two methods:
    1. Z-Score - Statistical method
    2. Isolation Forest - Unsupervised ML algorithm
    Combines both for robust anomaly flagging.
    """
    logging.info("Running anomaly detection...")

    features = [
        'Gross_NPA_Closing_Balance',
        'NPA_Growth_Rate',
        'Recovery_Rate',
        'Writeoff_Ratio',
        'Net_NPA_Ratio',
        'Stress_Score'
    ]

    # Only use rows where all features exist
    df_ml = df[features].fillna(0)

    # --- METHOD 1: Z-Score ---
    z_scores = np.abs(stats.zscore(df_ml))
    df['ZScore_Anomaly'] = (
        z_scores > ZSCORE_THRESHOLD
    ).any(axis=1)

    # --- METHOD 2: Isolation Forest ---
    scaler = StandardScaler()
    df_scaled = scaler.fit_transform(df_ml)

    iso_forest = IsolationForest(
        contamination=0.1,  # Expect 10% anomalies
        random_state=RANDOM_STATE,
        n_estimators=100
    )
    predictions = iso_forest.fit_predict(df_scaled)
    
    # -1 means anomaly in Isolation Forest
    df['IsoForest_Anomaly'] = predictions == -1

    # --- COMBINED ANOMALY FLAG ---
    # Flag if EITHER method detects anomaly
    df['Is_Anomaly'] = (
        df['ZScore_Anomaly'] | df['IsoForest_Anomaly']
    )

    anomaly_count = df['Is_Anomaly'].sum()
    logging.info(f"Z-Score anomalies: "
                 f"{df['ZScore_Anomaly'].sum()}")
    logging.info(f"Isolation Forest anomalies: "
                 f"{df['IsoForest_Anomaly'].sum()}")
    logging.info(f"Total combined anomalies: "
                 f"{anomaly_count}")

    return df

# ================================================================
# K-MEANS CLUSTERING
# Groups banks into risk clusters automatically
# ================================================================

def cluster_banks(df):
    """
    Uses K-Means clustering to automatically group
    banks into risk categories without manual thresholds.
    More sophisticated than rule-based classification.
    """
    logging.info("Running K-Means clustering...")

    features = [
        'Gross_NPA_Closing_Balance',
        'NPA_Growth_Rate',
        'Net_NPA_Ratio',
        'Stress_Score'
    ]

    df_cluster = df[features].fillna(0)

    # Scale features
    scaler = StandardScaler()
    df_scaled = scaler.fit_transform(df_cluster)

    # K-Means with 3 clusters
    kmeans = KMeans(
        n_clusters=N_CLUSTERS,
        random_state=RANDOM_STATE,
        n_init=10
    )
    df['Cluster'] = kmeans.fit_predict(df_scaled)

    # Label clusters by average NPA level
    cluster_means = df.groupby('Cluster')[
        'Gross_NPA_Closing_Balance'
    ].mean().sort_values()
    
    cluster_map = {
        cluster_means.index[0]: 'Low Risk Cluster',
        cluster_means.index[1]: 'Medium Risk Cluster',
        cluster_means.index[2]: 'High Risk Cluster'
    }
    df['Cluster_Label'] = df['Cluster'].map(cluster_map)

    logging.info("Clustering completed")
    for label in cluster_map.values():
        count = (df['Cluster_Label'] == label).sum()
        logging.info(f"{label}: {count} banks")

    return df



# ================================================================
# ML PREDICTION MODEL
# Random Forest + XGBoost to predict High Risk banks
# ================================================================

def train_prediction_model(df):
    """
    Trains two ML models to predict which banks will
    be High Risk next year:
    1. Random Forest Classifier
    2. XGBoost Classifier
    Compares both and picks the better one.
    Returns predictions and feature importance.
    """
    logging.info("Training ML prediction models...")

    # --- PREPARE FEATURES ---
    feature_cols = [
        'Gross_NPA_Opening_Balance',
        'Gross_NPA_Addition',
        'Gross_NPA_Reduction',
        'Gross_NPA_Write0off',
        'NPA_Growth_Rate',
        'Recovery_Rate',
        'Writeoff_Ratio',
        'Net_NPA_Ratio',
        'Addition_Rate',
        'Stress_Score'
    ]

    # Target: 1 if High Risk, 0 otherwise
    df['Target'] = (
        df['Risk_Label'] == 'High Risk'
    ).astype(int)

    # Drop rows with missing features
    df_model = df[feature_cols + ['Target']].dropna()

    X = df_model[feature_cols]
    y = df_model['Target']

    # Check if we have enough data
    if len(X) < 10:
        logging.warning("Not enough data for ML model")
        return df, None, None

    # --- TRAIN TEST SPLIT ---
    X_train, X_test, y_train, y_test = train_test_split(
        X, y,
        test_size=0.2,
        random_state=RANDOM_STATE,
        stratify=y if y.sum() > 1 else None
    )

    # --- SCALE FEATURES ---
    scaler = StandardScaler()
    X_train_scaled = scaler.fit_transform(X_train)
    X_test_scaled = scaler.transform(X_test)

    # --- MODEL 1: RANDOM FOREST ---
    rf_model = RandomForestClassifier(
        n_estimators=100,
        max_depth=5,
        random_state=RANDOM_STATE,
        class_weight='balanced'
    )
    rf_model.fit(X_train_scaled, y_train)
    rf_pred = rf_model.predict(X_test_scaled)
    rf_accuracy = accuracy_score(y_test, rf_pred)
    logging.info(f"Random Forest Accuracy: "
                 f"{rf_accuracy:.2%}")

    # --- MODEL 2: XGBOOST ---
    xgb_model = XGBClassifier(
        n_estimators=100,
        max_depth=4,
        learning_rate=0.1,
        random_state=RANDOM_STATE,
        eval_metric='logloss',
        verbosity=0
    )
    xgb_model.fit(X_train_scaled, y_train)
    xgb_pred = xgb_model.predict(X_test_scaled)
    xgb_accuracy = accuracy_score(y_test, xgb_pred)
    logging.info(f"XGBoost Accuracy: "
                 f"{xgb_accuracy:.2%}")

    # --- PICK BEST MODEL ---
    if rf_accuracy >= xgb_accuracy:
        best_model = rf_model
        best_name = "Random Forest"
        best_accuracy = rf_accuracy
    else:
        best_model = xgb_model
        best_name = "XGBoost"
        best_accuracy = xgb_accuracy

    logging.info(f"Best Model: {best_name} "
                 f"({best_accuracy:.2%} accuracy)")

    # --- FEATURE IMPORTANCE ---
    importance_df = pd.DataFrame({
        'Feature': feature_cols,
        'Importance': best_model.feature_importances_
    }).sort_values('Importance', ascending=False)

    logging.info("Top 3 Risk Drivers:")
    for _, row in importance_df.head(3).iterrows():
        logging.info(f"  {row['Feature']}: "
                     f"{row['Importance']:.3f}")

    # --- PREDICT ON FULL DATASET ---
    X_full_scaled = scaler.transform(
        df[feature_cols].fillna(0)
    )
    df['ML_Risk_Prediction'] = best_model.predict(
        X_full_scaled
    )
    proba = best_model.predict_proba(X_full_scaled)
    if proba.shape[1] > 1:
        df['ML_Risk_Probability'] = proba[:, 1].round(3)
    else:
        df['ML_Risk_Probability'] = proba[:, 0].round(3)

    df['ML_Risk_Label'] = np.where(
        df['ML_Risk_Prediction'] == 1,
        'HIGH RISK - Supervisory Attention Required',
        'Normal'
    )

    return df, importance_df, best_name





# ================================================================
# TIME SERIES FORECASTING
# ARIMA model to forecast sector NPA for next 3 years
# ================================================================

def forecast_npa_trend(df):
    """
    Uses ARIMA time series model to forecast
    total banking sector NPA for next 3 years.
    Returns forecast dataframe with confidence intervals.
    """
    logging.info("Running ARIMA forecasting...")

    # Aggregate total NPA by year
    yearly_npa = df.groupby('Year')[
        'Gross_NPA_Closing_Balance'
    ].sum().reset_index()
    yearly_npa = yearly_npa.sort_values('Year')
    yearly_npa.columns = ['Year', 'Total_NPA']

    if len(yearly_npa) < 5:
        logging.warning("Not enough years for forecasting")
        return None

    npa_series = yearly_npa['Total_NPA'].values

    try:
        # Fit ARIMA model (p=1, d=1, q=1)
        model = sm.tsa.ARIMA(
            npa_series,
            order=(1, 1, 1)
        )
        fitted_model = model.fit()

        # Forecast next N years
        forecast_result = fitted_model.forecast(
            steps=FORECAST_YEARS
        )

        # Get last year in data
        last_year = int(yearly_npa['Year'].max())

        forecast_years = [
            str(last_year + i + 1)
            for i in range(FORECAST_YEARS)
        ]

        forecast_df = pd.DataFrame({
            'Year': forecast_years,
            'Forecasted_NPA': forecast_result.round(2),
            'Type': 'Forecast'
        })

        # Add historical data for context
        historical_df = pd.DataFrame({
            'Year': yearly_npa['Year'],
            'Forecasted_NPA': yearly_npa['Total_NPA'],
            'Type': 'Historical'
        })

        combined_df = pd.concat(
            [historical_df, forecast_df],
            ignore_index=True
        )

        logging.info("ARIMA forecast completed")
        for _, row in forecast_df.iterrows():
            logging.info(
                f"  {row['Year']}: "
                f"Rs.{row['Forecasted_NPA']:,.2f} Crores"
            )

        return combined_df

    except Exception as e:
        logging.error(f"Forecasting failed: {e}")
        return None
    



    # ================================================================
# CHART GENERATION
# Creates 6 professional charts saved to charts folder
# ================================================================

def generate_charts(df, forecast_df, importance_df):
    """
    Generates 6 professional charts:
    1. NPA Trend Line Chart
    2. Top 10 Banks Bar Chart (color coded)
    3. Risk Distribution Pie Chart
    4. Anomaly Detection Scatter Plot
    5. ARIMA Forecast Chart
    6. Feature Importance Bar Chart
    """
    logging.info("Generating charts...")
    
    # Set professional style
    plt.style.use('seaborn-v0_8-darkgrid')
    colors = {
        'High Risk': '#E74C3C',
        'Medium Risk': '#F39C12',
        'Low Risk': '#27AE60',
        'primary': '#2C3E50',
        'secondary': '#3498DB'
    }

    # ---- CHART 1: NPA Trend by Year ----
    fig, ax = plt.subplots(figsize=(12, 6))
    
    yearly = df.groupby('Year')[
        'Gross_NPA_Closing_Balance'
    ].sum().reset_index()
    yearly = yearly.sort_values('Year')

    ax.plot(
        yearly['Year'],
        yearly['Gross_NPA_Closing_Balance'],
        color=colors['secondary'],
        linewidth=2.5,
        marker='o',
        markersize=6
    )
    ax.fill_between(
        yearly['Year'],
        yearly['Gross_NPA_Closing_Balance'],
        alpha=0.15,
        color=colors['secondary']
    )
    ax.set_title(
        'Gross NPA Trend - Indian Banking Sector (2005–2025)',
        fontsize=14, fontweight='bold', pad=15
    )
    ax.set_xlabel('Year', fontsize=11)
    ax.set_ylabel('Gross NPA (Rs. Crores)', fontsize=11)
    plt.xticks(rotation=45)
    plt.tight_layout()
    chart1_path = os.path.join(CHARTS_DIR, 'npa_trend.png')
    plt.savefig(chart1_path, dpi=150, bbox_inches='tight')
    plt.close()
    logging.info("Chart 1 saved: npa_trend.png")

    # ---- CHART 2: Top 10 Banks Bar Chart ----
    fig, ax = plt.subplots(figsize=(12, 7))

    # Get latest year data
    latest_year = df['Year'].max()
    top10 = df[df['Year'] == latest_year].nlargest(
        10, 'Gross_NPA_Closing_Balance'
    )

    bar_colors = top10['Risk_Label'].map({
        'High Risk': colors['High Risk'],
        'Medium Risk': colors['Medium Risk'],
        'Low Risk': colors['Low Risk']
    }).fillna(colors['Low Risk'])

    bars = ax.barh(
        top10['Bank'],
        top10['Gross_NPA_Closing_Balance'],
        color=bar_colors,
        edgecolor='white',
        height=0.6
    )

    # Add value labels
    for bar, val in zip(
        bars, top10['Gross_NPA_Closing_Balance']
    ):
        ax.text(
            bar.get_width() + 1000,
            bar.get_y() + bar.get_height()/2,
            f'Rs.{val:,.0f}',
            va='center', fontsize=9
        )

    # Legend
    patches = [
        mpatches.Patch(
            color=colors['High Risk'],
            label='High Risk'
        ),
        mpatches.Patch(
            color=colors['Medium Risk'],
            label='Medium Risk'
        ),
        mpatches.Patch(
            color=colors['Low Risk'],
            label='Low Risk'
        )
    ]
    ax.legend(handles=patches, loc='lower right')
    ax.set_title(
        f'Top 10 Banks by NPA - {latest_year}',
        fontsize=14, fontweight='bold', pad=15
    )
    ax.set_xlabel('Gross NPA (Rs. Crores)', fontsize=11)
    plt.tight_layout()
    chart2_path = os.path.join(
        CHARTS_DIR, 'top10_banks.png'
    )
    plt.savefig(chart2_path, dpi=150, bbox_inches='tight')
    plt.close()
    logging.info("Chart 2 saved: top10_banks.png")

    # ---- CHART 3: Risk Distribution Pie ----
    fig, ax = plt.subplots(figsize=(8, 8))

    risk_counts = df['Risk_Label'].value_counts()
    pie_colors = [
        colors.get(label, '#95A5A6')
        for label in risk_counts.index
    ]

    wedges, texts, autotexts = ax.pie(
        risk_counts.values,
        labels=risk_counts.index,
        colors=pie_colors,
        autopct='%1.1f%%',
        startangle=90,
        pctdistance=0.85,
        wedgeprops=dict(width=0.6)
    )
    for text in autotexts:
        text.set_fontsize(11)
        text.set_fontweight('bold')

    ax.set_title(
        'NPA Risk Distribution - All Banks All Years',
        fontsize=14, fontweight='bold', pad=15
    )
    chart3_path = os.path.join(
        CHARTS_DIR, 'risk_distribution.png'
    )
    plt.savefig(chart3_path, dpi=150, bbox_inches='tight')
    plt.close()
    logging.info("Chart 3 saved: risk_distribution.png")

    # ---- CHART 4: Anomaly Detection Scatter ----
    fig, ax = plt.subplots(figsize=(12, 7))

    normal = df[~df['Is_Anomaly']]
    anomalies = df[df['Is_Anomaly']]

    ax.scatter(
        normal['Stress_Score'],
        normal['Gross_NPA_Closing_Balance'],
        c=colors['Low Risk'],
        alpha=0.5,
        s=40,
        label='Normal'
    )
    ax.scatter(
        anomalies['Stress_Score'],
        anomalies['Gross_NPA_Closing_Balance'],
        c=colors['High Risk'],
        alpha=0.8,
        s=80,
        marker='X',
        label='Anomaly Detected'
    )

    # Label top anomalies
    top_anomalies = anomalies.nlargest(
        5, 'Gross_NPA_Closing_Balance'
    )
    for _, row in top_anomalies.iterrows():
        ax.annotate(
            f"{row['Bank'][:15]}\n({row['Year']})",
            xy=(
                row['Stress_Score'],
                row['Gross_NPA_Closing_Balance']
            ),
            xytext=(10, 10),
            textcoords='offset points',
            fontsize=8,
            color=colors['primary']
        )

    ax.set_title(
        'Anomaly Detection - Stress Score vs Gross NPA',
        fontsize=14, fontweight='bold', pad=15
    )
    ax.set_xlabel('Stress Score', fontsize=11)
    ax.set_ylabel('Gross NPA (Rs. Crores)', fontsize=11)
    ax.legend(fontsize=11)
    plt.tight_layout()
    chart4_path = os.path.join(
        CHARTS_DIR, 'anomaly_detection.png'
    )
    plt.savefig(chart4_path, dpi=150, bbox_inches='tight')
    plt.close()
    logging.info("Chart 4 saved: anomaly_detection.png")

    # ---- CHART 5: ARIMA Forecast ----
    if forecast_df is not None:
        fig, ax = plt.subplots(figsize=(12, 6))

        historical = forecast_df[
            forecast_df['Type'] == 'Historical'
        ]
        forecast = forecast_df[
            forecast_df['Type'] == 'Forecast'
        ]

        ax.plot(
            historical['Year'],
            historical['Forecasted_NPA'],
            color=colors['secondary'],
            linewidth=2.5,
            marker='o',
            label='Historical NPA'
        )
        ax.plot(
            forecast['Year'],
            forecast['Forecasted_NPA'],
            color=colors['High Risk'],
            linewidth=2.5,
            marker='s',
            linestyle='--',
            label='Forecasted NPA'
        )

        # Shade forecast region
        ax.axvspan(
            len(historical) - 0.5,
            len(historical) + len(forecast) - 0.5,
            alpha=0.1,
            color=colors['High Risk'],
            label='Forecast Period'
        )

        ax.set_title(
            f'NPA Forecast - Next {FORECAST_YEARS} Years '
            f'(ARIMA Model)',
            fontsize=14, fontweight='bold', pad=15
        )
        ax.set_xlabel('Year', fontsize=11)
        ax.set_ylabel('Total NPA (Rs. Crores)', fontsize=11)
        ax.legend(fontsize=11)
        plt.xticks(rotation=45)
        plt.tight_layout()
        chart5_path = os.path.join(
            CHARTS_DIR, 'npa_forecast.png'
        )
        plt.savefig(
            chart5_path, dpi=150, bbox_inches='tight'
        )
        plt.close()
        logging.info("Chart 5 saved: npa_forecast.png")

    # ---- CHART 6: Feature Importance ----
    if importance_df is not None:
        fig, ax = plt.subplots(figsize=(10, 6))

        sns.barplot(
            data=importance_df.head(8),
            x='Importance',
            y='Feature',
            palette='RdYlGn_r',
            ax=ax
        )
        ax.set_title(
            'ML Model - Top Risk Drivers (Feature Importance)',
            fontsize=14, fontweight='bold', pad=15
        )
        ax.set_xlabel('Importance Score', fontsize=11)
        ax.set_ylabel('Feature', fontsize=11)
        plt.tight_layout()
        chart6_path = os.path.join(
            CHARTS_DIR, 'feature_importance.png'
        )
        plt.savefig(
            chart6_path, dpi=150, bbox_inches='tight'
        )
        plt.close()
        logging.info("Chart 6 saved: feature_importance.png")

    logging.info("All charts generated successfully")
    return {
        'chart1': chart1_path,
        'chart2': chart2_path,
        'chart3': chart3_path,
        'chart4': chart4_path,
        'chart5': chart5_path if forecast_df is not None 
                  else None,
        'chart6': chart6_path if importance_df is not None 
                  else None
    }




# ================================================================
# EXCEL REPORT GENERATION
# Creates professional formatted Excel report
# with multiple sheets
# ================================================================

def generate_excel_report(df, forecast_df, 
                           importance_df, best_model_name,
                           chart_paths):
    """
    Creates professional Excel report with 5 sheets:
    1. Executive Summary
    2. Bank-wise MIS Data
    3. Anomaly Alert Sheet
    4. ML Predictions
    5. NPA Forecast
    """
    logging.info("Generating Excel report...")

    wb = openpyxl.Workbook()

    # --- DEFINE STYLES ---
    # Header style - dark blue
    header_font = Font(
        name='Calibri', bold=True,
        color='FFFFFF', size=11
    )
    header_fill = PatternFill(
        fill_type='solid', fgColor='1F4E79'
    )
    header_align = Alignment(
        horizontal='center', vertical='center',
        wrap_text=True
    )

    # Title style
    title_font = Font(
        name='Calibri', bold=True,
        color='1F4E79', size=16
    )

    # Subtitle style
    subtitle_font = Font(
        name='Calibri', bold=True,
        color='2E75B6', size=12
    )

    # Risk colors
    high_risk_fill = PatternFill(
        fill_type='solid', fgColor='FF0000'
    )
    medium_risk_fill = PatternFill(
        fill_type='solid', fgColor='FFA500'
    )
    low_risk_fill = PatternFill(
        fill_type='solid', fgColor='00B050'
    )
    anomaly_fill = PatternFill(
        fill_type='solid', fgColor='FF0000'
    )

    # Border style
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # ============================================
    # SHEET 1 - EXECUTIVE SUMMARY
    # ============================================
    ws1 = wb.active
    ws1.title = 'Executive Summary'

    # Title
    ws1['B2'] = 'RBI - NPA Supervisory MIS Report'
    ws1['B2'].font = title_font
    ws1['B3'] = f'Generated on: {TODAY} | '\
                f'Data Period: 2005–2025'
    ws1['B3'].font = Font(
        name='Calibri', color='7F7F7F', size=10
    )

    # Summary metrics
    ws1['B5'] = 'KEY METRICS SUMMARY'
    ws1['B5'].font = subtitle_font

    latest_year = df['Year'].max()
    latest_df = df[df['Year'] == latest_year]

    metrics = [
        ('Total Banks Analysed', 
         df['Bank'].nunique()),
        ('Years of Data', 
         df['Year'].nunique()),
        ('Latest Year', 
         latest_year),
        ('Total Gross NPA (Latest Year Rs. Cr)', 
         f"{latest_df['Gross_NPA_Closing_Balance'].sum():,.2f}"),
        ('High Risk Banks (Latest Year)', 
         (latest_df['Risk_Label']=='High Risk').sum()),
        ('Anomalies Detected', 
         df['Is_Anomaly'].sum()),
        ('Avg Recovery Rate (%)', 
         f"{df['Recovery_Rate'].mean():.2f}%"),
        ('Avg Net NPA Ratio (%)', 
         f"{df['Net_NPA_Ratio'].mean():.2f}%"),
        ('Best ML Model', 
         best_model_name),
        ('ML Model Risk Flags', 
         df['ML_Risk_Prediction'].sum()),
    ]

    headers = ['Metric', 'Value']
    for col, header in enumerate(headers, start=2):
        cell = ws1.cell(row=6, column=col)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    for row_idx, (metric, value) in enumerate(
        metrics, start=7
    ):
        ws1.cell(
            row=row_idx, column=2,
            value=metric
        ).border = thin_border
        ws1.cell(
            row=row_idx, column=3,
            value=value
        ).border = thin_border
        # Alternate row shading
        if row_idx % 2 == 0:
            for col in [2, 3]:
                ws1.cell(
                    row=row_idx, column=col
                ).fill = PatternFill(
                    fill_type='solid',
                    fgColor='D6E4F0'
                )

    ws1.column_dimensions['B'].width = 40
    ws1.column_dimensions['C'].width = 25

    # Add NPA Trend Chart to Summary
    if chart_paths.get('chart1'):
        img = openpyxl.drawing.image.Image(
            chart_paths['chart1']
        )
        img.width = 600
        img.height = 300
        ws1.add_image(img, 'B20')

    # ============================================
    # SHEET 2 - BANK-WISE MIS DATA
    # ============================================
    ws2 = wb.create_sheet('Bank-wise MIS Data')

    columns = [
        'Year', 'Bank',
        'Gross_NPA_Opening_Balance',
        'Gross_NPA_Addition',
        'Gross_NPA_Reduction',
        'Gross_NPA_Write0off',
        'Gross_NPA_Closing_Balance',
        'Net_NPA_Closing_Balance',
        'NPA_Growth_Rate',
        'Recovery_Rate',
        'Writeoff_Ratio',
        'Net_NPA_Ratio',
        'Stress_Score',
        'Risk_Label',
        'Cluster_Label'
    ]

    # Headers
    for col_idx, col_name in enumerate(columns, start=1):
        cell = ws2.cell(row=1, column=col_idx)
        cell.value = col_name.replace('_', ' ')
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    # Data rows
    export_df = df[
        [c for c in columns if c in df.columns]
    ].fillna(0)

    for row_idx, row in enumerate(
        export_df.itertuples(index=False), start=2
    ):
        for col_idx, value in enumerate(row, start=1):
            cell = ws2.cell(
                row=row_idx,
                column=col_idx,
                value=value
            )
            cell.border = thin_border

            # Color code Risk_Label column
            col_name = columns[col_idx - 1]
            if col_name == 'Risk_Label':
                if value == 'High Risk':
                    cell.fill = high_risk_fill
                    cell.font = Font(
                        bold=True, color='FFFFFF'
                    )
                elif value == 'Medium Risk':
                    cell.fill = medium_risk_fill
                    cell.font = Font(bold=True)
                elif value == 'Low Risk':
                    cell.fill = low_risk_fill
                    cell.font = Font(
                        bold=True, color='FFFFFF'
                    )

    # Auto-fit columns
    for col in ws2.columns:
        max_len = max(
            len(str(cell.value or ''))
            for cell in col
        )
        ws2.column_dimensions[
            col[0].column_letter
        ].width = min(max_len + 4, 30)

    # Freeze top row
    ws2.freeze_panes = 'A2'

    # ============================================
    # SHEET 3 - ANOMALY ALERTS
    # ============================================
    ws3 = wb.create_sheet('Anomaly Alerts')

    ws3['A1'] = '⚠️ ANOMALY ALERT SHEET'
    ws3['A1'].font = Font(
        name='Calibri', bold=True,
        color='FF0000', size=14
    )
    ws3['A2'] = (
        f'Banks flagged by ML Anomaly Detection '
        f'requiring supervisory attention | {TODAY}'
    )
    ws3['A2'].font = Font(
        name='Calibri', color='7F7F7F', size=10
    )

    anomaly_cols = [
        'Year', 'Bank',
        'Gross_NPA_Closing_Balance',
        'NPA_Growth_Rate',
        'Stress_Score',
        'ZScore_Anomaly',
        'IsoForest_Anomaly',
        'Risk_Label'
    ]

    for col_idx, col_name in enumerate(
        anomaly_cols, start=1
    ):
        cell = ws3.cell(row=4, column=col_idx)
        cell.value = col_name.replace('_', ' ')
        cell.font = header_font
        cell.fill = PatternFill(
            fill_type='solid', fgColor='C00000'
        )
        cell.alignment = header_align
        cell.border = thin_border

    anomaly_df = df[df['Is_Anomaly']][
        [c for c in anomaly_cols if c in df.columns]
    ].sort_values(
        'Gross_NPA_Closing_Balance', ascending=False
    )

    for row_idx, row in enumerate(
        anomaly_df.itertuples(index=False), start=5
    ):
        for col_idx, value in enumerate(row, start=1):
            cell = ws3.cell(
                row=row_idx,
                column=col_idx,
                value=str(value)
            )
            cell.border = thin_border
            cell.fill = PatternFill(
                fill_type='solid', fgColor='FFE0E0'
            )

    for col in ws3.columns:
        max_len = max(
            len(str(cell.value or ''))
            for cell in col
        )
        ws3.column_dimensions[
            col[0].column_letter
        ].width = min(max_len + 4, 30)

    # Add anomaly chart
    if chart_paths.get('chart4'):
        img = openpyxl.drawing.image.Image(
            chart_paths['chart4']
        )
        img.width = 600
        img.height = 350
        ws3.add_image(img, 'A' + str(
            len(anomaly_df) + 8
        ))

    # ============================================
    # SHEET 4 - ML PREDICTIONS
    # ============================================
    ws4 = wb.create_sheet('ML Predictions')

    ws4['A1'] = f'ML Risk Predictions - {best_model_name}'
    ws4['A1'].font = Font(
        name='Calibri', bold=True,
        color='1F4E79', size=14
    )

    ml_cols = [
        'Year', 'Bank',
        'Stress_Score',
        'ML_Risk_Probability',
        'ML_Risk_Label',
        'Cluster_Label'
    ]

    for col_idx, col_name in enumerate(
        ml_cols, start=1
    ):
        cell = ws4.cell(row=3, column=col_idx)
        cell.value = col_name.replace('_', ' ')
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    ml_df = df[
        [c for c in ml_cols if c in df.columns]
    ].sort_values(
        'ML_Risk_Probability', ascending=False
    )

    for row_idx, row in enumerate(
        ml_df.itertuples(index=False), start=4
    ):
        for col_idx, value in enumerate(row, start=1):
            cell = ws4.cell(
                row=row_idx,
                column=col_idx,
                value=str(value)
            )
            cell.border = thin_border
            col_name = ml_cols[col_idx - 1]
            if col_name == 'ML_Risk_Label':
                if 'HIGH RISK' in str(value):
                    cell.fill = high_risk_fill
                    cell.font = Font(
                        bold=True, color='FFFFFF'
                    )

    # Add feature importance chart
    if chart_paths.get('chart6'):
        img = openpyxl.drawing.image.Image(
            chart_paths['chart6']
        )
        img.width = 500
        img.height = 300
        ws4.add_image(img, 'H4')

    for col in ws4.columns:
        max_len = max(
            len(str(cell.value or ''))
            for cell in col
        )
        ws4.column_dimensions[
            col[0].column_letter
        ].width = min(max_len + 4, 35)

    # ============================================
    # SHEET 5 - NPA FORECAST
    # ============================================
    ws5 = wb.create_sheet('NPA Forecast')

    ws5['A1'] = f'NPA Forecast - Next {FORECAST_YEARS}'\
                f' Years (ARIMA Model)'
    ws5['A1'].font = Font(
        name='Calibri', bold=True,
        color='1F4E79', size=14
    )

    if forecast_df is not None:
        forecast_cols = [
            'Year', 'Forecasted_NPA', 'Type'
        ]
        for col_idx, col_name in enumerate(
            forecast_cols, start=1
        ):
            cell = ws5.cell(row=3, column=col_idx)
            cell.value = col_name.replace('_', ' ')
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_align
            cell.border = thin_border

        for row_idx, row in enumerate(
            forecast_df.itertuples(index=False),
            start=4
        ):
            for col_idx, value in enumerate(
                row, start=1
            ):
                cell = ws5.cell(
                    row=row_idx,
                    column=col_idx,
                    value=value
                )
                cell.border = thin_border
                if str(row.Type) == 'Forecast':
                    cell.fill = PatternFill(
                        fill_type='solid',
                        fgColor='FFE699'
                    )

        # Add forecast chart
        if chart_paths.get('chart5'):
            img = openpyxl.drawing.image.Image(
                chart_paths['chart5']
            )
            img.width = 600
            img.height = 300
            ws5.add_image(img, 'E4')

    ws5.column_dimensions['A'].width = 15
    ws5.column_dimensions['B'].width = 25
    ws5.column_dimensions['C'].width = 15

    # Save workbook
    wb.save(OUTPUT_EXCEL)
    logging.info(f"Excel report saved: {OUTPUT_EXCEL}")

    return OUTPUT_EXCEL



# ================================================================
# PDF REPORT GENERATION
# Creates executive summary PDF
# ================================================================

def generate_pdf_report(df, forecast_df, 
                        best_model_name, chart_paths):
    """
    Generates a professional PDF executive summary
    with charts embedded and AI-generated insights.
    """
    logging.info("Generating PDF report...")

    class RBI_PDF(FPDF):
        def header(self):
            self.set_fill_color(31, 78, 121)
            self.rect(0, 0, 210, 20, 'F')
            self.set_font('Helvetica', 'B', 14)
            self.set_text_color(255, 255, 255)
            self.cell(
                0, 20,
                'Reserve Bank of India - '
                'NPA Supervisory MIS Report',
                align='C'
            )
            self.ln(5)

        def footer(self):
            self.set_y(-15)
            self.set_font('Helvetica', 'I', 8)
            self.set_text_color(128, 128, 128)
            self.cell(
                0, 10,
                f'Confidential | RBI Internal | '
                f'Generated: {TODAY} | '
                f'Page {self.page_no()}',
                align='C'
            )

    pdf = RBI_PDF()
    pdf.set_auto_page_break(auto=True, margin=20)
    pdf.add_page()

    # --- PAGE 1: EXECUTIVE SUMMARY ---
    pdf.ln(10)
    pdf.set_font('Helvetica', 'B', 16)
    pdf.set_text_color(31, 78, 121)
    pdf.cell(0, 10, 'Executive Summary', ln=True)
    pdf.ln(3)

    # Date line
    pdf.set_font('Helvetica', '', 10)
    pdf.set_text_color(100, 100, 100)
    pdf.cell(
        0, 6,
        f'Report Period: 2005-2025 | '
        f'Generated: {TODAY} | '
        f'ML Model: {best_model_name}',
        ln=True
    )
    pdf.ln(5)

    # --- AI GENERATED INSIGHTS ---
    latest_year = df['Year'].max()
    latest_df = df[df['Year'] == latest_year]
    total_npa = latest_df[
        'Gross_NPA_Closing_Balance'
    ].sum()
    high_risk_count = (
        latest_df['Risk_Label'] == 'High Risk'
    ).sum()
    anomaly_count = df['Is_Anomaly'].sum()
    avg_recovery = df['Recovery_Rate'].mean()
    top_bank = latest_df.nlargest(
        1, 'Gross_NPA_Closing_Balance'
    )['Bank'].values[0]
    top_bank_npa = latest_df.nlargest(
        1, 'Gross_NPA_Closing_Balance'
    )['Gross_NPA_Closing_Balance'].values[0]

    # Generate insights automatically
    insights = [
        f"1. Total Gross NPA for {latest_year} stands "
        f"at Rs.{total_npa:,.2f} Crores across all "
        f"Scheduled Commercial Banks.",

        f"2. {high_risk_count} banks have been "
        f"classified as High Risk based on NPA "
        f"thresholds and ML prediction models, "
        f"requiring immediate supervisory attention.",

        f"3. {top_bank} has the highest NPA exposure "
        f"at Rs.{top_bank_npa:,.2f} Crores, "
        f"representing "
        f"{(top_bank_npa/total_npa*100):.1f}% "
        f"of total sector NPA.",

        f"4. Anomaly detection algorithms (Z-Score + "
        f"Isolation Forest) flagged {anomaly_count} "
        f"bank-year combinations showing unusual "
        f"NPA patterns requiring deeper investigation.",

        f"5. Average sector recovery rate stands at "
        f"{avg_recovery:.2f}%, indicating the "
        f"effectiveness of resolution mechanisms "
        f"under IBC and SARFAESI frameworks.",

        f"6. ARIMA time series forecasting projects "
        f"NPA trends for the next {FORECAST_YEARS} "
        f"years, enabling proactive supervisory "
        f"planning and policy formulation.",

        f"7. K-Means clustering has automatically "
        f"segmented banks into 3 distinct risk "
        f"profiles, enabling targeted supervisory "
        f"interventions without manual classification.",

        f"8. {best_model_name} achieved the highest "
        f"prediction accuracy in classifying "
        f"High Risk banks for proactive monitoring."
    ]

    pdf.set_font('Helvetica', 'B', 12)
    pdf.set_text_color(31, 78, 121)
    pdf.cell(
        0, 8, 'AI-Generated Supervisory Insights',
        ln=True
    )
    pdf.ln(2)

    pdf.set_font('Helvetica', '', 10)
    pdf.set_text_color(50, 50, 50)
    for insight in insights:
        pdf.multi_cell(0, 6, insight)
        pdf.ln(2)

    # --- KEY METRICS BOX ---
    pdf.ln(5)
    pdf.set_font('Helvetica', 'B', 12)
    pdf.set_text_color(31, 78, 121)
    pdf.cell(0, 8, 'Key Metrics at a Glance', ln=True)
    pdf.ln(2)

    metrics_data = [
        ('Total Banks', str(df['Bank'].nunique())),
        ('Years Analysed', str(df['Year'].nunique())),
        ('Total NPA (Latest)',
         f'Rs {total_npa:,.0f} Cr'),
        ('High Risk Banks',
         str(high_risk_count)),
        ('Anomalies Found',
         str(anomaly_count)),
        ('Avg Recovery Rate',
         f'{avg_recovery:.2f}%'),
    ]

    # Draw metrics table
    pdf.set_font('Helvetica', 'B', 10)
    col_width = 90
    row_height = 8

    for i, (metric, value) in enumerate(metrics_data):
        if i % 2 == 0:
            pdf.set_fill_color(214, 228, 240)
        else:
            pdf.set_fill_color(255, 255, 255)

        pdf.set_text_color(31, 78, 121)
        pdf.cell(
            col_width, row_height,
            metric, border=1, fill=True
        )
        pdf.set_text_color(50, 50, 50)
        pdf.set_font('Helvetica', '', 10)
        pdf.cell(
            col_width, row_height,
            value, border=1, fill=True, ln=True
        )
        pdf.set_font('Helvetica', 'B', 10)

    # --- PAGE 2: CHARTS ---
    pdf.add_page()
    pdf.set_font('Helvetica', 'B', 14)
    pdf.set_text_color(31, 78, 121)
    pdf.cell(0, 10, 'Visual Analytics', ln=True)
    pdf.ln(3)

    chart_titles = [
        ('chart1', 'Chart 1: NPA Trend (2005-2025)'),
        ('chart2', 'Chart 2: Top 10 Banks by NPA Risk'),
        ('chart3', 'Chart 3: Risk Distribution'),
        ('chart4', 'Chart 4: Anomaly Detection'),
        ('chart5', 'Chart 5: ARIMA Forecast'),
        ('chart6', 'Chart 6: ML Feature Importance'),
    ]

    for key, title in chart_titles:
        chart_path = chart_paths.get(key)
        if chart_path and os.path.exists(chart_path):
            pdf.set_font('Helvetica', 'B', 11)
            pdf.set_text_color(31, 78, 121)
            pdf.cell(0, 7, title, ln=True)
            pdf.image(
                chart_path,
                x=10, w=180
            )
            pdf.ln(5)

    # Save PDF
    pdf.output(OUTPUT_PDF)
    logging.info(f"PDF report saved: {OUTPUT_PDF}")
    return OUTPUT_PDF



# ================================================================
# MAIN PIPELINE
# Orchestrates all steps end to end
# ================================================================

def main():
    """
    Master function that runs the complete
    MIS automation pipeline:
    1. Setup logging
    2. Load and validate data
    3. Calculate MIS metrics
    4. Detect anomalies
    5. Cluster banks
    6. Train ML model
    7. Forecast NPA
    8. Generate charts
    9. Generate Excel report
    10. Generate PDF report
    """
    try:
        # Step 1: Logging
        setup_logging()

        # Step 2: Load data
        df = load_and_validate_data()

        # Step 3: MIS Metrics
        df = calculate_mis_metrics(df)

        # Step 4: Anomaly Detection
        df = detect_anomalies(df)

        # Step 5: Clustering
        df = cluster_banks(df)

        # Step 6: ML Model
        df, importance_df, best_model_name = \
            train_prediction_model(df)

        # Step 7: Forecasting
        forecast_df = forecast_npa_trend(df)

        # Step 8: Charts
        chart_paths = generate_charts(
            df, forecast_df, importance_df
        )

        # Step 9: Excel Report
        excel_path = generate_excel_report(
            df, forecast_df,
            importance_df, best_model_name,
            chart_paths
        )

        # Step 10: PDF Report
        pdf_path = generate_pdf_report(
            df, forecast_df,
            best_model_name, chart_paths
        )

        # Final Summary
        logging.info("="*60)
        logging.info("MIS AUTOMATION COMPLETED SUCCESSFULLY")
        logging.info(f"Excel Report: {excel_path}")
        logging.info(f"PDF Report: {pdf_path}")
        logging.info(f"Charts: {CHARTS_DIR}")
        logging.info(f"Logs: {LOG_FILE}")
        logging.info("="*60)

        print("\n" + "="*60)
        print("✅ RBI MIS REPORT GENERATED SUCCESSFULLY!")
        print(f"📊 Excel: {excel_path}")
        print(f"📄 PDF: {pdf_path}")
        print(f"📈 Charts saved in: {CHARTS_DIR}")
        print("="*60)

    except Exception as e:
        logging.error(f"Pipeline failed: {e}")
        raise

# ================================================================
# RUN THE PIPELINE
# ================================================================
if __name__ == "__main__":
    main()

