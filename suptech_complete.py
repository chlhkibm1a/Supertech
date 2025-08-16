# ==============================================
# SupTech HKMA Complete Analytics Program
# Integrated: Data Fetching, Processing, Excel Export, 
# Streamlit Dashboard, and Quarto Report Generation
# ==============================================

import os
import requests
import pandas as pd
import numpy as np
from datetime import datetime
from sklearn.ensemble import IsolationForest
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, Alignment, PatternFill
import plotly.express as px
import io

print("🚀 Starting SupTech HKMA Analytics Pipeline...")

# --- 1. Data Fetching and Processing ---
HKMA = "https://api.hkma.gov.hk/public"
ENDPOINTS = {
    "banking": f"{HKMA}/market-data-and-statistics/monthly-statistical-bulletin/financial/banking-statistics",
    "market_ops": f"{HKMA}/market-data-and-statistics/monthly-statistical-bulletin/monetary-operation/market-operation-daily"
}

def fetch(key):
    print(f"📡 Fetching {key} data from HKMA API...")
    response = requests.get(ENDPOINTS[key], timeout=15)
    response.raise_for_status()
    return pd.json_normalize(response.json()['result']['records'])

# Load data
df_banking = fetch("banking")
df_market = fetch("market_ops")

print(f"✅ Banking data: {len(df_banking)} records")
print(f"✅ Market data: {len(df_market)} records")

# --- 2. Compute Key Financial Ratios ---
df_banking['ldr'] = pd.to_numeric(df_banking['loans_total'], errors='coerce') / pd.to_numeric(df_banking['cust_deposits_total'], errors='coerce') * 100
df_banking['clr'] = pd.to_numeric(df_banking['classif_loans'], errors='coerce') / pd.to_numeric(df_banking['loans_total'], errors='coerce') * 100
df_banking['clr_ratio'] = pd.to_numeric(df_banking['classif_loans'], errors='coerce') / pd.to_numeric(df_banking['loans_total'], errors='coerce')

# Market data preprocessing
df_market['bal'] = pd.to_numeric(df_market['closing_balance'], errors='coerce')
df_market['act'] = pd.to_numeric(df_market['market_activities'], errors='coerce')

# --- 3. Create Use Case DataFrames ---
# UC1: Banking Stability Ratios
uc_stability = df_banking[['end_of_month','ldr','clr']].dropna().copy()
uc_stability['date'] = pd.to_datetime(uc_stability['end_of_month'], errors='coerce')

# UC2: Market Liquidity Surveillance  
uc_liquidity = df_market[['end_of_day','bal','act']].dropna().copy()
uc_liquidity['date'] = pd.to_datetime(uc_liquidity['end_of_day'], errors='coerce')

# UC3: Credit vs Deposit Growth
growth = df_banking.copy()
growth['loan_g'] = growth['loans_total'].astype(float).pct_change() * 100
growth['dep_g'] = growth['cust_deposits_total'].astype(float).pct_change() * 100
uc_growth = growth[['end_of_month','loan_g','dep_g']].dropna().copy()
uc_growth['date'] = pd.to_datetime(uc_growth['end_of_month'], errors='coerce')

# UC4: Classified Loan Ratio Spike Detection
uc_spike = df_banking[['end_of_month','clr_ratio']].dropna().copy()
uc_spike['date'] = pd.to_datetime(uc_spike['end_of_month'], errors='coerce')

# UC5: Daily Balance % Change Anomalies
df_market_sorted = df_market.sort_values('end_of_day').copy()
df_market_sorted['bal_pct'] = df_market_sorted['bal'].pct_change() * 100
uc_bal_pct = df_market_sorted[['end_of_day','bal_pct']].dropna().copy()
uc_bal_pct['date'] = pd.to_datetime(uc_bal_pct['end_of_day'], errors='coerce')

# --- 4. Anomaly Detection ---
def detect_anomalies(df, features):
    df_copy = df.copy()
    df_copy['anomaly'] = 1
    if len(df_copy) >= 10:
        X = df_copy[features].replace([np.inf, -np.inf], np.nan).dropna()
        if len(X) > 0:
            model = IsolationForest(contamination=0.05, random_state=42)
            df_copy.loc[X.index, 'anomaly'] = model.fit_predict(X[features])
    return df_copy

print("🔍 Running anomaly detection...")
uc_stability = detect_anomalies(uc_stability, ['ldr','clr'])
uc_liquidity = detect_anomalies(uc_liquidity, ['bal','act'])
uc_growth = detect_anomalies(uc_growth, ['loan_g','dep_g'])
uc_spike = detect_anomalies(uc_spike, ['clr_ratio'])
uc_bal_pct = detect_anomalies(uc_bal_pct, ['bal_pct'])

# --- 5. Export to Excel ---
print("📊 Creating Excel report...")
wb = Workbook()
sheets = [
    ('Stability', uc_stability),
    ('Liquidity', uc_liquidity),
    ('Growth', uc_growth),
    ('Spike', uc_spike),
    ('BalancePct', uc_bal_pct)
]

for title, df_sheet in sheets:
    ws = wb.create_sheet(title=title)
    for r in dataframe_to_rows(df_sheet, index=False, header=True):
        ws.append(r)
    
    # Style header row
    for cell in ws[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color='4F81BD', fill_type='solid')
        cell.alignment = Alignment(horizontal='center')
    
    # Auto-adjust column width
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        ws.column_dimensions[column_letter].width = min(max_length + 2, 20)

# Remove default sheet
if 'Sheet' in wb.sheetnames:
    wb.remove(wb['Sheet'])

excel_path = 'SupTech_Integrated_Report.xlsx'
wb.save(excel_path)
print(f"✅ Excel report saved: {excel_path}")

# --- 6. Generate Streamlit App Code ---
streamlit_code = '''# streamlit_app.py
import streamlit as st
import pandas as pd
import plotly.express as px
import numpy as np

st.set_page_config(page_title="SupTech HKMA Dashboard", layout="wide")
st.title("🏦 SupTech HKMA Monitoring Dashboard")

@st.cache_data
def load_data():
    try:
        return pd.read_excel("SupTech_Integrated_Report.xlsx", sheet_name=None)
    except:
        st.error("Excel file not found. Please run the main analytics script first.")
        return {}

dfs = load_data()

if dfs:
    tabs = st.tabs(["Stability Ratios", "Liquidity", "Growth", "CLR Spike", "Balance Anomalies"])
    
    with tabs[0]:
        st.header("🏦 Banking Stability Ratios")
        st.write("Monitoring Loan-to-Deposit and Classified Loan percentage trends.")
        df_stability = dfs["Stability"]
        fig1 = px.line(df_stability, x='date', y=['ldr', 'clr'], 
                      title='LDR & CLR Over Time', markers=True)
        anoms = df_stability[df_stability['anomaly'] < 0]
        for y in ['ldr', 'clr']:
            if len(anoms) > 0:
                fig1.add_scatter(x=anoms['date'], y=anoms[y], mode='markers',
                               marker=dict(symbol='x', color='red', size=10),
                               name=f'{y} anomalies')
        st.plotly_chart(fig1, use_container_width=True)
        st.dataframe(df_stability.tail(10))

    with tabs[1]:
        st.header("💰 Market Liquidity Surveillance")
        st.write("Tracking daily aggregate balance and market operations.")
        df_liquidity = dfs["Liquidity"]
        fig2 = px.line(df_liquidity, x='date', y=['bal', 'act'], 
                      title='Balance & Market Activities', markers=True)
        anoms2 = df_liquidity[df_liquidity['anomaly'] < 0]
        for y in ['bal', 'act']:
            if len(anoms2) > 0:
                fig2.add_scatter(x=anoms2['date'], y=anoms2[y], mode='markers',
                               marker=dict(symbol='diamond', color='orange', size=10),
                               name=f'{y} anomalies')
        st.plotly_chart(fig2, use_container_width=True)
        st.dataframe(df_liquidity.tail(10))

    with tabs[2]:
        st.header("📈 Credit vs Deposit Growth")
        st.write("Analyzing monthly growth rates for funding stress detection.")
        df_growth = dfs["Growth"]
        fig3 = px.line(df_growth, x='date', y=['loan_g', 'dep_g'], 
                      title='Loan & Deposit Growth (%)', markers=True)
        anoms3 = df_growth[df_growth['anomaly'] < 0]
        for y in ['loan_g', 'dep_g']:
            if len(anoms3) > 0:
                fig3.add_scatter(x=anoms3['date'], y=anoms3[y], mode='markers',
                               marker=dict(symbol='circle', color='firebrick', size=10),
                               name=f'{y} anomalies')
        st.plotly_chart(fig3, use_container_width=True)
        st.dataframe(df_growth.tail(10))

    with tabs[3]:
        st.header("⚠️ CLR Ratio Spike Detection")
        st.write("Detecting sudden spikes in classified (non-performing) loans.")
        df_spike = dfs["Spike"]
        fig4 = px.line(df_spike, x='date', y='clr_ratio', 
                      title='CLR Ratio', markers=True)
        anoms4 = df_spike[df_spike['anomaly'] < 0]
        if len(anoms4) > 0:
            fig4.add_scatter(x=anoms4['date'], y=anoms4['clr_ratio'], mode='markers',
                           marker=dict(symbol='star', color='purple', size=12),
                           name='CLR anomalies')
        st.plotly_chart(fig4, use_container_width=True)
        st.dataframe(df_spike.tail(10))

    with tabs[4]:
        st.header("🔄 Daily Balance % Change Anomalies")
        st.write("Monitoring daily percentage changes for unusual market interventions.")
        df_bal = dfs["BalancePct"]
        fig5 = px.line(df_bal, x='date', y='bal_pct', 
                      title='Balance % Change', markers=True)
        anoms5 = df_bal[df_bal['anomaly'] < 0]
        if len(anoms5) > 0:
            fig5.add_scatter(x=anoms5['date'], y=anoms5['bal_pct'], mode='markers',
                           marker=dict(symbol='triangle-down', color='magenta', size=10),
                           name='Balance % anomalies')
        st.plotly_chart(fig5, use_container_width=True)
        st.dataframe(df_bal.tail(10))

    # Download section
    st.sidebar.header("📥 Downloads")
    with open('SupTech_Integrated_Report.xlsx', 'rb') as f:
        st.sidebar.download_button(
            label="Download Excel Report",
            data=f.read(),
            file_name='SupTech_Report.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
'''

# --- 7. Generate Quarto Report Template ---
quarto_report = f'''---
title: "SupTech Banking Analytics HKMA - Reproducible Report"
author: "Financial Analytics Team"
date: "{datetime.now().strftime('%Y-%m-%d')}"
format: 
  pdf:
    toc: true
    number-sections: true
---

# Executive Summary

This report presents comprehensive analytics on Hong Kong banking stability metrics, covering five key regulatory use cases for supervisory technology (SupTech) monitoring.

```{{python}}
import pandas as pd
import numpy as np
import requests
import matplotlib.pyplot as plt
from sklearn.ensemble import IsolationForest

# API endpoints
HKMA = "https://api.hkma.gov.hk/public"
ENDPOINTS = {{
    "banking": "{ENDPOINTS['banking']}",
    "market_ops": "{ENDPOINTS['market_ops']}"
}}

def fetch(key):
    response = requests.get(ENDPOINTS[key], timeout=15)
    response.raise_for_status()
    return pd.json_normalize(response.json()['result']['records'])

# Load and process data
df_banking = fetch("banking")
df_market = fetch("market_ops")

# Calculate key ratios
df_banking['ldr'] = pd.to_numeric(df_banking['loans_total'], errors='coerce') / pd.to_numeric(df_banking['cust_deposits_total'], errors='coerce') * 100
df_banking['clr'] = pd.to_numeric(df_banking['classif_loans'], errors='coerce') / pd.to_numeric(df_banking['loans_total'], errors='coerce') * 100
df_market['bal'] = pd.to_numeric(df_market['closing_balance'], errors='coerce')

print(f"Data loaded: {{len(df_banking)}} banking records, {{len(df_market)}} market records")
```

## Banking Stability Ratios

```{{python}}
uc_stability = df_banking[['end_of_month','ldr','clr']].dropna().copy()
uc_stability['date'] = pd.to_datetime(uc_stability['end_of_month'], errors='coerce')

# Anomaly detection
def detect_anomalies(df, features):
    df_copy = df.copy()
    df_copy['anomaly'] = 1
    if len(df_copy) >= 10:
        X = df_copy[features].replace([np.inf, -np.inf], np.nan).dropna()
        if len(X) > 0:
            model = IsolationForest(contamination=0.05, random_state=0)
            df_copy.loc[X.index, 'anomaly'] = model.fit_predict(X[features])
    return df_copy

uc_stability = detect_anomalies(uc_stability, ['ldr','clr'])

plt.figure(figsize=(10,6))
plt.plot(uc_stability['date'], uc_stability['ldr'], 'o-', label='Loan-to-Deposit Ratio', linewidth=2)
plt.plot(uc_stability['date'], uc_stability['clr'], 's-', label='Classified Loan Ratio', linewidth=2)

anoms = uc_stability[uc_stability['anomaly'] < 0]
if len(anoms) > 0:
    plt.scatter(anoms['date'], anoms['ldr'], color='red', s=60, label='LDR Anomalies', zorder=5)
    plt.scatter(anoms['date'], anoms['clr'], color='orange', s=60, label='CLR Anomalies', zorder=5)

plt.title("Banking Stability Ratios with Anomaly Detection", fontsize=14, fontweight='bold')
plt.xlabel("Date", fontsize=12)
plt.ylabel("Ratio (%)", fontsize=12)
plt.legend(fontsize=10)
plt.grid(True, alpha=0.3)
plt.xticks(rotation=45)
plt.tight_layout()
plt.show()

# Summary statistics
print("\\nLatest Values:")
if len(uc_stability) > 0:
    latest = uc_stability.iloc[-1]
    print(f"LDR: {{latest['ldr']:.2f}}%")
    print(f"CLR: {{latest['clr']:.2f}}%")
    print(f"Anomalies detected: {{len(anoms)}} out of {{len(uc_stability)}} observations")
```

## Market Liquidity Surveillance

```{{python}}
uc_liquidity = df_market[['end_of_day','bal','act']].dropna().copy()
uc_liquidity['date'] = pd.to_datetime(uc_liquidity['end_of_day'], errors='coerce')
uc_liquidity = detect_anomalies(uc_liquidity, ['bal','act'])

plt.figure(figsize=(10,6))
plt.plot(uc_liquidity['date'], uc_liquidity['bal'], 'o-', label='Closing Balance', linewidth=2)
plt.plot(uc_liquidity['date'], uc_liquidity['act'], 's-', label='Market Activities', linewidth=2)

anoms_liq = uc_liquidity[uc_liquidity['anomaly'] < 0]
if len(anoms_liq) > 0:
    plt.scatter(anoms_liq['date'], anoms_liq['bal'], color='red', s=60, label='Balance Anomalies')
    plt.scatter(anoms_liq['date'], anoms_liq['act'], color='orange', s=60, label='Activity Anomalies')

plt.title("Market Liquidity Surveillance", fontsize=14, fontweight='bold')
plt.xlabel("Date", fontsize=12)
plt.ylabel("Value", fontsize=12)
plt.legend(fontsize=10)
plt.grid(True, alpha=0.3)
plt.xticks(rotation=45)
plt.tight_layout()
plt.show()
```

## Conclusion

This automated SupTech monitoring system successfully identifies:

- Banking stability trends through LDR and CLR analysis
- Market liquidity patterns and anomalies
- Credit growth dynamics
- Asset quality deterioration signals
- Unusual market interventions

The system processes real-time HKMA data and provides both interactive dashboards and reproducible reports for regulatory oversight.
'''

# --- 8. Write Files ---
print("📝 Writing Streamlit app...")
with open('streamlit_app.py', 'w', encoding='utf-8') as f:
    f.write(streamlit_code)

print("📄 Writing Quarto report template...")
with open('report.qmd', 'w', encoding='utf-8') as f:
    f.write(quarto_report)

print("📋 Writing requirements.txt...")
requirements = '''streamlit
pandas
numpy
scikit-learn
plotly
openpyxl
requests
matplotlib
'''
with open('requirements.txt', 'w') as f:
    f.write(requirements)

print("📁 Writing deployment instructions...")
deployment_instructions = '''# SupTech HKMA Analytics - Deployment Guide

## Files Generated:
- suptech_complete.py (main analytics script)
- streamlit_app.py (dashboard app)
- report.qmd (Quarto report template) 
- requirements.txt (dependencies)
- SupTech_Integrated_Report.xlsx (Excel output)

## Local Setup:
1. Install dependencies: pip install -r requirements.txt
2. Run analytics: python suptech_complete.py
3. Start dashboard: streamlit run streamlit_app.py
4. Generate PDF report: quarto render report.qmd --to pdf

## Streamlit Cloud Deployment:
1. Push files to GitHub repository
2. Connect repository to streamlit.io/cloud
3. Select streamlit_app.py as main file
4. Deploy!

## Quarto Installation:
1. Visit: https://quarto.org/docs/get-started/
2. Install Quarto CLI
3. Run: quarto render report.qmd --to pdf (or --to html)
'''

with open('DEPLOYMENT.md', 'w') as f:
    f.write(deployment_instructions)

# --- 9. Summary Report ---
print("\n" + "="*60)
print("✅ SupTech HKMA Analytics Pipeline Complete!")
print("="*60)
print(f"📊 Excel Report: {excel_path}")
print(f"🌐 Streamlit App: streamlit_app.py")
print(f"📄 Quarto Report: report.qmd")
print(f"📋 Requirements: requirements.txt")
print(f"📁 Deployment Guide: DEPLOYMENT.md")
print("\n🚀 Next Steps:")
print("1. Run: streamlit run streamlit_app.py (for dashboard)")
print("2. Run: quarto render report.qmd --to pdf (for report)")
print("3. Deploy to Streamlit Cloud using provided files")
print("="*60)