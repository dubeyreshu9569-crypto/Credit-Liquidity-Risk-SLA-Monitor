import pandas as pd
import numpy as np

np.random.seed(101)
n = 1000

# 1. Create Front-Office & Middle-Office Datasets (1,000 Counterparties)
ids = [f'CP_{2000 + i}' for i in range(n)]
desks = np.random.choice(['Credit_Desk', 'Liquidity_Desk', 'Rates_Desk', 'FX_Desk'], n)

front_office = pd.DataFrame({
    'Counterparty_ID': ids,
    'Desk': desks,
    'FO_Credit_Exposure_USD': np.round(np.random.uniform(100000, 1200000, n), 2),
    'Liquidity_Ratio_Pct': np.round(np.random.uniform(95, 160, n), 1),
    'Credit_Limit_USD': 1000000,
    'Submission_Delay_Mins': np.random.choice([-15, -5, 0, 5, 20, 45], n, p=[0.4, 0.3, 0.15, 0.08, 0.05, 0.02])
})

# Middle-Office copy (inject 25 reconciliation breaks & 10 missing records)
middle_office = front_office[['Counterparty_ID', 'FO_Credit_Exposure_USD']].copy()
middle_office.rename(columns={'FO_Credit_Exposure_USD': 'MO_Credit_Exposure_USD'}, inplace=True)

break_idx = np.random.choice(middle_office.index, 25, replace=False)
middle_office.loc[break_idx, 'MO_Credit_Exposure_USD'] += np.random.uniform(5000, 50000, 25)
middle_office = middle_office.drop(np.random.choice(middle_office.index, 10, replace=False))

# 2. Automated Front-to-Middle Office Reconciliation
recon = pd.merge(front_office, middle_office, on='Counterparty_ID', how='left')
recon['Exposure_Diff_USD'] = (recon['FO_Credit_Exposure_USD'] - recon['MO_Credit_Exposure_USD']).round(2)

# 3. Control & Threshold Breach Checks
recon['Recon_Status'] = np.where(recon['MO_Credit_Exposure_USD'].isna(), 'Missing in Middle-Office',
                        np.where(recon['Exposure_Diff_USD'].abs() > 1, 'Amount Mismatch', 'Matched'))

recon['Credit_Breach'] = np.where(recon['FO_Credit_Exposure_USD'] > recon['Credit_Limit_USD'], 'BREACH', 'OK')
recon['Liquidity_Breach'] = np.where(recon['Liquidity_Ratio_Pct'] < 105.0, 'BREACH (<105%)', 'OK')
recon['SLA_Status'] = np.where(recon['Submission_Delay_Mins'] > 0, 'SLA Breached (Late)', 'Within SLA')

# 4. Filter All Exceptions for Escalation
exceptions = recon[
    (recon['Recon_Status'] != 'Matched') |
    (recon['Credit_Breach'] == 'BREACH') |
    (recon['Liquidity_Breach'] != 'OK') |
    (recon['SLA_Status'] != 'Within SLA')
].copy()

# 5. Desk-Level KPI Summary
kpi_summary = recon.groupby('Desk').agg(
    Total_Accounts=('Counterparty_ID', 'count'),
    Recon_Breaks=('Recon_Status', lambda x: (x != 'Matched').sum()),
    Credit_Breaches=('Credit_Breach', lambda x: (x == 'BREACH').sum()),
    Liquidity_Breaches=('Liquidity_Breach', lambda x: (x != 'OK').sum()),
    SLA_Compliance_Pct=('SLA_Status', lambda x: round((x == 'Within SLA').mean() * 100, 1))
).reset_index()

# 6. Export Multi-Tab Excel Report
output_file = 'Credit_Liquidity_Risk_Monitor.xlsx'
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    kpi_summary.to_excel(writer, sheet_name='Desk_KPI_Summary', index=False)
    exceptions.to_excel(writer, sheet_name='Exceptions_&_SLA_Log', index=False)
    recon.to_excel(writer, sheet_name='Full_Reconciliation', index=False)

print(f"Done! '{output_file}' created with {len(exceptions)} total exceptions.")