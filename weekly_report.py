import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import os

# Load data
df = pd.read_excel('sales_data.xlsx')
df['Date'] = pd.to_datetime(df['Date'])
df['Week'] = df['Date'].dt.to_period('W').apply(lambda r: r.start_time)

# Weekly + cumulative summaries
weekly = df.groupby('Week').agg(
    Total_Sales=('Total_Sales', 'sum'),
    Quantity=('Quantity', 'sum'),
    Orders=('Order_ID', 'nunique'),
    Customers=('Customer', 'nunique'),
    Avg_Unit_Price=('Unit_Price', 'mean')
).reset_index()
weekly['Cumulative_Sales'] = weekly['Total_Sales'].cumsum()

# Anomaly detection
mean, std = weekly['Total_Sales'].mean(), weekly['Total_Sales'].std()
weekly['Anomaly'] = (abs(weekly['Total_Sales'] - mean) > 2 * std)

# Top3 products and new customer count per week
top3 = (
    df.groupby(['Week', 'Product'])['Total_Sales']
    .sum().reset_index()
    .sort_values(['Week', 'Total_Sales'], ascending=[True, False])
    .groupby('Week').head(3)
)
new_customers = df.groupby('Week')['Customer'].nunique().diff().fillna(
    df.groupby('Week')['Customer'].nunique()
)

# Highlights
top_week = weekly.loc[weekly['Total_Sales'].idxmax()]
growth = weekly['Total_Sales'].pct_change().max()
highlights = [
    f"Top Sales Week: {top_week['Week'].date()} (Rs. {top_week['Total_Sales']:.0f})",
    f"Highest Week-on-Week Growth: {growth * 100:.1f}%",
    f"Anomalies Detected: {weekly['Anomaly'].sum()}"
]

# Save all sheets to weekly_report.xlsm (preserving macros)
with pd.ExcelWriter(
    'weekly_report.xlsm',
    engine='openpyxl',
    mode='a',
    if_sheet_exists='replace',
    engine_kwargs={'keep_vba': True}
) as writer:
    weekly.to_excel(writer, sheet_name='Summary', index=False)
    top3.to_excel(writer, sheet_name='Top_Products', index=False)
    new_customers.to_frame('New_Customers').to_excel(writer, sheet_name='New_Customers', index=True)
    pd.DataFrame({'Highlights': highlights}).to_excel(writer, sheet_name='Highlights', index=False)

# Add conditional coloring for anomaly detection (openpyxl)
wb = load_workbook('weekly_report.xlsm', keep_vba=True)
ws = wb['Summary']
fill = PatternFill(start_color='FF6666', end_color='FF6666', fill_type='solid')
for row in range(2, ws.max_row + 1):
    if ws[f'G{row}'].value:  # 'Anomaly' is in column G
        for col in range(1, ws.max_column + 1):
            ws.cell(row=row, column=col).fill = fill
wb.save('weekly_report.xlsm')
