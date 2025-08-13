import pandas as pd
import re
from datetime import datetime
import calendar
import numpy as np
import os
from fuzzywuzzy import fuzz, process
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.lib.styles import getSampleStyleSheet

# Prompt user to input file paths
file_location = input("Enter path to SYM invoice Excel file: ").strip()
file_location_2 = input("Enter path to SCM invoice Excel file: ").strip()
output_directory = input("Enter directory to save output files: ").strip()

# Read the Excel file
df = pd.read_excel(file_location)

# Remove the "Description" column if it exists
if "Description" in df.columns:
    df.drop("Description", axis=1, inplace=True)

# Define a regex pattern to extract date period
pattern = r"(\d{2}\.(?:\d{2}|\w+)\.\d{4})\s*-\s*(\d{2}\.(?:\d{2}|\w+)\.\d{4})"

start_dates, end_dates, term_lengths = [], [], []

# Extract and calculate date fields
for cell_value in df.iloc[:, 0]:
    date_match = re.search(pattern, str(cell_value))
    if date_match:
        start_date_str = date_match.group(1)
        end_date_str = date_match.group(2)
        try:
            start_date = datetime.strptime(start_date_str, "%d.%B.%Y")
        except:
            start_date = datetime.strptime(start_date_str, "%d.%b.%Y")
        try:
            end_date = datetime.strptime(end_date_str, "%d.%B.%Y")
        except:
            end_date = datetime.strptime(end_date_str, "%d.%b.%Y")
        if start_date.day == 1 and end_date.day == calendar.monthrange(end_date.year, end_date.month)[1]:
            term_length = end_date.month - start_date.month + 1
        else:
            term_length = (end_date.year - start_date.year) * 12 + (end_date.month - start_date.month)
    else:
        start_date = end_date = term_length = None
    start_dates.append(start_date)
    end_dates.append(end_date)
    term_lengths.append(term_length)

# Add date columns
df["Start Date"] = start_dates
df["End Date"] = end_dates
df["Term Length"] = term_lengths
df.fillna(method="ffill", inplace=True)

# Remove unwanted rows
keywords = [
    "For Location", "Exchange Products", "EXCHANGE PRODUCTS Sub-total", "Billing Period", "INFRASTRUCTURE",
    "INFRASTRUCTURE Sub-total", "PRODUCTS & SERVICES", "PRODUCTS & SERVICES Sub-total", 
    "THIRD PARTY PRODUCTS Sub-total", "Product Category TOTAL", "TOTAL INVOICE AMOUNT"
]
df = df[~df.iloc[:, 0].str.contains("|".join(keywords), na=False, case=False)]
df = df[~df.iloc[:, 0].str.strip().str.match("^THIRD PARTY PRODUCTS$", case=False, na=False)]
df = df[df.iloc[:, 0].notna()]

# Load second Excel and rename date columns
df2 = pd.read_excel(file_location_2)
df2.rename(columns={"Start Date": "Start Date_y", "End Date": "End Date_y"}, inplace=True)

# Apply fuzzy match
def fuzzy_match(row):
    match = process.extractOne(row[0], df2.iloc[:, 0], scorer=fuzz.token_set_ratio)
    return match[0] if match and match[1] >= 80 else None

df['Fuzzy Match'] = df.apply(fuzzy_match, axis=1)
df = df[df['Fuzzy Match'].notna()]

# Merge DataFrames
merged_df = pd.merge(df, df2, left_on='Fuzzy Match', right_on=df2.columns[0], how='left')

# Add comparison metrics
merged_df['Quantity Change'] = merged_df['Quantity_y'] - merged_df['Quantity_x']
merged_df['Item Price Change'] = merged_df['Net Price_x'] - merged_df['Net Price_y']
merged_df['Invoice Amount Change'] = merged_df['Total Amount (USD)_x'] - merged_df['Total Amount (USD)_y']
merged_df = merged_df[merged_df['Net Price_x'] != 0]
merged_df['Currency Conversion'] = merged_df.apply(
    lambda row: "NO" if str(row['Pricing Currency_x']).strip() == str(row['Pricing Currency_y']).strip() else "YES", axis=1)

# Apply date filters for change calculation
merged_df['Quantity Change'] = 'fix scm dates'
merged_df['Item Price Change'] = 'fix scm dates'
merged_df['Invoice Amount Change'] = 'fix scm dates'

mask = merged_df['Start Date'] < merged_df['End Date_y']
merged_df.loc[mask, 'Quantity Change'] = merged_df.loc[mask, 'Quantity_y'] - merged_df.loc[mask, 'Quantity_x']
merged_df.loc[mask, 'Item Price Change'] = merged_df.loc[mask, 'Net Price_x'] - merged_df.loc[mask, 'Net Price_y']
merged_df.loc[mask, 'Invoice Amount Change'] = merged_df.loc[mask, 'Total Amount (USD)_x'] - merged_df.loc[mask, 'Total Amount (USD)_y']

# Save Excel
output_excel = os.path.join(output_directory, "Refinitiv_Reconciliation_Output.xlsx")
merged_df.to_excel(output_excel, index=False)
print(f"Excel output saved to {output_excel}")

# Prepare PDF
styles = getSampleStyleSheet()
table_data = [[
    'PRODUCTS & SERVICES DESCRIPTION_x', 'Quantity_x', 'Quantity_y', 'Quantity Change',
    'Pricing Currency_x', 'Pricing Currency_y', 'Net Price_x', 'Net Price_y',
    'Item Price Change', 'Total Amount (USD)_x', 'Total Amount (USD)_y',
    'Invoice Amount Change', 'Currency Conversion'
]]

# Format data
for _, row in merged_df.iterrows():
    table_data.append([
        Paragraph(str(row['PRODUCTS & SERVICES DESCRIPTION_x']), styles['Normal']),
        *[Paragraph(str(row[col])[:7], styles['Normal']) for col in [
            'Quantity_x', 'Quantity_y', 'Quantity Change',
            'Pricing Currency_x', 'Pricing Currency_y',
            'Net Price_x', 'Net Price_y', 'Item Price Change',
            'Total Amount (USD)_x', 'Total Amount (USD)_y',
            'Invoice Amount Change', 'Currency Conversion'
        ]]
    ])

# Build PDF
pdf_output_path = os.path.join(output_directory, "Refinitiv_Reconciliation_Report.pdf")
pdf = SimpleDocTemplate(pdf_output_path, pagesize=landscape(letter))
table = Table(table_data)
table.setStyle(TableStyle([
    ('GRID', (0,0), (-1,-1), 0.5, colors.black),
    ('FONTNAME', (0,0), (-1,-1), 'Helvetica'),
    ('FONTSIZE', (0,0), (-1,-1), 5),
    ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
    ('ALIGN', (0,0), (-1,-1), 'LEFT'),
]))

pdf.build([table])
print(f"PDF report saved to {pdf_output_path}")
