import pandas as pd
from openpyxl import load_workbook
import sys
import os

REQUIRED_COLS = ['Name', 'Rank', 'Certificate_Type', 'Expiry_Date', 'Status', 'Missing_Documents']

def normalize_col(col):
    return str(col).strip().lower().replace(' ', '_').replace('-', '_')

def standardize_columns(df):
    col_map = {c: normalize_col(c) for c in df.columns}
    df = df.rename(columns=col_map)

    alias_map = {
        'name': 'Name',
        'crew_name': 'Name',
        'seafarer_name': 'Name',

        'rank': 'Rank',
        'position': 'Rank',

        'certificate_type': 'Certificate_Type',
        'certificate': 'Certificate_Type',
        'cert_type': 'Certificate_Type',

        'expiry_date': 'Expiry_Date',
        'expiration_date': 'Expiry_Date',
        'expiry': 'Expiry_Date',
        'exp_date': 'Expiry_Date',

        'status': 'Status',
        'crew_status': 'Status',

        'missing_documents': 'Missing_Documents',
        'missing_document': 'Missing_Documents',
        'missing_docs': 'Missing_Documents'
    }

    rename_back = {}
    for c in df.columns:
        if c in alias_map:
            rename_back[c] = alias_map[c]
    df = df.rename(columns=rename_back)

    for col in REQUIRED_COLS:
        if col not in df.columns:
            df[col] = ''

    ordered = REQUIRED_COLS + [c for c in df.columns if c not in REQUIRED_COLS]
    return df[ordered]

if len(sys.argv) != 3:
    print("Usage: python fill_submission.py <data.csv or xlsx> <template.xlsx>")
    sys.exit(1)

data_path = sys.argv[1]
template_path = sys.argv[2]
output_path = os.path.join(os.path.dirname(template_path), 'Filled_Submission_Template.xlsx')

# Load data
if data_path.endswith('.csv'):
    df = pd.read_csv(data_path)
else:
    df = pd.read_excel(data_path)

df = standardize_columns(df)

# Load template
wb = load_workbook(template_path)
ws = wb.active

# Clear data rows (from row 6, col A-F) - safe for merged
for row in range(6, ws.max_row + 1):
    for col_num in range(1, 7):  # A-F
        try:
            cell = ws.cell(row=row, column=col_num)
            cell.value = None
        except:
            pass  # Skip merged/read-only

# Fill data starting row 6 (safe for merged cells)
for idx, row_data in df.iterrows():
    row_num = 6 + idx
    values = [
        row_data.get('Name', ''),
        row_data.get('Rank', ''),
        row_data.get('Certificate_Type', ''),
        row_data.get('Expiry_Date', ''),
        row_data.get('Status', ''),
        row_data.get('Missing_Documents', '')
    ]
    for col_num, value in enumerate(values, start=1):  # A-F
        try:
            ws.cell(row=row_num, column=col_num).value = value
        except:
            pass  # Skip merged/read-only cells

wb.save(output_path)
print(f"Filled template saved to {output_path}")
