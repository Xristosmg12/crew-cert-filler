import pandas as pd
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import PatternFill
import sys
import os

REQUIRED_COLUMNS = ['Name', 'Rank', 'Certificate_Type', 'Expiry_Date', 'Status', 'Missing_Documents']

def normalize_col(col):
    return str(col).strip().lower().replace(' ', '_').replace('-', '_')

def standardize_columns(df):
    # Normalize all incoming column names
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

    # Ensure required columns exist
    for col in REQUIRED_COLUMNS:
        if col not in df.columns:
            df[col] = ''

    # Keep expected core ordering first
    ordered = REQUIRED_COLUMNS + [c for c in df.columns if c not in REQUIRED_COLUMNS]
    return df[ordered]

def calculate_urgency(expiry_str):
    if pd.isna(expiry_str) or expiry_str == '':
        return 'NO DATA', 0
    try:
        expiry = pd.to_datetime(expiry_str)
        today = datetime.now().date()
        days_left = (expiry.date() - today).days
        if days_left < 0:
            return 'EXPIRED', days_left
        elif days_left <= 30:
            return 'CRITICAL', days_left
        elif days_left <= 60:
            return 'HIGH', days_left
        elif days_left <= 90:
            return 'MEDIUM', days_left
        else:
            return 'LOW', days_left
    except:
        return 'NO DATA', 0

def get_responsible(rank):
    rank = str(rank or '')
    captain_chiefs = ['Captain', 'Chief Officer', 'Chief Engineer', '2nd Engineer']
    if any(c.lower() in rank.lower() for c in captain_chiefs):
        return 'Office Manager'
    return 'Crewing Officer'

def get_action_text(urgency):
    if urgency == 'EXPIRED':
        return 'URGENT: Contact immediately'
    elif urgency == 'CRITICAL':
        return 'Send renewal reminder'
    elif urgency == 'HIGH':
        return 'Schedule renewal'
    return ''

def get_due_date(urgency, today):
    if urgency == 'EXPIRED':
        return today + timedelta(days=7)
    elif urgency == 'CRITICAL':
        return today + timedelta(days=14)
    elif urgency == 'HIGH':
        return today + timedelta(days=30)
    return None

def create_urgency_report(df, output_path):
    df = standardize_columns(df)
    df['Expiry_Date'] = pd.to_datetime(df['Expiry_Date'], errors='coerce')
    df[['Urgency_Level', 'Days_Until_Expiry']] = df['Expiry_Date'].apply(lambda x: pd.Series(calculate_urgency(x)))
    urgency_df = df[['Name', 'Rank', 'Certificate_Type', 'Expiry_Date', 'Status', 'Urgency_Level', 'Days_Until_Expiry']].copy()
    urgency_df.to_excel(output_path, index=False)

    wb = Workbook()
    ws = wb.active
    ws.append(['Name', 'Rank', 'Certificate_Type', 'Expiry_Date', 'Status', 'Urgency_Level', 'Days_Until_Expiry'])
    for row in urgency_df.itertuples(index=False):
        ws.append(row)

    # Color coding
    red_fill = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')
    orange_fill = PatternFill(start_color='FFA500', end_color='FFA500', fill_type='solid')
    yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    green_fill = PatternFill(start_color='00FF00', end_color='00FF00', fill_type='solid')
    gray_fill = PatternFill(start_color='808080', end_color='808080', fill_type='solid')

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=6, max_col=6):  # Urgency column F
        for cell in row:
            if cell.value == 'EXPIRED':
                cell.fill = red_fill
            elif cell.value == 'CRITICAL':
                cell.fill = orange_fill
            elif cell.value == 'HIGH':
                cell.fill = yellow_fill
            elif cell.value == 'MEDIUM':
                cell.fill = yellow_fill  # Note: yellow for medium too? Adjust if needed
            elif cell.value == 'LOW':
                cell.fill = green_fill
            elif cell.value == 'NO DATA':
                cell.fill = gray_fill

    wb.save(output_path)

def create_action_report(df, output_path):
    df = standardize_columns(df)
    today = datetime.now()
    action_rows = []
    for _, row in df.iterrows():
        urgency, days = calculate_urgency(row['Expiry_Date'])
        if urgency in ['EXPIRED', 'CRITICAL', 'HIGH']:
            due = get_due_date(urgency, today)
            action_rows.append({
                'Crew_Name': row['Name'],
                'Rank': row['Rank'],
                'Task': f"Renew {row['Certificate_Type']}",
                'Responsible': get_responsible(row['Rank']),
                'Due_Date': due.strftime('%Y-%m-%d'),
                'Priority': urgency,
                'Status': '',
                'Action': get_action_text(urgency)
            })
    action_df = pd.DataFrame(action_rows)
    action_df.to_excel(output_path, index=False)

def create_missing_docs_report(df, output_path):
    df = standardize_columns(df)
    today = datetime.now()
    follow_up = today + timedelta(days=7)
    missing_rows = []
    trk_id = 1
    for _, row in df.iterrows():
        missing_val = str(row.get('Missing_Documents', '') or '').strip()
        if missing_val:
            docs = [d.strip() for d in missing_val.split(',') if d.strip()]
            for doc in docs:
                missing_rows.append({
                    'Tracking_ID': f"TRK-{trk_id:03d}",
                    'Crew_Name': row['Name'],
                    'Rank': row['Rank'],
                    'Missing_Document': doc,
                    'Date_Reported': today.strftime('%Y-%m-%d'),
                    'Follow_Up_Date': follow_up.strftime('%Y-%m-%d'),
                    'Status': 'PENDING'
                })
                trk_id += 1
    if missing_rows:
        missing_df = pd.DataFrame(missing_rows)
        missing_df.to_excel(output_path, index=False)
    else:
        pd.DataFrame().to_excel(output_path, index=False)  # Empty file

if __name__ == '__main__':
    if len(sys.argv) != 2:
        print("Usage: python process_crew.py <input_excel.xlsx>")
        sys.exit(1)
    input_path = sys.argv[1]
    dir_path = os.path.dirname(os.path.abspath(input_path)) or '.'
    
    try:
        if input_path.lower().endswith('.xlsx') or input_path.lower().endswith('.xls'):
            df = pd.read_excel(input_path)
        else:
            df = pd.read_csv(input_path)
    except FileNotFoundError:
        print(f"Error: File {input_path} not found.")
        sys.exit(1)
    except pd.errors.EmptyDataError:
        df = pd.DataFrame()
    except Exception as e:
        print(f"Error reading file: {e}")
        sys.exit(1)
    
    if df.empty:
        print("Input empty - creating empty reports.")
    
    urgency_path = os.path.join(dir_path, 'URGENCY_LEVELS.xlsx')
    action_path = os.path.join(dir_path, 'ACTION_LIST.xlsx')
    missing_path = os.path.join(dir_path, 'MISSING_DOCS.xlsx')
    
    create_urgency_report(df, urgency_path)
    create_action_report(df, action_path)
    create_missing_docs_report(df, missing_path)
    
    print(f"Reports generated:")
    print(f"- {urgency_path}")
    print(f"- {action_path}")
    print(f"- {missing_path}")
