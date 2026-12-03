"""
GoKwik Affiliate Orders Tracker — Monthly View
Reads a GoKwik monthly orders CSV and writes affiliate UTM summary to Google Sheets.

Usage:
  python fetch_gokwik_affiliates.py --csv /path/to/order-report.csv --month 2026-09
  python fetch_gokwik_affiliates.py --csv /path/to/order-report.csv   # auto-detects month from filename
"""

import os, sys, csv, io, re, argparse, datetime, time
import requests
from google.oauth2 import service_account
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from googleapiclient.discovery import build

# ── CONFIG ────────────────────────────────────────────────────────────────────

SHEET_ID   = '1Vk1WXcbpiJVkhxr_taQo6nDPueGHQCVgNiyq9gb6e_8'
SA_FILE    = os.path.join(os.path.dirname(__file__), 'service_account.json')
CREDS_FILE = os.path.join(os.path.dirname(__file__), 'credentials.json')
TOKEN_FILE = os.path.join(os.path.dirname(__file__), 'token.json')

# Set dynamically at runtime based on month
DATA_TAB = 'Affiliate Data'
RAW_TAB  = 'Raw Data'

GMAIL_SCOPES = ['https://www.googleapis.com/auth/gmail.readonly']
SHEETS_SCOPES = ['https://www.googleapis.com/auth/spreadsheets']

HEADERS = [
    'Month', 'Channel', 'Affiliate Name',
    'Total Orders', 'Delivered Orders',
    'Revenue (₹)', 'AOV (₹)',
    'COD Orders', 'Prepaid Orders',
    'COD Revenue (₹)', 'Prepaid Revenue (₹)',
    'Days Covered', 'Last Updated'
]

# ── AFFILIATE NAME RESOLUTION ─────────────────────────────────────────────────

def resolve_affiliate(source: str, medium: str) -> tuple[str, str]:
    """
    Returns (affiliate_name, channel) from UTM source + medium.
    Handles Trackier format: AffiliateName_PublisherID_SubID
    """
    src = source.strip().lower()
    med = medium.strip().replace('+', ' ')  # decode URL-encoded spaces

    # ── CashKaro (appears in both direct source and via Trackier medium) ──
    if src == 'cashkaro' or med.lower().startswith('cashkaro_'):
        return 'CashKaro', 'Cashback'

    # ── Partnership channel ───────────────────────────────────────────────
    if src == 'partnership':
        name = med.title() if med else 'Unknown'
        return name, 'Partnership'

    # ── Loyalty ───────────────────────────────────────────────────────────
    if src == 'fealtyx':
        return 'FealtyX', 'Loyalty'

    # ── Influencer / Creator ──────────────────────────────────────────────
    if src == 'igxmktng':
        return 'IG Marketing', 'Influencer'

    if src == 'ti':
        return 'TI', 'Other'

    # ── Trackier affiliate network (source = Affiliate / affiliate) ───────
    if src in ('affiliate',):
        return _parse_trackier_medium(med), 'Affiliate Network'

    # ── Fallback: use source as name ──────────────────────────────────────
    if src:
        return source.title(), 'Other'

    return 'Unknown', 'Other'


def _parse_trackier_medium(med: str) -> str:
    """Extract clean affiliate name from Trackier utm_medium."""
    if not med:
        return 'Unknown'

    med = med.strip()

    # Known prefixes → clean names
    KNOWN = [
        (r'^nexora', 'Nexora Digital'),
        (r'^analytics.?cloud', 'Analytics Clouds'),
        (r'^analyticscloud', 'Analytics Clouds'),
        (r'^vcom', 'Vcom'),
        (r'^affnads', 'Affnads'),
        (r'^clickorbit', 'Clickorbit'),
        (r'^cashkaro', 'CashKaro'),
        (r'^buykaro', 'BuyKaro'),
        (r'^wishlink', 'Wishlink'),
    ]
    for pattern, name in KNOWN:
        if re.match(pattern, med, re.IGNORECASE):
            return name

    # Generic: strip Trackier suffix _ID_SubID / _ID_{macro} patterns
    clean = re.sub(r'_\d+[_{}a-zA-Z0-9]*$', '', med)
    clean = re.sub(r'_\d+$', '', clean)
    clean = clean.strip('_').replace('_', ' ').strip()
    return clean.title() if clean else med

# ── CSV PROCESSING ────────────────────────────────────────────────────────────

def process_csv(filepath: str, month_label: str, days_covered: int = 1) -> list[list]:
    """Read CSV, aggregate by affiliate, return sheet rows sorted by revenue."""
    groups = {}

    with open(filepath, newline='', encoding='utf-8-sig') as f:
        reader = csv.DictReader(f)
        for row in reader:
            source   = (row.get('Utm Source')   or '').strip()
            medium   = (row.get('Utm Medium')   or '').strip()
            status   = (row.get('Merchant Order Status') or '').strip().lower()
            payment  = (row.get('Payment Method')        or '').strip().lower()
            try:
                revenue = float(row.get('Grand Total') or 0)
            except ValueError:
                revenue = 0.0

            affiliate, channel = resolve_affiliate(source, medium)

            # Skip clearly non-affiliate traffic
            if channel == 'Other' and source.lower() in (
                'meta', 'facebook', 'google', 'ig', 'direct', 'kwikengage',
                'convertway', 'limechat', 'snapchat', 'crm', 'pr_google',
                '', 'none'
            ):
                continue

            key = (channel, affiliate)
            if key not in groups:
                groups[key] = {'total': 0}
            groups[key]['total'] += 1

    updated_at = datetime.datetime.now().strftime('%d %b %Y %H:%M')
    rows = []
    for (channel, affiliate), g in sorted(groups.items(), key=lambda x: -x[1]['total']):
        rows.append([
            month_label, channel, affiliate,
            g['total'],
            0,   # Delivered Orders — filled by fetch_delivered.py
            0,   # Revenue (₹)
            0,   # AOV (₹)
            0,   # COD Orders
            0,   # Prepaid Orders
            0,   # COD Revenue (₹)
            0,   # Prepaid Revenue (₹)
            days_covered, updated_at,
        ])
    return rows

# ── SHEETS ────────────────────────────────────────────────────────────────────

def get_sheets_client():
    creds = service_account.Credentials.from_service_account_file(
        SA_FILE, scopes=SHEETS_SCOPES
    )
    return build('sheets', 'v4', credentials=creds)


def setup_sheet(sheets):
    """Ensure tabs exist, write headers, apply full formatting."""
    meta = sheets.spreadsheets().get(spreadsheetId=SHEET_ID).execute()
    existing = {s['properties']['title']: s['properties']['sheetId'] for s in meta['sheets']}

    requests = []
    if DATA_TAB not in existing:
        requests.append({'addSheet': {'properties': {'title': DATA_TAB}}})

    if requests:
        sheets.spreadsheets().batchUpdate(
            spreadsheetId=SHEET_ID, body={'requests': requests}
        ).execute()

    # Re-fetch
    meta2 = sheets.spreadsheets().get(spreadsheetId=SHEET_ID).execute()
    gids = {s['properties']['title']: s['properties']['sheetId'] for s in meta2['sheets']}
    data_gid = gids[DATA_TAB]

    # Clear + write headers
    sheets.spreadsheets().values().clear(
        spreadsheetId=SHEET_ID, range=f"'{DATA_TAB}'!A:Z"
    ).execute()
    sheets.spreadsheets().values().update(
        spreadsheetId=SHEET_ID,
        range=f"'{DATA_TAB}'!A1",
        valueInputOption='RAW',
        body={'values': [HEADERS]}
    ).execute()

    # Remove existing banding to avoid conflict
    try:
        meta3 = sheets.spreadsheets().get(
            spreadsheetId=SHEET_ID,
            ranges=[f"'{DATA_TAB}'"],
            includeGridData=False
        ).execute()
        for sheet in meta3['sheets']:
            for br in sheet.get('bandedRanges', []):
                sheets.spreadsheets().batchUpdate(
                    spreadsheetId=SHEET_ID,
                    body={'requests': [{'deleteBanding': {'bandedRangeId': br['bandedRangeId']}}]}
                ).execute()
    except Exception:
        pass

    fmt = [
        # Header: dark charcoal + white bold (no blue)
        {'repeatCell': {
            'range': {'sheetId': data_gid, 'startRowIndex': 0, 'endRowIndex': 1,
                      'startColumnIndex': 0, 'endColumnIndex': len(HEADERS)},
            'cell': {'userEnteredFormat': {
                'backgroundColor': {'red': 0.20, 'green': 0.20, 'blue': 0.20},
                'textFormat': {'bold': True, 'fontSize': 10,
                               'foregroundColor': {'red': 1, 'green': 1, 'blue': 1}},
                'horizontalAlignment': 'CENTER',
                'verticalAlignment': 'MIDDLE',
            }},
            'fields': 'userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)'
        }},
        # Freeze header
        {'updateSheetProperties': {
            'properties': {'sheetId': data_gid, 'gridProperties': {'frozenRowCount': 1}},
            'fields': 'gridProperties.frozenRowCount'
        }},
        # Header row height
        {'updateDimensionProperties': {
            'range': {'sheetId': data_gid, 'dimension': 'ROWS', 'startIndex': 0, 'endIndex': 1},
            'properties': {'pixelSize': 38}, 'fields': 'pixelSize'
        }},
        # Col widths: Month, Channel, Affiliate Name, then numerics
        {'updateDimensionProperties': {
            'range': {'sheetId': data_gid, 'dimension': 'COLUMNS', 'startIndex': 0, 'endIndex': 1},
            'properties': {'pixelSize': 90}, 'fields': 'pixelSize'
        }},
        {'updateDimensionProperties': {
            'range': {'sheetId': data_gid, 'dimension': 'COLUMNS', 'startIndex': 1, 'endIndex': 2},
            'properties': {'pixelSize': 150}, 'fields': 'pixelSize'
        }},
        {'updateDimensionProperties': {
            'range': {'sheetId': data_gid, 'dimension': 'COLUMNS', 'startIndex': 2, 'endIndex': 3},
            'properties': {'pixelSize': 175}, 'fields': 'pixelSize'
        }},
        {'updateDimensionProperties': {
            'range': {'sheetId': data_gid, 'dimension': 'COLUMNS', 'startIndex': 3, 'endIndex': len(HEADERS)},
            'properties': {'pixelSize': 118}, 'fields': 'pixelSize'
        }},
        # Alternate row banding — white + neutral warm grey, no blue
        {'addBanding': {
            'bandedRange': {
                'range': {'sheetId': data_gid, 'startRowIndex': 1,
                          'startColumnIndex': 0, 'endColumnIndex': len(HEADERS)},
                'rowProperties': {
                    'firstBandColor':  {'red': 1.0,  'green': 1.0,   'blue': 1.0},
                    'secondBandColor': {'red': 0.953, 'green': 0.953, 'blue': 0.953},
                }
            }
        }},
        # Data rows: black text, no inherited blue
        {'repeatCell': {
            'range': {'sheetId': data_gid, 'startRowIndex': 1,
                      'startColumnIndex': 0, 'endColumnIndex': len(HEADERS)},
            'cell': {'userEnteredFormat': {
                'textFormat': {'foregroundColor': {'red': 0.1, 'green': 0.1, 'blue': 0.1}, 'fontSize': 10},
            }},
            'fields': 'userEnteredFormat.textFormat'
        }},
        # Center-align numeric cols
        {'repeatCell': {
            'range': {'sheetId': data_gid, 'startRowIndex': 1,
                      'startColumnIndex': 3, 'endColumnIndex': len(HEADERS)},
            'cell': {'userEnteredFormat': {'horizontalAlignment': 'CENTER'}},
            'fields': 'userEnteredFormat.horizontalAlignment'
        }},
    ]
    sheets.spreadsheets().batchUpdate(
        spreadsheetId=SHEET_ID, body={'requests': fmt}
    ).execute()
    print('  Sheet formatted ✅')
    return data_gid


def clear_month_rows(sheets, month_label: str):
    result = sheets.spreadsheets().values().get(
        spreadsheetId=SHEET_ID, range=f"'{DATA_TAB}'!A:A"
    ).execute()
    all_col = result.get('values', [])

    meta = sheets.spreadsheets().get(spreadsheetId=SHEET_ID).execute()
    gids = {s['properties']['title']: s['properties']['sheetId'] for s in meta['sheets']}
    data_gid = gids[DATA_TAB]

    to_delete = [i for i, row in enumerate(all_col) if i > 0 and row and row[0] == month_label]
    if not to_delete:
        return
    reqs = [{'deleteDimension': {'range': {
        'sheetId': data_gid, 'dimension': 'ROWS',
        'startIndex': i, 'endIndex': i + 1
    }}} for i in sorted(to_delete, reverse=True)]
    sheets.spreadsheets().batchUpdate(spreadsheetId=SHEET_ID, body={'requests': reqs}).execute()
    print(f'  Cleared {len(to_delete)} existing rows for {month_label}')


def append_rows(sheets, rows: list[list]):
    if not rows:
        return
    sheets.spreadsheets().values().append(
        spreadsheetId=SHEET_ID,
        range=f"'{DATA_TAB}'!A1",
        valueInputOption='RAW',
        insertDataOption='INSERT_ROWS',
        body={'values': rows}
    ).execute()


def write_raw_dump(sheets, csv_path: str, month_label: str):
    """Write the full CSV into the Raw Data tab, replacing any prior data for this month."""
    # Read all rows from CSV
    with open(csv_path, newline='', encoding='utf-8-sig') as f:
        reader = csv.reader(f)
        all_rows = list(reader)

    if not all_rows:
        return

    headers = all_rows[0]

    # Get or create Raw Data tab
    meta = sheets.spreadsheets().get(spreadsheetId=SHEET_ID).execute()
    gids = {s['properties']['title']: s['properties']['sheetId'] for s in meta['sheets']}

    total_rows = len(all_rows) + 10  # header + data + buffer

    if RAW_TAB not in gids:
        sheets.spreadsheets().batchUpdate(
            spreadsheetId=SHEET_ID,
            body={'requests': [{'addSheet': {'properties': {
                'title': RAW_TAB, 'index': 1,
                'gridProperties': {'rowCount': max(total_rows, 5000), 'columnCount': 80}
            }}}]}
        ).execute()
        meta2 = sheets.spreadsheets().get(spreadsheetId=SHEET_ID).execute()
        gids = {s['properties']['title']: s['properties']['sheetId'] for s in meta2['sheets']}
    else:
        # Expand grid if needed
        raw_gid_tmp = gids[RAW_TAB]
        sheets.spreadsheets().batchUpdate(
            spreadsheetId=SHEET_ID,
            body={'requests': [{'updateSheetProperties': {
                'properties': {'sheetId': raw_gid_tmp,
                               'gridProperties': {'rowCount': max(total_rows, 5000), 'columnCount': 80}},
                'fields': 'gridProperties.rowCount,gridProperties.columnCount'
            }}]}
        ).execute()

    raw_gid = gids[RAW_TAB]

    # Clear existing data
    sheets.spreadsheets().values().clear(
        spreadsheetId=SHEET_ID, range=f"'{RAW_TAB}'!A:BZ"
    ).execute()

    # Write in batches of 5000 rows to avoid payload limits
    BATCH = 5000
    for i in range(0, len(all_rows), BATCH):
        chunk = all_rows[i:i + BATCH]
        start_row = i + 1
        sheets.spreadsheets().values().update(
            spreadsheetId=SHEET_ID,
            range=f"'{RAW_TAB}'!A{start_row}",
            valueInputOption='RAW',
            body={'values': chunk}
        ).execute()
        print(f'  Raw dump: wrote rows {start_row}–{start_row + len(chunk) - 1}')

    # Format header row of raw tab
    sheets.spreadsheets().batchUpdate(
        spreadsheetId=SHEET_ID,
        body={'requests': [
            {'repeatCell': {
                'range': {'sheetId': raw_gid, 'startRowIndex': 0, 'endRowIndex': 1,
                          'startColumnIndex': 0, 'endColumnIndex': len(headers)},
                'cell': {'userEnteredFormat': {
                    'backgroundColor': {'red': 0.18, 'green': 0.18, 'blue': 0.18},
                    'textFormat': {'bold': True, 'foregroundColor': {'red': 1, 'green': 1, 'blue': 1}},
                    'horizontalAlignment': 'CENTER',
                }},
                'fields': 'userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)'
            }},
            {'updateSheetProperties': {
                'properties': {'sheetId': raw_gid, 'gridProperties': {'frozenRowCount': 1}},
                'fields': 'gridProperties.frozenRowCount'
            }},
        ]}
    ).execute()

    print(f'  Raw dump complete: {len(all_rows) - 1} rows written to "{RAW_TAB}" tab ✅')

# ── MAIN ──────────────────────────────────────────────────────────────────────

def run(csv_path: str, month_label: str, days_covered: int):
    global DATA_TAB, RAW_TAB
    DATA_TAB = f'Affiliate Data - {month_label}'
    RAW_TAB  = f'Raw Data - {month_label}'

    print(f'\n=== GoKwik Affiliate Tracker — {month_label} ===')
    sheets = get_sheets_client()

    setup_sheet(sheets)

    print(f'  Processing {csv_path}...')
    rows = process_csv(csv_path, month_label, days_covered)
    print(f'  → {len(rows)} affiliate rows aggregated')

    clear_month_rows(sheets, month_label)
    append_rows(sheets, rows)

    print(f'  Writing raw dump...')
    write_raw_dump(sheets, csv_path, month_label)

    ts = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    print(f'[{ts}] Loaded {len(rows)} affiliate rows for {month_label} from {os.path.basename(csv_path)}')
    print(f'\nDone ✅  https://docs.google.com/spreadsheets/d/{SHEET_ID}/edit')


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--csv',   required=True, help='Path to GoKwik orders CSV')
    parser.add_argument('--month', default=None,  help='Month as YYYY-MM (default: auto from filename)')
    parser.add_argument('--days',  type=int, default=1, help='Number of days covered by this CSV')
    args = parser.parse_args()

    # Auto-detect month from filename e.g. order-report-20260831-20260930.csv
    if args.month:
        target = datetime.datetime.strptime(args.month, '%Y-%m')
        month_label = target.strftime('%b %Y')
    else:
        m = re.search(r'(\d{4})(\d{2})\d{2}\.csv$', args.csv)
        if m:
            month_label = datetime.date(int(m.group(1)), int(m.group(2)), 1).strftime('%b %Y')
        else:
            month_label = datetime.date.today().strftime('%b %Y')

    run(args.csv, month_label, args.days)
