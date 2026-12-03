"""
Fetch Clickpost delivery status for affiliate orders and update the sheet.
Adds/updates a 'Delivered Orders' column in the Affiliate Data tab.

Usage:
  python3 fetch_delivered.py --csv /path/to/order-report.csv --month 2026-09
"""

import os, sys, csv, re, json, time, argparse, datetime
import urllib.request
from google.oauth2 import service_account
from googleapiclient.discovery import build

# ── CONFIG ────────────────────────────────────────────────────────────────────

SHEET_ID  = '1Vk1WXcbpiJVkhxr_taQo6nDPueGHQCVgNiyq9gb6e_8'
SA_FILE   = os.path.join(os.path.dirname(__file__), 'service_account.json')
DATA_TAB  = 'Affiliate Data'  # overridden at runtime

CP_USERNAME = os.environ.get('CLICKPOST_USERNAME', 'swissbeauty')
CP_KEY      = os.environ.get('CLICKPOST_KEY', '')
CP_API      = 'https://api.clickpost.in/api/v2/track-order/'
BATCH_SIZE  = 10   # Clickpost URL limit ~360 chars; 10 AWBs fits safely
SLEEP_SEC   = 0.15  # polite delay between batches

# AWB prefix → Clickpost cp_id
# SF = Shadowfax(9), 2364 = Bluedart(4), 1540 = Ekart(6), everything else = Delhivery(5)
def awb_to_cp_id(awb: str) -> int:
    if awb.upper().startswith('SF'):
        return 9
    if awb[:4] == '2364':
        return 4
    if awb[:4] == '1540':
        return 6
    return 5  # Delhivery covers all 77xx/80xx/90xx patterns


def clean_awb(raw: str) -> str:
    """GoKwik sometimes stores 'AWB | AWB | AWB' — take the first."""
    return raw.split('|')[0].strip()


# ── CLICKPOST FETCH ───────────────────────────────────────────────────────────

def fetch_batch(awbs: list[str], cp_id: int) -> dict[str, str]:
    """Returns {awb: bucket_description} for a batch of same-courier AWBs."""
    waybill_str = ','.join(awbs)
    url = f'{CP_API}?username={CP_USERNAME}&key={CP_KEY}&waybill={waybill_str}&cp_id={cp_id}'
    try:
        with urllib.request.urlopen(url, timeout=15) as r:
            data = json.loads(r.read())
        result = data.get('result') or {}
        out = {}
        for awb, v in result.items():
            bucket = (v.get('latest_status') or {}).get('clickpost_status_bucket_description', '')
            out[awb] = bucket
        return out
    except Exception as e:
        print(f'\n  [warn] batch fetch failed (cp_id={cp_id}, n={len(awbs)}): {e}')
        return {}


def fetch_all_statuses(awbs: list[str]) -> dict[str, str]:
    """Fetch delivery status for all AWBs, grouped by courier."""
    # Group by cp_id
    groups: dict[int, list[str]] = {}
    for awb in awbs:
        cp = awb_to_cp_id(awb)
        groups.setdefault(cp, []).append(awb)

    statuses = {}
    total_batches = sum((len(v) + BATCH_SIZE - 1) // BATCH_SIZE for v in groups.values())
    done = 0

    for cp_id, awb_list in groups.items():
        for i in range(0, len(awb_list), BATCH_SIZE):
            batch = awb_list[i:i + BATCH_SIZE]
            result = fetch_batch(batch, cp_id)
            statuses.update(result)
            done += 1
            print(f'  Clickpost: {done}/{total_batches} batches — {len(statuses)} AWBs fetched', end='\r')
            time.sleep(SLEEP_SEC)

    print()
    return statuses


# ── AGGREGATE DELIVERED PER AFFILIATE ─────────────────────────────────────────

def resolve_affiliate(source: str, medium: str) -> tuple[str, str]:
    src = source.strip().lower()
    med = medium.strip().replace('+', ' ')
    if src == 'cashkaro' or med.lower().startswith('cashkaro_'):
        return 'CashKaro', 'Cashback'
    if src == 'partnership':
        return med.title() if med else 'Unknown', 'Partnership'
    if src == 'fealtyx':
        return 'FealtyX', 'Loyalty'
    if src == 'igxmktng':
        return 'IG Marketing', 'Influencer'

    if src == 'ti':
        return 'TI', 'Other'
    if src == 'affiliate':
        return _parse_trackier_medium(med), 'Affiliate Network'
    if src:
        return source.title(), 'Other'
    return 'Unknown', 'Other'


def _parse_trackier_medium(med: str) -> str:
    if not med: return 'Unknown'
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
    clean = re.sub(r'_\d+[_{}a-zA-Z0-9]*$', '', med)
    clean = re.sub(r'_\d+$', '', clean).strip('_').replace('_', ' ').strip()
    return clean.title() if clean else med


SKIP_SOURCES = {
    'meta', 'facebook', 'google', 'ig', 'direct', 'kwikengage',
    'convertway', 'limechat', 'snapchat', 'crm', 'pr_google', '', 'none'
}

def build_delivered_metrics(csv_path: str, statuses: dict[str, str]) -> dict[tuple, dict]:
    """Returns {(channel, affiliate): {delivered, revenue, cod, prepaid, cod_rev, prepaid_rev}}
    All metrics are based solely on Clickpost-delivered orders."""
    groups = {}
    with open(csv_path, newline='', encoding='utf-8-sig') as f:
        for row in csv.DictReader(f):
            source = (row.get('Utm Source') or '').strip()
            medium = (row.get('Utm Medium') or '').strip()
            affiliate, channel = resolve_affiliate(source, medium)

            if channel == 'Other' and source.lower() in SKIP_SOURCES:
                continue

            awb = clean_awb(row.get('AWB Number') or '')
            if not awb or statuses.get(awb) != 'Delivered':
                continue

            payment = (row.get('Payment Method') or '').strip().lower()
            try:
                revenue = float(row.get('Grand Total') or 0)
            except ValueError:
                revenue = 0.0

            key = (channel, affiliate)
            if key not in groups:
                groups[key] = {'delivered': 0, 'revenue': 0.0, 'cod': 0, 'prepaid': 0, 'cod_rev': 0.0, 'prepaid_rev': 0.0}
            g = groups[key]
            g['delivered'] += 1
            g['revenue']   += revenue
            if 'cod' in payment or 'cash' in payment:
                g['cod']     += 1; g['cod_rev']     += revenue
            else:
                g['prepaid'] += 1; g['prepaid_rev'] += revenue
    return groups


# ── SHEET UPDATE ──────────────────────────────────────────────────────────────

def get_sheets_client():
    creds = service_account.Credentials.from_service_account_file(
        SA_FILE, scopes=['https://www.googleapis.com/auth/spreadsheets']
    )
    return build('sheets', 'v4', credentials=creds)


METRIC_COLS = ['Delivered Orders', 'Revenue (₹)', 'AOV (₹)', 'COD Orders', 'Prepaid Orders', 'COD Revenue (₹)', 'Prepaid Revenue (₹)']

def update_sheet_delivered(sheets, month_label: str, metrics: dict[tuple, dict]):
    """Update Delivered Orders + all revenue/COD/prepaid columns from delivered orders."""
    result = sheets.spreadsheets().values().get(
        spreadsheetId=SHEET_ID, range=f"'{DATA_TAB}'!A:Z"
    ).execute()
    rows = result.get('values', [])
    if not rows:
        print('  No data in sheet yet.')
        return

    header = rows[0]
    col_idx = {h: i for i, h in enumerate(header)}

    updates = []
    for i, row in enumerate(rows[1:], start=2):
        if not row or len(row) < 3:
            continue
        if row[0] != month_label:
            continue
        key = (row[1], row[2])
        g = metrics.get(key, {})

        delivered = g.get('delivered', 0)
        revenue   = round(g.get('revenue', 0))
        aov       = round(revenue / delivered) if delivered else 0
        cod       = g.get('cod', 0)
        prepaid   = g.get('prepaid', 0)
        cod_rev   = round(g.get('cod_rev', 0))
        pre_rev   = round(g.get('prepaid_rev', 0))

        vals = [delivered, revenue, aov, cod, prepaid, cod_rev, pre_rev]
        for col_name, val in zip(METRIC_COLS, vals):
            if col_name in col_idx:
                col_letter = chr(ord('A') + col_idx[col_name])
                updates.append({'range': f"'{DATA_TAB}'!{col_letter}{i}", 'values': [[val]]})

    if updates:
        sheets.spreadsheets().values().batchUpdate(
            spreadsheetId=SHEET_ID,
            body={'valueInputOption': 'RAW', 'data': updates}
        ).execute()
        print(f'  Updated {len(updates)} cells across {len(metrics)} affiliates ✅')
    else:
        print(f'  No rows found for {month_label}')


# ── MAIN ──────────────────────────────────────────────────────────────────────

def run(csv_path: str, month_label: str):
    global DATA_TAB
    DATA_TAB = f'Affiliate Data - {month_label}'
    print(f'\n=== Clickpost Delivery Fetch — {month_label} ===')

    # Collect all AWBs (affiliate orders only)
    awbs = []
    with open(csv_path, newline='', encoding='utf-8-sig') as f:
        for row in csv.DictReader(f):
            source = (row.get('Utm Source') or '').strip()
            _, channel = resolve_affiliate(source, (row.get('Utm Medium') or '').strip())
            if channel == 'Other' and source.lower() in SKIP_SOURCES:
                continue
            awb = clean_awb(row.get('AWB Number') or '')
            if awb:
                awbs.append(awb)

    unique_awbs = list(set(awbs))
    cache_file = os.path.join(os.path.dirname(__file__), f'clickpost_cache_{month_label.replace(" ", "_")}.json')

    if os.path.exists(cache_file):
        with open(cache_file) as f:
            statuses = json.load(f)
        print(f'  Loaded {len(statuses)} AWB statuses from cache')
    else:
        print(f'  {len(unique_awbs)} unique AWBs to fetch from Clickpost...')
        statuses = fetch_all_statuses(unique_awbs)
        with open(cache_file, 'w') as f:
            json.dump(statuses, f)
        print(f'  Cached to {cache_file}')
    delivered_total = sum(1 for v in statuses.values() if v == 'Delivered')
    print(f'  {delivered_total} delivered / {len(statuses)} AWBs tracked')

    metrics = build_delivered_metrics(csv_path, statuses)

    sheets = get_sheets_client()
    update_sheet_delivered(sheets, month_label, metrics)

    print(f'\nDone ✅  https://docs.google.com/spreadsheets/d/{SHEET_ID}/edit')


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--csv',   required=True)
    parser.add_argument('--month', default=None, help='YYYY-MM or auto-detected from filename')
    args = parser.parse_args()

    if args.month:
        month_label = datetime.datetime.strptime(args.month, '%Y-%m').strftime('%b %Y')
    else:
        m = re.search(r'(\d{4})(\d{2})\d{2}\.csv$', args.csv)
        month_label = datetime.date(int(m.group(1)), int(m.group(2)), 1).strftime('%b %Y') if m else datetime.date.today().strftime('%b %Y')

    run(args.csv, month_label)
