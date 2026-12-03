"""
Re-fetch non-Delivered AWBs from Clickpost, update cache,
then write fresh Delivery Status to column CA in Raw Data tab.
"""

import os, csv, json, time, urllib.request
from google.oauth2 import service_account
from googleapiclient.discovery import build

SHEET_ID   = '1Vk1WXcbpiJVkhxr_taQo6nDPueGHQCVgNiyq9gb6e_8'
RAW_TAB    = 'Raw Data'
SA_FILE    = os.path.join(os.path.dirname(__file__), 'service_account.json')
CACHE_FILE = os.path.join(os.path.dirname(__file__), 'clickpost_cache_Sep_2026.json')
CSV_PATH   = '/Users/sahil/Desktop/order-report-20260831-20260930.csv'

CP_USERNAME = os.environ.get('CLICKPOST_USERNAME', 'swissbeauty')
CP_KEY      = os.environ.get('CLICKPOST_KEY', '')
CP_API      = 'https://api.clickpost.in/api/v2/track-order/'
BATCH_SIZE  = 10
SLEEP_SEC   = 0.15

# Statuses that are final — no need to re-fetch
FINAL_STATUSES = {'Delivered', 'Returned'}


def awb_to_cp_id(awb: str) -> int:
    if awb.upper().startswith('SF'): return 9
    if awb[:4] == '2364': return 4
    if awb[:4] == '1540': return 6
    return 5


def clean_awb(raw: str) -> str:
    return raw.split('|')[0].strip()


def fetch_batch(awbs, cp_id):
    url = f'{CP_API}?username={CP_USERNAME}&key={CP_KEY}&waybill={",".join(awbs)}&cp_id={cp_id}'
    try:
        with urllib.request.urlopen(url, timeout=15) as r:
            data = json.loads(r.read())
        out = {}
        for awb, v in (data.get('result') or {}).items():
            bucket = (v.get('latest_status') or {}).get('clickpost_status_bucket_description', '')
            out[awb] = bucket
        return out
    except Exception as e:
        print(f'\n  [warn] batch failed (cp_id={cp_id}): {e}')
        return {}


def fetch_awbs(awbs_to_fetch, label):
    groups = {}
    for awb in awbs_to_fetch:
        groups.setdefault(awb_to_cp_id(awb), []).append(awb)

    total = sum((len(v) + BATCH_SIZE - 1) // BATCH_SIZE for v in groups.values())
    done, results = 0, {}
    for cp_id, lst in groups.items():
        for i in range(0, len(lst), BATCH_SIZE):
            batch = lst[i:i + BATCH_SIZE]
            results.update(fetch_batch(batch, cp_id))
            done += 1
            print(f'  {label}: {done}/{total} batches — {len(results)} fetched', end='\r')
            time.sleep(SLEEP_SEC)
    print()
    return results


def get_sheets_client():
    creds = service_account.Credentials.from_service_account_file(
        SA_FILE, scopes=['https://www.googleapis.com/auth/spreadsheets']
    )
    return build('sheets', 'v4', credentials=creds)


def update_raw_data_tab(sheets, statuses):
    print('  Reading Raw Data AWB column from sheet...')

    # Read just the AWB column from Raw Data — header row first to find AWB col index
    header_res = sheets.spreadsheets().values().get(
        spreadsheetId=SHEET_ID, range=f"'{RAW_TAB}'!1:1"
    ).execute()
    header = (header_res.get('values') or [[]])[0]

    awb_col = None
    delivery_col = None
    for i, h in enumerate(header):
        if 'awb' in h.strip().lower():
            awb_col = i
        if 'delivery' in h.strip().lower():
            delivery_col = i

    if awb_col is None:
        print('  ERROR: AWB column not found in Raw Data header')
        return

    if delivery_col is None:
        delivery_col = 78  # CA = index 78 (0-based)
        print(f'  Delivery Status col not in header, using default index {delivery_col} (CA)')
    else:
        print(f'  Delivery Status col at index {delivery_col} ({chr(65 + delivery_col) if delivery_col < 26 else "C" + chr(65 + delivery_col - 26)})')

    awb_col_letter  = chr(65 + awb_col) if awb_col < 26 else 'A' + chr(65 + awb_col - 26)
    # Column CA: index 78 → C + A = col 79 (1-based), letter = "CA"
    def col_letter(idx):
        if idx < 26: return chr(65 + idx)
        return chr(64 + idx // 26) + chr(65 + idx % 26)

    print(f'  Reading AWB column {awb_col_letter}...')
    awb_res = sheets.spreadsheets().values().get(
        spreadsheetId=SHEET_ID,
        range=f"'{RAW_TAB}'!{awb_col_letter}:{awb_col_letter}"
    ).execute()
    awb_col_data = awb_res.get('values', [])

    # Build batch update: for each row with an AWB, write status to delivery col
    dest_col = col_letter(delivery_col)
    updates = []
    matched = 0
    for row_idx, cell in enumerate(awb_col_data):
        if row_idx == 0:
            continue  # skip header
        if not cell:
            continue
        awb = clean_awb(cell[0])
        status = statuses.get(awb, '')
        if status:
            updates.append({
                'range': f"'{RAW_TAB}'!{dest_col}{row_idx + 1}",
                'values': [[status]]
            })
            matched += 1

    if not updates:
        print('  No matching AWBs found in sheet')
        return

    print(f'  Writing {matched} statuses to column {dest_col}...')
    CHUNK = 5000  # fewer requests = stays under 60 writes/min quota
    for i in range(0, len(updates), CHUNK):
        chunk = updates[i:i + CHUNK]
        while True:
            try:
                sheets.spreadsheets().values().batchUpdate(
                    spreadsheetId=SHEET_ID,
                    body={'valueInputOption': 'RAW', 'data': chunk}
                ).execute()
                break
            except Exception as e:
                if '429' in str(e):
                    print(f'\n  Rate limited, waiting 30s...')
                    time.sleep(30)
                else:
                    raise
        print(f'  Wrote {min(i + CHUNK, len(updates))}/{len(updates)} cells', end='\r')
        time.sleep(1.5)  # stay under 60 write requests/min
    print()
    print(f'  Raw Data CA column updated ✅')


def run():
    print('\n=== Update Raw Data Delivery Status ===')

    # Load cache
    with open(CACHE_FILE) as f:
        cache = json.load(f)
    print(f'  Cache: {len(cache)} AWBs loaded')

    # Find AWBs not in cache or with non-final status
    to_refetch = [awb for awb, status in cache.items() if status not in FINAL_STATUSES]
    print(f'  {len(to_refetch)} non-final AWBs to re-fetch (In Transit, Failed, Out for Delivery, etc.)')

    # Also find any AWBs in CSV not in cache at all
    all_csv_awbs = set()
    with open(CSV_PATH, newline='', encoding='utf-8-sig') as f:
        for row in csv.DictReader(f):
            awb = clean_awb(row.get('AWB Number') or '')
            if awb:
                all_csv_awbs.add(awb)
    new_awbs = [a for a in all_csv_awbs if a not in cache]
    print(f'  {len(new_awbs)} AWBs in CSV not yet in cache')

    # Fetch
    fresh = {}
    if to_refetch:
        fresh.update(fetch_awbs(to_refetch, 'Re-fetching non-final'))
    if new_awbs:
        fresh.update(fetch_awbs(new_awbs, 'Fetching new AWBs'))

    if fresh:
        cache.update(fresh)
        with open(CACHE_FILE, 'w') as f:
            json.dump(cache, f)
        print(f'  Cache updated: {len(cache)} total AWBs')

    # Summary of updated statuses
    from collections import Counter
    counts = Counter(cache.values())
    for status, n in counts.most_common():
        print(f'    {n:6}  {status}')

    # Write to sheet
    sheets = get_sheets_client()
    update_raw_data_tab(sheets, cache)

    print(f'\nDone ✅  https://docs.google.com/spreadsheets/d/{SHEET_ID}/edit')


if __name__ == '__main__':
    import warnings; warnings.filterwarnings('ignore')
    run()
