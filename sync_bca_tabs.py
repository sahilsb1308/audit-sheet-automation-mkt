"""
Sync BCA tabs to Swiss Beauty Audit sheet.
Run whenever you want fresh data:
  python3 sync_bca_tabs.py
"""

import os, json, time, warnings
warnings.filterwarnings('ignore')
from google.oauth2 import service_account
from googleapiclient.discovery import build

DEST_ID        = '1hbs9LKaUkYAgz16axgTkuj1SBcJ9fS1Nl6mxme2qUJ0'
STATUS_SRC_ID  = '1bUGowMn1jDjjK6eEnfy84OGfwgGuOnWIltnlu4caTa8'
SA_FILE        = os.path.join(os.path.dirname(__file__), 'service_account.json')

# Status enrichment config: read D2C Live Status from STATUS_SRC_ID and write to dest tabs
# header_row is 1-based; name_col / status_col are 0-based
STATUS_TABS = [
    {
        'source_tab':        "Nov'26",
        'source_header_row': 3,   # row 3 has headers in source
        'source_name_col':   0,   # Name
        'source_status_col': 17,  # D2C Live Status
        'dest_tab':          "November'26 SB",
        'dest_header_row':   3,
        'dest_name_col':     0,
        'dest_status_col':   9,   # Status column in dest
    },
    {
        'source_tab':        "Dec'26",   # may not exist yet — handled gracefully
        'source_header_row': 3,
        'source_name_col':   0,
        'source_status_col': 17,
        'dest_tab':          "December'26",
        'dest_header_row':   3,
        'dest_name_col':     0,
        'dest_status_col':   None,  # find dynamically from dest header
    },
    {
        'source_tab':        "Nov'26",
        'source_header_row': 3,
        'source_name_col':   0,
        'source_status_col': 17,
        'dest_tab':          'Nov Link Tracker',
        'dest_header_row':   1,
        'dest_name_col':     1,   # Name at index 1 in dest
        'dest_status_col':   6,   # Status at index 6 in dest
    },
]

TABS = [
    {
        'source_id':  '149yn0DtyHICdqb6fAfRfa_bRa1BcV-R1x_wlNDcsRVg',
        'source_tab': "November'26",
        'dest_tab':   "November'26",
        'cols':       None,          # all columns
        'link_col':   2,             # col C (0-based) = Link
        'header_row': 2,             # row index 2 = row 3 (0-based)
    },
    {
        'source_id':  '149yn0DtyHICdqb6fAfRfa_bRa1BcV-R1x_wlNDcsRVg',
        'source_tab': "December'26",
        'dest_tab':   "December'26",
        'cols':       None,
        'link_col':   2,
        'header_row': 2,
    },
    {
        'source_id':  '1ta0X2nZxmXbC37IdY-r5I6h9u8VfAFJgR5JUu3IBPHc',
        'source_tab': 'Nov Link Tracker ',   # trailing space in source
        'dest_tab':   'Nov Link Tracker',
        'cols':       [0, 2, 4, 6, 9],       # A, C, E, G, J
        'link_col':   2,                      # col E in source → col C after filter
        'header_row': 0,
    },
]


def rgb(h):
    h = h.lstrip('#')
    return {'red': int(h[0:2],16)/255, 'green': int(h[2:4],16)/255, 'blue': int(h[4:6],16)/255}


def col_letter(idx):
    if idx < 26: return chr(65 + idx)
    return chr(64 + idx // 26) + chr(65 + idx % 26)


def tab_range(tab, cell_range):
    """Build a valid Sheets API range, escaping apostrophes in tab names."""
    escaped = tab.replace("'", "''")
    return f"'{escaped}'!{cell_range}"


def get_creds():
    # GitHub Actions: load from env var GOOGLE_SERVICE_ACCOUNT
    sa_env = os.environ.get('GOOGLE_SERVICE_ACCOUNT')
    if sa_env:
        info = json.loads(sa_env)
        return service_account.Credentials.from_service_account_info(
            info, scopes=['https://www.googleapis.com/auth/spreadsheets']
        )
    return service_account.Credentials.from_service_account_file(
        SA_FILE, scopes=['https://www.googleapis.com/auth/spreadsheets']
    )


def enrich_status(sheets):
    """Read D2C Live Status from STATUS_SRC_ID and write to matching rows in dest tabs."""
    # Cache source statuses per tab (avoid re-fetching same source tab)
    src_cache = {}

    for cfg in STATUS_TABS:
        dest = cfg['dest_tab']
        src_tab = cfg['source_tab']
        print(f'Enriching status → {dest}...')

        # Read source name→status map (cached)
        if src_tab not in src_cache:
            try:
                res = sheets.spreadsheets().values().get(
                    spreadsheetId=STATUS_SRC_ID,
                    range=tab_range(src_tab, 'A:T'),
                    valueRenderOption='FORMATTED_VALUE'
                ).execute()
                src_rows = res.get('values', [])
            except Exception as e:
                print(f'  Source tab "{src_tab}" not found, skipping ({e})')
                src_cache[src_tab] = {}
                continue

            name_col   = cfg['source_name_col']
            status_col = cfg['source_status_col']
            hdr        = cfg['source_header_row'] - 1  # 0-based index of header row
            name_status = {}
            for row in src_rows[hdr + 1:]:  # data rows after header
                name = row[name_col].strip() if len(row) > name_col else ''
                status = row[status_col].strip() if len(row) > status_col else ''
                if name:
                    name_status[name.lower()] = status
            src_cache[src_tab] = name_status
            print(f'  Source: {len(name_status)} names with status loaded')

        name_status = src_cache[src_tab]
        if not name_status:
            print(f'  No source data, skipping')
            continue

        # Read dest rows
        try:
            res2 = sheets.spreadsheets().values().get(
                spreadsheetId=DEST_ID,
                range=tab_range(dest, 'A:Z'),
                valueRenderOption='FORMATTED_VALUE'
            ).execute()
            dest_rows = res2.get('values', [])
        except Exception as e:
            print(f'  Dest tab "{dest}" not readable, skipping ({e})')
            continue

        hdr_idx    = cfg['dest_header_row'] - 1  # 0-based
        name_col_d = cfg['dest_name_col']
        status_col_d = cfg['dest_status_col']

        # If dest_status_col is None, find it from header row
        if status_col_d is None and len(dest_rows) > hdr_idx:
            hdr_row = dest_rows[hdr_idx]
            for i, h in enumerate(hdr_row):
                if 'status' in h.strip().lower():
                    status_col_d = i
                    break
            if status_col_d is None:
                print(f'  No Status column found in {dest}, skipping')
                continue

        status_col_letter = col_letter(status_col_d)
        updates = []
        for row_i, row in enumerate(dest_rows[hdr_idx + 1:], start=hdr_idx + 2):  # 1-based sheet row
            name = row[name_col_d].strip() if len(row) > name_col_d else ''
            if not name:
                continue
            status = name_status.get(name.lower(), '')
            if status:
                updates.append({
                    'range': tab_range(dest, f"{status_col_letter}{row_i}"),
                    'values': [[status]]
                })

        if updates:
            sheets.spreadsheets().values().batchUpdate(
                spreadsheetId=DEST_ID,
                body={'valueInputOption': 'RAW', 'data': updates}
            ).execute()
            print(f'  {len(updates)} status cells written ✅')
        else:
            print(f'  No matching names found')
        time.sleep(0.5)


def run():
    creds  = get_creds()
    sheets = build('sheets', 'v4', credentials=creds)

    meta = sheets.spreadsheets().get(spreadsheetId=DEST_ID).execute()
    gids = {s['properties']['title']: s['properties']['sheetId'] for s in meta['sheets']}

    for tab in TABS:
        dest = tab['dest_tab']
        print(f'Syncing {dest}...')

        # Clear destination (skip if tab doesn't exist yet)
        try:
            sheets.spreadsheets().values().clear(
                spreadsheetId=DEST_ID, range=tab_range(dest, 'A:AZ')
            ).execute()
        except Exception as e:
            if '400' in str(e) or 'parse range' in str(e).lower() or 'Unable to parse' in str(e):
                print(f'  Tab "{dest}" not found in destination, skipping')
                continue
            raise

        # Read from source
        res = sheets.spreadsheets().values().get(
            spreadsheetId=tab['source_id'],
            range=tab_range(tab['source_tab'], 'A:Z'),
            valueRenderOption='FORMATTED_VALUE'
        ).execute()
        rows = res.get('values', [])
        if not rows:
            print(f'  No data'); continue

        # Filter columns if needed
        if tab['cols']:
            filtered = []
            for row in rows:
                filtered.append([row[i] if i < len(row) else '' for i in tab['cols']])
            rows = filtered

        # Pad all rows to same length
        ncols = max(len(r) for r in rows)
        rows = [r + [''] * (ncols - len(r)) for r in rows]

        # Write data
        sheets.spreadsheets().values().update(
            spreadsheetId=DEST_ID,
            range=tab_range(dest, 'A1'),
            valueInputOption='RAW',
            body={'values': rows}
        ).execute()
        print(f'  {len(rows)} rows written ✅')

        # Add clickable Open Link column after data
        gid = gids.get(dest)
        if gid is None:
            time.sleep(1); continue

        header_row_idx = tab['header_row']
        data_start     = header_row_idx + 2  # 1-based row after header
        link_col_dest  = tab['link_col'] if not tab['cols'] else tab['cols'].index(
            tab['link_col'] if tab['link_col'] in tab['cols'] else 4
        ) if tab['cols'] else tab['link_col']

        # For Nov Link Tracker, link in source col E (index 4) → dest col C (index 2 after filter)
        if tab['cols']:
            src_link = tab['link_col']
            link_col_dest = tab['cols'].index(src_link) if src_link in tab['cols'] else 2

        open_col_idx = ncols  # one column after data
        open_col     = col_letter(open_col_idx)
        link_col_ltr = col_letter(link_col_dest)
        data_row     = data_start

        formula_cell = tab_range(dest, f"{open_col}{header_row_idx + 1}")
        formula = (
            f'={{"Open Link";ARRAYFORMULA(IF({link_col_ltr}{data_row}:{link_col_ltr}="","",HYPERLINK({link_col_ltr}{data_row}:{link_col_ltr},"Open")))}}'
        )
        sheets.spreadsheets().values().update(
            spreadsheetId=DEST_ID,
            range=formula_cell,
            valueInputOption='USER_ENTERED',
            body={'values': [[formula]]}
        ).execute()

        # Format header of Open Link col
        sheets.spreadsheets().batchUpdate(spreadsheetId=DEST_ID, body={'requests': [
            {'repeatCell': {
                'range': {'sheetId': gid, 'startRowIndex': header_row_idx,
                          'endRowIndex': header_row_idx + 1,
                          'startColumnIndex': open_col_idx, 'endColumnIndex': open_col_idx + 1},
                'cell': {'userEnteredFormat': {
                    'backgroundColor': rgb('#4A5568'),
                    'textFormat': {'bold': True, 'fontSize': 10, 'foregroundColor': rgb('#FFFFFF')},
                    'horizontalAlignment': 'CENTER',
                }},
                'fields': 'userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)'
            }}
        ]}).execute()
        print(f'  Open Link column added at col {open_col} ✅')
        time.sleep(1)

    # Enrich Status column from status source sheet
    print()
    enrich_status(sheets)

    print(f'\nDone ✅  https://docs.google.com/spreadsheets/d/{DEST_ID}/edit')


if __name__ == '__main__':
    run()
