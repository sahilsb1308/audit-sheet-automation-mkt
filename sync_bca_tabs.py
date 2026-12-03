"""
Sync BCA tabs to Swiss Beauty Audit sheet.
Run whenever you want fresh data:
  python3 sync_bca_tabs.py
"""

import os, json, time, warnings
warnings.filterwarnings('ignore')
from google.oauth2 import service_account
from googleapiclient.discovery import build

DEST_ID  = '1hbs9LKaUkYAgz16axgTkuj1SBcJ9fS1Nl6mxme2qUJ0'
SA_FILE  = os.path.join(os.path.dirname(__file__), 'service_account.json')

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


def run():
    creds  = get_creds()
    sheets = build('sheets', 'v4', credentials=creds)

    meta = sheets.spreadsheets().get(spreadsheetId=DEST_ID).execute()
    gids = {s['properties']['title']: s['properties']['sheetId'] for s in meta['sheets']}

    for tab in TABS:
        dest = tab['dest_tab']
        print(f'Syncing {dest}...')

        # Clear destination
        sheets.spreadsheets().values().clear(
            spreadsheetId=DEST_ID, range=f"'{dest}'!A:AZ"
        ).execute()

        # Read from source
        res = sheets.spreadsheets().values().get(
            spreadsheetId=tab['source_id'],
            range=f"'{tab['source_tab']}'!A:Z",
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
            range=f"'{dest}'!A1",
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

        formula_cell = f"'{dest}'!{open_col}{header_row_idx + 1}"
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

    print(f'\nDone ✅  https://docs.google.com/spreadsheets/d/{DEST_ID}/edit')


if __name__ == '__main__':
    run()
