"""
Apply soft, easy-on-eyes formatting to Affiliate Data tab.
Runs standalone — does NOT touch data.
"""

import os
from google.oauth2 import service_account
from googleapiclient.discovery import build

SHEET_ID = '1Vk1WXcbpiJVkhxr_taQo6nDPueGHQCVgNiyq9gb6e_8'
DATA_TAB  = 'Affiliate Data - Oct 2026'
RAW_TAB   = 'Raw Data - Oct 2026'
SA_FILE   = os.path.join(os.path.dirname(__file__), 'service_account.json')

HEADERS = [
    'Month', 'Channel', 'Affiliate Name',
    'Total Orders', 'Delivered Orders',
    'Revenue (₹)', 'AOV (₹)',
    'COD Orders', 'Prepaid Orders',
    'COD Revenue (₹)', 'Prepaid Revenue (₹)',
    'Days Covered', 'Last Updated'
]

def rgb(hex_str):
    h = hex_str.lstrip('#')
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return {'red': round(r/255, 4), 'green': round(g/255, 4), 'blue': round(b/255, 4)}


def reformat(sheets):
    meta = sheets.spreadsheets().get(spreadsheetId=SHEET_ID).execute()
    gids = {s['properties']['title']: s['properties']['sheetId'] for s in meta['sheets']}

    data_gid = gids.get(DATA_TAB)
    raw_gid  = gids.get(RAW_TAB)
    if data_gid is None:
        print('  Affiliate Data tab not found'); return

    # ── Remove existing banding ───────────────────────────────────────────────
    for sheet in meta['sheets']:
        if sheet['properties']['sheetId'] not in (data_gid, raw_gid):
            continue
        for br in sheet.get('bandedRanges', []):
            sheets.spreadsheets().batchUpdate(
                spreadsheetId=SHEET_ID,
                body={'requests': [{'deleteBanding': {'bandedRangeId': br['bandedRangeId']}}]}
            ).execute()

    # ── Palette ───────────────────────────────────────────────────────────────
    # Header: soft slate-blue (not harsh black)
    HDR_BG   = rgb('#4A5568')   # muted slate-blue  ← the key change
    HDR_FG   = rgb('#FFFFFF')   # white text
    ROW1     = rgb('#FFFFFF')   # pure white
    ROW2     = rgb('#F7F8FA')   # barely-there cool white (not grey)
    TEXT     = rgb('#2D3748')   # soft charcoal, not pure black

    n = len(HEADERS)

    fmt = [
        # ── Header row ────────────────────────────────────────────────────────
        {'repeatCell': {
            'range': {'sheetId': data_gid, 'startRowIndex': 0, 'endRowIndex': 1,
                      'startColumnIndex': 0, 'endColumnIndex': n},
            'cell': {'userEnteredFormat': {
                'backgroundColor': HDR_BG,
                'textFormat': {'bold': True, 'fontSize': 10, 'foregroundColor': HDR_FG},
                'horizontalAlignment': 'CENTER',
                'verticalAlignment': 'MIDDLE',
                'padding': {'top': 6, 'bottom': 6},
            }},
            'fields': 'userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment,padding)'
        }},

        # ── Freeze + header row height ────────────────────────────────────────
        {'updateSheetProperties': {
            'properties': {'sheetId': data_gid, 'gridProperties': {'frozenRowCount': 1}},
            'fields': 'gridProperties.frozenRowCount'
        }},
        {'updateDimensionProperties': {
            'range': {'sheetId': data_gid, 'dimension': 'ROWS', 'startIndex': 0, 'endIndex': 1},
            'properties': {'pixelSize': 36}, 'fields': 'pixelSize'
        }},

        # ── Column widths ─────────────────────────────────────────────────────
        {'updateDimensionProperties': {
            'range': {'sheetId': data_gid, 'dimension': 'COLUMNS', 'startIndex': 0, 'endIndex': 1},
            'properties': {'pixelSize': 90}, 'fields': 'pixelSize'
        }},
        {'updateDimensionProperties': {
            'range': {'sheetId': data_gid, 'dimension': 'COLUMNS', 'startIndex': 1, 'endIndex': 2},
            'properties': {'pixelSize': 155}, 'fields': 'pixelSize'
        }},
        {'updateDimensionProperties': {
            'range': {'sheetId': data_gid, 'dimension': 'COLUMNS', 'startIndex': 2, 'endIndex': 3},
            'properties': {'pixelSize': 180}, 'fields': 'pixelSize'
        }},
        {'updateDimensionProperties': {
            'range': {'sheetId': data_gid, 'dimension': 'COLUMNS', 'startIndex': 3, 'endIndex': n},
            'properties': {'pixelSize': 120}, 'fields': 'pixelSize'
        }},

        # ── Data rows: soft text, no bold ─────────────────────────────────────
        {'repeatCell': {
            'range': {'sheetId': data_gid, 'startRowIndex': 1,
                      'startColumnIndex': 0, 'endColumnIndex': n},
            'cell': {'userEnteredFormat': {
                'textFormat': {'foregroundColor': TEXT, 'fontSize': 10, 'bold': False},
                'verticalAlignment': 'MIDDLE',
            }},
            'fields': 'userEnteredFormat(textFormat,verticalAlignment)'
        }},

        # ── Affiliate Name col: slightly bold for readability ─────────────────
        {'repeatCell': {
            'range': {'sheetId': data_gid, 'startRowIndex': 1,
                      'startColumnIndex': 2, 'endColumnIndex': 3},
            'cell': {'userEnteredFormat': {
                'textFormat': {'bold': True, 'foregroundColor': TEXT, 'fontSize': 10},
            }},
            'fields': 'userEnteredFormat.textFormat'
        }},

        # ── Center-align numeric columns ──────────────────────────────────────
        {'repeatCell': {
            'range': {'sheetId': data_gid, 'startRowIndex': 1,
                      'startColumnIndex': 3, 'endColumnIndex': n},
            'cell': {'userEnteredFormat': {'horizontalAlignment': 'CENTER'}},
            'fields': 'userEnteredFormat.horizontalAlignment'
        }},

        # ── Alternating row banding ───────────────────────────────────────────
        {'addBanding': {
            'bandedRange': {
                'range': {'sheetId': data_gid, 'startRowIndex': 1,
                          'startColumnIndex': 0, 'endColumnIndex': n},
                'rowProperties': {
                    'firstBandColor':  ROW1,
                    'secondBandColor': ROW2,
                }
            }
        }},

        # ── Data row height ───────────────────────────────────────────────────
        {'updateDimensionProperties': {
            'range': {'sheetId': data_gid, 'dimension': 'ROWS', 'startIndex': 1, 'endIndex': 50},
            'properties': {'pixelSize': 32}, 'fields': 'pixelSize'
        }},

        # ── Tab colour: soft slate to match header ────────────────────────────
        {'updateSheetProperties': {
            'properties': {
                'sheetId': data_gid,
                'tabColorStyle': {'rgbColor': rgb('#4A5568')},
            },
            'fields': 'tabColorStyle'
        }},
    ]

    sheets.spreadsheets().batchUpdate(
        spreadsheetId=SHEET_ID, body={'requests': fmt}
    ).execute()
    print('  Affiliate Data formatted ✅')

    # ── Raw Data tab: same soft header ────────────────────────────────────────
    if raw_gid:
        sheets.spreadsheets().batchUpdate(
            spreadsheetId=SHEET_ID,
            body={'requests': [
                {'repeatCell': {
                    'range': {'sheetId': raw_gid, 'startRowIndex': 0, 'endRowIndex': 1,
                              'startColumnIndex': 0, 'endColumnIndex': 80},
                    'cell': {'userEnteredFormat': {
                        'backgroundColor': HDR_BG,
                        'textFormat': {'bold': True, 'fontSize': 9,
                                       'foregroundColor': HDR_FG},
                        'horizontalAlignment': 'CENTER',
                    }},
                    'fields': 'userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)'
                }},
                {'updateSheetProperties': {
                    'properties': {
                        'sheetId': raw_gid,
                        'tabColorStyle': {'rgbColor': rgb('#718096')},
                    },
                    'fields': 'tabColorStyle'
                }},
            ]}
        ).execute()
        print('  Raw Data formatted ✅')


def get_sheets_client():
    creds = service_account.Credentials.from_service_account_file(
        SA_FILE, scopes=['https://www.googleapis.com/auth/spreadsheets']
    )
    return build('sheets', 'v4', credentials=creds)


if __name__ == '__main__':
    import warnings; warnings.filterwarnings('ignore')
    sheets = get_sheets_client()
    reformat(sheets)
    print(f'\nDone ✅  https://docs.google.com/spreadsheets/d/{SHEET_ID}/edit')
