"""
Account Tracker – Google Sheets Workbook Creator
================================================
Creates a fully configured Google Sheets workbook via the Google Sheets API v4
and Google Drive API.

Usage:
    python create_workbook.py --service-account path/to/service-account.json
                              [--share-with user@gmail.com]
                              [--anyone-link]

Requirements:
    pip install -r requirements.txt
"""

import argparse
import sys
import time
from typing import Any

from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# ---------------------------------------------------------------------------
# Auth helpers
# ---------------------------------------------------------------------------

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


def build_services(service_account_path: str):
    creds = service_account.Credentials.from_service_account_file(
        service_account_path, scopes=SCOPES
    )
    sheets = build("sheets", "v4", credentials=creds)
    drive = build("drive", "v3", credentials=creds)
    return sheets, drive


# ---------------------------------------------------------------------------
# Colour / style constants
# ---------------------------------------------------------------------------

HEADER_BG = {"red": 0x2D / 255, "green": 0x37 / 255, "blue": 0x48 / 255}  # #2D3748
WHITE = {"red": 1, "green": 1, "blue": 1}
INPUT_BG = {"red": 0xEB / 255, "green": 0xF4 / 255, "blue": 0xFF / 255}  # #EBF4FF
ALT_ROW_BG = {"red": 0xF7 / 255, "green": 0xFA / 255, "blue": 0xFC / 255}  # #F7FAFC
BLACK = {"red": 0, "green": 0, "blue": 0}
ARIAL = "Arial"

FIRMS = ["Apex Trader Funding", "Other"]
EVAL_STATUSES = [
    "Active (in eval)",
    "Passed \u2192 PA Active",
    "Blown (eval)",
    "Blown (PA)",
]
PAYOUT_STATUSES = ["Approved", "Denied", "Pending"]

# ---------------------------------------------------------------------------
# Low-level request helpers
# ---------------------------------------------------------------------------


def rgb(r: int, g: int, b: int) -> dict:
    return {"red": r / 255, "green": g / 255, "blue": b / 255}


def cell_format(
    bg=None,
    bold=False,
    font_size=10,
    fg=None,
    number_format_type=None,
    number_format_pattern=None,
    horizontal_alignment=None,
) -> dict:
    fmt: dict[str, Any] = {
        "textFormat": {
            "fontFamily": ARIAL,
            "fontSize": font_size,
            "bold": bold,
            "foregroundColor": fg or BLACK,
        }
    }
    if bg:
        fmt["backgroundColor"] = bg
    if number_format_type:
        fmt["numberFormat"] = {
            "type": number_format_type,
            "pattern": number_format_pattern or "",
        }
    if horizontal_alignment:
        fmt["horizontalAlignment"] = horizontal_alignment
    return fmt


def repeat_cell_req(sheet_id: int, start_row: int, end_row: int,
                    start_col: int, end_col: int, fmt: dict, fields: str) -> dict:
    return {
        "repeatCell": {
            "range": {
                "sheetId": sheet_id,
                "startRowIndex": start_row,
                "endRowIndex": end_row,
                "startColumnIndex": start_col,
                "endColumnIndex": end_col,
            },
            "cell": {"userEnteredFormat": fmt},
            "fields": f"userEnteredFormat({fields})",
        }
    }


def update_borders_req(sheet_id: int, start_row: int, end_row: int,
                       start_col: int, end_col: int) -> dict:
    thin = {"style": "SOLID", "width": 1, "color": {"red": 0.8, "green": 0.8, "blue": 0.8}}
    return {
        "updateBorders": {
            "range": {
                "sheetId": sheet_id,
                "startRowIndex": start_row,
                "endRowIndex": end_row,
                "startColumnIndex": start_col,
                "endColumnIndex": end_col,
            },
            "innerHorizontal": thin,
            "innerVertical": thin,
        }
    }


def freeze_req(sheet_id: int, rows: int = 1, cols: int = 0) -> dict:
    return {
        "updateSheetProperties": {
            "properties": {
                "sheetId": sheet_id,
                "gridProperties": {"frozenRowCount": rows, "frozenColumnCount": cols},
            },
            "fields": "gridProperties.frozenRowCount,gridProperties.frozenColumnCount",
        }
    }


def auto_resize_req(sheet_id: int, start_col: int, end_col: int) -> dict:
    return {
        "autoResizeDimensions": {
            "dimensions": {
                "sheetId": sheet_id,
                "dimension": "COLUMNS",
                "startIndex": start_col,
                "endIndex": end_col,
            }
        }
    }


def dropdown_validation_req(sheet_id: int, start_row: int, end_row: int,
                             col: int, values: list[str]) -> dict:
    return {
        "setDataValidation": {
            "range": {
                "sheetId": sheet_id,
                "startRowIndex": start_row,
                "endRowIndex": end_row,
                "startColumnIndex": col,
                "endColumnIndex": col + 1,
            },
            "rule": {
                "condition": {
                    "type": "ONE_OF_LIST",
                    "values": [{"userEnteredValue": v} for v in values],
                },
                "showCustomUi": True,
                "strict": True,
            },
        }
    }


def set_column_width_req(sheet_id: int, col: int, width_px: int) -> dict:
    return {
        "updateDimensionProperties": {
            "range": {
                "sheetId": sheet_id,
                "dimension": "COLUMNS",
                "startIndex": col,
                "endIndex": col + 1,
            },
            "properties": {"pixelSize": width_px},
            "fields": "pixelSize",
        }
    }


def hide_sheet_req(sheet_id: int) -> dict:
    return {
        "updateSheetProperties": {
            "properties": {"sheetId": sheet_id, "hidden": True},
            "fields": "hidden",
        }
    }


# ---------------------------------------------------------------------------
# Spreadsheet creation
# ---------------------------------------------------------------------------


def create_spreadsheet(sheets_service) -> tuple[str, dict[str, int]]:
    """Create the spreadsheet with 4 sheets; return (spreadsheet_id, sheet_ids)."""
    body = {
        "properties": {"title": "Account Tracker"},
        "sheets": [
            {"properties": {"title": "Eval Tracker", "index": 0}},
            {"properties": {"title": "Payout Ledger", "index": 1}},
            {"properties": {"title": "Dashboard", "index": 2}},
            {"properties": {"title": "_Staging", "index": 3}},
        ],
    }
    resp = sheets_service.spreadsheets().create(body=body).execute()
    sid = resp["spreadsheetId"]
    sheet_ids = {s["properties"]["title"]: s["properties"]["sheetId"]
                 for s in resp["sheets"]}
    print(f"Created spreadsheet: https://docs.google.com/spreadsheets/d/{sid}")
    return sid, sheet_ids


# ---------------------------------------------------------------------------
# Header data
# ---------------------------------------------------------------------------

EVAL_HEADERS = [
    "Firm", "Account ID", "Account Size ($)", "Eval Fee Paid ($)",
    "Date Purchased", "Activation Fee ($)", "Eval Status", "Date Passed",
    "PA Status", "No. of Payouts Taken", "Total Extracted ($)",
    "Total Fees Paid ($)", "Net P&L ($)", "Notes",
]

PAYOUT_HEADERS = [
    "Date Requested", "Firm", "Account ID", "Amount Requested ($)",
    "Status", "Amount Received ($)", "Date Landed in Bank", "Notes",
]

STAGING_HEADERS_EVAL = EVAL_HEADERS[:]
STAGING_HEADERS_PAYOUT = PAYOUT_HEADERS[:]


# ---------------------------------------------------------------------------
# Value writes
# ---------------------------------------------------------------------------


def write_values(sheets_service, spreadsheet_id: str, range_: str, values: list):
    sheets_service.spreadsheets().values().update(
        spreadsheetId=spreadsheet_id,
        range=range_,
        valueInputOption="USER_ENTERED",
        body={"values": values},
    ).execute()


def build_eval_row_formulas(row: int) -> list:
    r = row
    return [
        "",  # A – Firm (dropdown)
        "",  # B – Account ID
        "",  # C – Account Size
        "",  # D – Eval Fee Paid
        "",  # E – Date Purchased
        "",  # F – Activation Fee
        "",  # G – Eval Status (dropdown)
        "",  # H – Date Passed
        f'=IF(G{r}="Passed \u2192 PA Active","Active",IF(G{r}="Blown (PA)","Blown","N/A"))',  # I
        f"=COUNTIF('Payout Ledger'!C:C,B{r})",  # J
        f"=SUMIFS('Payout Ledger'!F:F,'Payout Ledger'!C:C,B{r},'Payout Ledger'!E:E,\"Approved\")",  # K
        f"=D{r}+F{r}",  # L
        f"=K{r}-L{r}",  # M
        "",  # N – Notes
    ]


def populate_eval_tracker(sheets_service, spreadsheet_id: str):
    # Header row
    write_values(sheets_service, spreadsheet_id, "Eval Tracker!A1",
                 [EVAL_HEADERS])
    # Formula rows 2–200
    formula_rows = [build_eval_row_formulas(r) for r in range(2, 201)]
    write_values(sheets_service, spreadsheet_id, "Eval Tracker!A2", formula_rows)


def populate_payout_ledger(sheets_service, spreadsheet_id: str):
    write_values(sheets_service, spreadsheet_id, "Payout Ledger!A1",
                 [PAYOUT_HEADERS])


def populate_dashboard(sheets_service, spreadsheet_id: str):
    values = [
        # Section: Eval Summary
        ["EVAL SUMMARY"],
        ["Total Evals", "=COUNTA('Eval Tracker'!B2:B1000)"],
        ["Passed", "=COUNTIF('Eval Tracker'!G2:G1000,\"Passed \u2192 PA Active\")+COUNTIF('Eval Tracker'!G2:G1000,\"Blown (PA)\")"],
        ["Blown in Eval", "=COUNTIF('Eval Tracker'!G2:G1000,\"Blown (eval)\")"],
        ["Pass Rate", "=IF(B3=0,0,B4/B3)"],
        ["Active in Eval", "=COUNTIF('Eval Tracker'!G2:G1000,\"Active (in eval)\")"],
        ["Active PAs", "=COUNTIF('Eval Tracker'!G2:G1000,\"Passed \u2192 PA Active\")"],
        [],
        # Section: Financial Summary
        ["FINANCIAL SUMMARY"],
        ["Total Fees Spent", "=SUM('Eval Tracker'!L2:L1000)"],
        ["Total Extracted", "=SUMIF('Payout Ledger'!E2:E1000,\"Approved\",'Payout Ledger'!F2:F1000)"],
        ["Pending Payouts", "=SUMIF('Payout Ledger'!E2:E1000,\"Pending\",'Payout Ledger'!D2:D1000)"],
        ["Net P&L", "=B11-B10"],
        [],
        # Section: Payout Summary
        ["PAYOUT SUMMARY"],
        ["Total Approved", "=COUNTIF('Payout Ledger'!E2:E1000,\"Approved\")"],
        ["Total Denied", "=COUNTIF('Payout Ledger'!E2:E1000,\"Denied\")"],
        ["Approval Rate", "=IF((B16+B17)=0,0,B16/(B16+B17))"],
        ["Last Payout Date", "=IFERROR(MAX('Payout Ledger'!G2:G1000),\"\")"],
    ]
    write_values(sheets_service, spreadsheet_id, "Dashboard!A1", values)


def populate_staging(sheets_service, spreadsheet_id: str):
    # Two header rows: row 1 = Eval Tracker columns, row 3 = Payout Ledger columns
    write_values(sheets_service, spreadsheet_id, "_Staging!A1",
                 [["--- EVAL TRACKER STAGING (paste rows below) ---"] + [""] * 13])
    write_values(sheets_service, spreadsheet_id, "_Staging!A2",
                 [STAGING_HEADERS_EVAL])
    write_values(sheets_service, spreadsheet_id, "_Staging!P1",
                 [["--- PAYOUT LEDGER STAGING (paste rows below) ---"] + [""] * 7])
    write_values(sheets_service, spreadsheet_id, "_Staging!P2",
                 [STAGING_HEADERS_PAYOUT])


# ---------------------------------------------------------------------------
# Formatting batch requests
# ---------------------------------------------------------------------------


def build_eval_format_requests(sheet_id: int) -> list:
    reqs = []

    # Whole sheet: Arial 10
    reqs.append(repeat_cell_req(sheet_id, 0, 1000, 0, 14,
                                cell_format(), "textFormat,backgroundColor"))

    # Header row
    reqs.append(repeat_cell_req(sheet_id, 0, 1, 0, 14,
                                cell_format(bg=HEADER_BG, bold=True, fg=WHITE),
                                "textFormat,backgroundColor"))
    reqs.append(freeze_req(sheet_id, rows=1))

    # Input columns (A,B,C,D,E,F,G,H,N) → indices 0,1,2,3,4,5,6,7,13
    input_cols = [0, 1, 2, 3, 4, 5, 6, 7, 13]
    for c in input_cols:
        reqs.append(repeat_cell_req(sheet_id, 1, 200, c, c + 1,
                                    cell_format(bg=INPUT_BG),
                                    "backgroundColor"))

    # Currency cols: C(2), D(3), F(5), K(10), L(11), M(12)
    currency_cols = [2, 3, 5, 10, 11, 12]
    for c in currency_cols:
        reqs.append(repeat_cell_req(sheet_id, 1, 200, c, c + 1,
                                    cell_format(number_format_type="CURRENCY",
                                                number_format_pattern='$#,##0.00'),
                                    "numberFormat"))

    # Date cols: E(4), H(7)
    date_cols = [4, 7]
    for c in date_cols:
        reqs.append(repeat_cell_req(sheet_id, 1, 200, c, c + 1,
                                    cell_format(number_format_type="DATE",
                                                number_format_pattern="DD/MM/YYYY"),
                                    "numberFormat"))

    # Alternating row shading rows 2–200 (even rows = ALT_ROW_BG)
    for r in range(2, 200, 2):  # even 1-indexed rows → odd 0-indexed
        reqs.append(repeat_cell_req(sheet_id, r, r + 1, 0, 14,
                                    cell_format(bg=ALT_ROW_BG),
                                    "backgroundColor"))

    # Auto-resize all columns
    reqs.append(auto_resize_req(sheet_id, 0, 14))

    return reqs


def build_payout_format_requests(sheet_id: int) -> list:
    reqs = []

    reqs.append(repeat_cell_req(sheet_id, 0, 1000, 0, 8,
                                cell_format(), "textFormat,backgroundColor"))

    reqs.append(repeat_cell_req(sheet_id, 0, 1, 0, 8,
                                cell_format(bg=HEADER_BG, bold=True, fg=WHITE),
                                "textFormat,backgroundColor"))
    reqs.append(freeze_req(sheet_id, rows=1))

    # All columns are input
    for c in range(8):
        reqs.append(repeat_cell_req(sheet_id, 1, 1000, c, c + 1,
                                    cell_format(bg=INPUT_BG), "backgroundColor"))

    # Currency: D(3), F(5)
    for c in [3, 5]:
        reqs.append(repeat_cell_req(sheet_id, 1, 1000, c, c + 1,
                                    cell_format(number_format_type="CURRENCY",
                                                number_format_pattern='$#,##0.00'),
                                    "numberFormat"))

    # Date: A(0), G(6)
    for c in [0, 6]:
        reqs.append(repeat_cell_req(sheet_id, 1, 1000, c, c + 1,
                                    cell_format(number_format_type="DATE",
                                                number_format_pattern="DD/MM/YYYY"),
                                    "numberFormat"))

    # Alternating rows
    for r in range(2, 1000, 2):
        reqs.append(repeat_cell_req(sheet_id, r, r + 1, 0, 8,
                                    cell_format(bg=ALT_ROW_BG), "backgroundColor"))

    reqs.append(auto_resize_req(sheet_id, 0, 8))

    return reqs


def build_dashboard_format_requests(sheet_id: int) -> list:
    reqs = []

    reqs.append(repeat_cell_req(sheet_id, 0, 50, 0, 3,
                                cell_format(), "textFormat,backgroundColor"))

    # Section header rows: row 0 (EVAL SUMMARY), row 8 (FINANCIAL SUMMARY), row 14 (PAYOUT SUMMARY)
    for r in [0, 8, 14]:
        reqs.append(repeat_cell_req(sheet_id, r, r + 1, 0, 3,
                                    cell_format(bg=HEADER_BG, bold=True, fg=WHITE,
                                                font_size=11),
                                    "textFormat,backgroundColor"))

    # Label column (A) bold
    reqs.append(repeat_cell_req(sheet_id, 1, 50, 0, 1,
                                cell_format(bold=True), "textFormat"))

    # Value column (B): right-align
    reqs.append(repeat_cell_req(sheet_id, 1, 50, 1, 2,
                                cell_format(horizontal_alignment="RIGHT"),
                                "horizontalAlignment"))

    # Pass Rate (row 4 = index 4), Approval Rate (row 17 = index 17) → %
    for r in [4, 17]:
        reqs.append(repeat_cell_req(sheet_id, r, r + 1, 1, 2,
                                    cell_format(number_format_type="PERCENT",
                                                number_format_pattern="0.00%"),
                                    "numberFormat"))

    # Currency rows: indices 9,10,11,12 (Financial Summary values)
    for r in [9, 10, 11, 12]:
        reqs.append(repeat_cell_req(sheet_id, r, r + 1, 1, 2,
                                    cell_format(number_format_type="CURRENCY",
                                                number_format_pattern='$#,##0.00'),
                                    "numberFormat"))

    # Last Payout Date (row 18 = index 18) → date
    reqs.append(repeat_cell_req(sheet_id, 18, 19, 1, 2,
                                cell_format(number_format_type="DATE",
                                            number_format_pattern="DD/MM/YYYY"),
                                "numberFormat"))

    reqs.append(auto_resize_req(sheet_id, 0, 3))

    # Set column B to minimum 160px for readability
    reqs.append(set_column_width_req(sheet_id, 1, 160))

    return reqs


def build_staging_format_requests(sheet_id: int) -> list:
    reqs = []
    reqs.append(repeat_cell_req(sheet_id, 0, 1, 0, 30,
                                cell_format(bg=HEADER_BG, bold=True, fg=WHITE),
                                "textFormat,backgroundColor"))
    reqs.append(repeat_cell_req(sheet_id, 1, 2, 0, 14,
                                cell_format(bg=INPUT_BG, bold=True),
                                "textFormat,backgroundColor"))
    reqs.append(repeat_cell_req(sheet_id, 1, 2, 15, 23,
                                cell_format(bg=INPUT_BG, bold=True),
                                "textFormat,backgroundColor"))
    return reqs


def build_data_validation_requests(sheet_ids: dict[str, int]) -> list:
    reqs = []
    et = sheet_ids["Eval Tracker"]
    pl = sheet_ids["Payout Ledger"]

    # Eval Tracker: Firm (col A=0), rows 2–200
    reqs.append(dropdown_validation_req(et, 1, 200, 0, FIRMS))
    # Eval Tracker: Eval Status (col G=6), rows 2–200
    reqs.append(dropdown_validation_req(et, 1, 200, 6, EVAL_STATUSES))

    # Payout Ledger: Firm (col B=1), rows 2–1000
    reqs.append(dropdown_validation_req(pl, 1, 1000, 1, FIRMS))
    # Payout Ledger: Status (col E=4), rows 2–1000
    reqs.append(dropdown_validation_req(pl, 1, 1000, 4, PAYOUT_STATUSES))

    return reqs


# ---------------------------------------------------------------------------
# Batch update helper (splits into chunks to avoid payload size limits)
# ---------------------------------------------------------------------------


def batch_update(sheets_service, spreadsheet_id: str, requests: list):
    chunk_size = 50
    for i in range(0, len(requests), chunk_size):
        chunk = requests[i: i + chunk_size]
        sheets_service.spreadsheets().batchUpdate(
            spreadsheetId=spreadsheet_id, body={"requests": chunk}
        ).execute()
        time.sleep(0.5)  # gentle rate-limit backoff


# ---------------------------------------------------------------------------
# Sharing
# ---------------------------------------------------------------------------


def share_anyone_link(drive_service, spreadsheet_id: str):
    drive_service.permissions().create(
        fileId=spreadsheet_id,
        body={"type": "anyone", "role": "writer"},
    ).execute()
    print("Shared: anyone with the link can edit.")


def share_with_email(drive_service, spreadsheet_id: str, email: str):
    drive_service.permissions().create(
        fileId=spreadsheet_id,
        body={"type": "user", "role": "writer", "emailAddress": email},
        sendNotificationEmail=True,
    ).execute()
    print(f"Shared with {email} (editor).")


# ---------------------------------------------------------------------------
# Main orchestration
# ---------------------------------------------------------------------------


def main():
    parser = argparse.ArgumentParser(description="Create Account Tracker workbook")
    parser.add_argument(
        "--service-account",
        required=True,
        help="Path to service account JSON key file",
    )
    parser.add_argument(
        "--share-with",
        default=None,
        help="Gmail address to share the sheet with (editor access)",
    )
    parser.add_argument(
        "--anyone-link",
        action="store_true",
        help="Make the sheet editable by anyone with the link",
    )
    args = parser.parse_args()

    print("Authenticating…")
    sheets_service, drive_service = build_services(args.service_account)

    # 1. Create spreadsheet
    print("Creating spreadsheet…")
    spreadsheet_id, sheet_ids = create_spreadsheet(sheets_service)

    # 2. Populate data / formulas
    print("Populating Eval Tracker…")
    populate_eval_tracker(sheets_service, spreadsheet_id)

    print("Populating Payout Ledger…")
    populate_payout_ledger(sheets_service, spreadsheet_id)

    print("Populating Dashboard…")
    populate_dashboard(sheets_service, spreadsheet_id)

    print("Populating _Staging…")
    populate_staging(sheets_service, spreadsheet_id)

    # 3. Formatting + validation
    print("Applying formatting…")
    format_requests: list = []
    format_requests.extend(build_eval_format_requests(sheet_ids["Eval Tracker"]))
    format_requests.extend(build_payout_format_requests(sheet_ids["Payout Ledger"]))
    format_requests.extend(build_dashboard_format_requests(sheet_ids["Dashboard"]))
    format_requests.extend(build_staging_format_requests(sheet_ids["_Staging"]))
    format_requests.extend(build_data_validation_requests(sheet_ids))

    # Hide _Staging
    format_requests.append(hide_sheet_req(sheet_ids["_Staging"]))

    batch_update(sheets_service, spreadsheet_id, format_requests)

    # 4. Sharing
    if args.anyone_link:
        share_anyone_link(drive_service, spreadsheet_id)
    elif args.share_with:
        share_with_email(drive_service, spreadsheet_id, args.share_with)
    else:
        print(
            "\nNote: sheet is private. Re-run with --anyone-link or "
            "--share-with <email> to share it."
        )

    url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit"
    print(f"\nDone! Spreadsheet URL:\n  {url}")
    print(
        "\nIMPORTANT — Apps Script step (manual):\n"
        "  1. Open the spreadsheet.\n"
        "  2. Go to Extensions → Apps Script.\n"
        "  3. Delete any placeholder code, then paste the contents of\n"
        "     'import_buttons.gs' into the editor.\n"
        "  4. Save (Ctrl+S), close the editor.\n"
        "  5. Reload the spreadsheet — two Import buttons will appear on Dashboard.\n"
        "  Note: Google's Apps Script API requires a GCP project with OAuth consent\n"
        "        configured to inject scripts programmatically. The manual paste\n"
        "        method is simpler and works without extra GCP setup."
    )


if __name__ == "__main__":
    try:
        main()
    except HttpError as e:
        print(f"Google API error: {e}", file=sys.stderr)
        sys.exit(1)
