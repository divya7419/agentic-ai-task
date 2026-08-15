import csv
import random
import subprocess
import sys
import webbrowser
from datetime import datetime, timedelta
from pathlib import Path

from faker import Faker
from langchain_core.tools import tool
from tenacity import retry, stop_after_attempt, wait_exponential, wait_fixed

from agent.config import GOOGLE_OAUTH_CLIENT_SECRET_FILE, GOOGLE_TOKEN_FILE, GOOGLE_USER_EMAIL, OUTPUT_DIR
from agent.logging_setup import get_logger

fake = Faker()

DEPARTMENTS = ["Sales", "HR", "Engineering", "Marketing", "Finance", "Operations", "Support"]
TITLES = {
    "Sales": "Sales Executive",
    "HR": "HR Specialist",
    "Engineering": "Software Engineer",
    "Marketing": "Marketing Coordinator",
    "Finance": "Financial Analyst",
    "Operations": "Operations Manager",
    "Support": "Support Agent",
}
CSV_HEADERS = ["Employee ID", "Name", "Department", "Email", "Salary", "Job Title", "Hire Date"]


@retry(stop=stop_after_attempt(2), wait=wait_exponential(multiplier=1, min=1, max=4))
def _write_csv(path: Path, rows: list[list]) -> None:
    with open(path, "w", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(CSV_HEADERS)
        writer.writerows(rows)


@tool
def generate_employee_csv(num_rows: int = 20) -> dict:
    """Generate a CSV file with realistic sample employee data.

    Creates at least `num_rows` rows with columns: Employee ID, Name,
    Department, Email, Salary, Job Title, Hire Date. Use this as the first
    step of any workflow that needs sample employee data.

    Returns a dict with status ("success" or "error"), and on success the
    csv_path and row count.
    """
    log = get_logger("generate_employee_csv")
    log.info(f"Generating employee CSV with {num_rows} rows")
    try:
        num_rows = max(num_rows, 20)
        rows = []
        for i in range(1, num_rows + 1):
            dept = random.choice(DEPARTMENTS)
            name = fake.name()
            email = f"{name.lower().replace(' ', '.')}@example.com"
            salary = random.randint(45000, 130000)
            hire_date = (datetime.now() - timedelta(days=random.randint(30, 3650))).strftime("%Y-%m-%d")
            rows.append([f"EMP{i:03d}", name, dept, email, salary, TITLES[dept], hire_date])

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        csv_path = OUTPUT_DIR / f"employees_{timestamp}.csv"
        _write_csv(csv_path, rows)

        log.info(f"CSV written to {csv_path}")
        return {"status": "success", "csv_path": str(csv_path), "rows": num_rows}
    except Exception as exc:
        log.error(f"Failed to generate CSV: {exc}")
        return {"status": "error", "detail": str(exc)}


@retry(stop=stop_after_attempt(2), wait=wait_exponential(multiplier=1, min=1, max=4))
def _write_xlsx(csv_path: Path, xlsx_path: Path) -> int:
    import pandas as pd
    from openpyxl.styles import Font

    df = pd.read_csv(csv_path)
    df.to_excel(xlsx_path, index=False, engine="openpyxl")

    from openpyxl import load_workbook

    wb = load_workbook(xlsx_path)
    ws = wb.active
    for cell in ws[1]:
        cell.font = Font(bold=True)
    wb.save(xlsx_path)
    return len(df)


@retry(stop=stop_after_attempt(2), wait=wait_fixed(1.5), reraise=True)
def _import_via_excel_com(csv_path: Path, xlsx_path: Path, log) -> int:
    """Launch real Microsoft Excel via COM, open/import the CSV into it, and save as .xlsx."""
    import win32com.client as win32

    # Late-bound DispatchEx (not gencache.EnsureDispatch, not plain Dispatch):
    # - EnsureDispatch needs a generated type-library cache, which can go stale/corrupted.
    # - Plain Dispatch can attach to an already-running Excel instance via the ROT; if a
    #   prior run's instance is still open with other workbooks, piling another Open/SaveAs
    #   into it gets unstable (observed as sporadic OLE errors on SaveAs).
    # DispatchEx always creates a fresh, independent Excel process, avoiding both issues.
    # We only use raw format codes below, so no generated constants are needed either.
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = True
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(csv_path))
        log.info("Microsoft Excel launched and CSV imported")
        # ActiveSheet, not Sheets(1): under late-bound dynamic dispatch, calling the Sheets
        # collection as Sheets(1) doesn't reliably resolve to an invoked Worksheet object
        # (observed as spurious OLE errors on later calls); ActiveSheet is a plain property
        # and avoids that indexing entirely.
        ws = wb.ActiveSheet
        row_count = ws.UsedRange.Rows.Count - 1
        # .Item(1), not Rows(1): calling a collection directly as Rows(1) relies on dynamic
        # dispatch correctly guessing the default member, which isn't reliable here either
        # (same class of issue as Sheets(1) above) — .Item(1) is an explicit named method.
        ws.Rows.Item(1).Font.Bold = True
        ws.Columns.AutoFit()

        if xlsx_path.exists():
            xlsx_path.unlink()
        xl_open_xml_workbook = 51  # .xlsx format code
        wb.SaveAs(str(xlsx_path), FileFormat=xl_open_xml_workbook)
        log.info(f"Workbook saved as {xlsx_path}")
        excel.DisplayAlerts = True
        return row_count
    except Exception:
        # Don't leave a broken/half-open Excel process behind to destabilize the retry
        # (or the next run) — close this failed instance before propagating/retrying.
        try:
            excel.Quit()
        except Exception:
            pass
        raise


@tool
def build_excel_workbook(csv_path: str) -> dict:
    """Open Microsoft Excel, import the CSV data into it, and save it as an .xlsx workbook.

    On Windows this launches the real Microsoft Excel application via COM
    automation (a visible Excel window opens), imports the CSV directly into
    a new workbook, and saves it as .xlsx next to the CSV. On macOS it writes
    the .xlsx headlessly then best-effort launches Excel with it open. If
    Excel/COM isn't available (e.g. not installed, or running headless), it
    falls back to writing the .xlsx with openpyxl so the workflow still
    completes end-to-end. Use this after generate_employee_csv, passing the
    csv_path it returned.

    Returns a dict with status ("success" or "error"), and on success the
    xlsx_path, row count, and whether Excel was actually launched.
    """
    log = get_logger("build_excel_workbook")
    log.info(f"Building Excel workbook from {csv_path}")
    try:
        csv_p = Path(csv_path)
        if not csv_p.exists():
            raise FileNotFoundError(f"CSV file not found: {csv_path}")

        xlsx_path = csv_p.with_suffix(".xlsx")
        excel_launched = False

        if sys.platform == "win32":
            try:
                row_count = _import_via_excel_com(csv_p, xlsx_path, log)
                excel_launched = True
            except Exception as com_exc:
                log.warning(
                    f"Excel COM automation failed ({com_exc}); falling back to headless .xlsx generation"
                )
                row_count = _write_xlsx(csv_p, xlsx_path)
        else:
            row_count = _write_xlsx(csv_p, xlsx_path)
            log.info(f"Workbook written to {xlsx_path}")
            if sys.platform == "darwin":
                try:
                    subprocess.run(
                        ["open", "-a", "Microsoft Excel", str(xlsx_path)],
                        check=True,
                        timeout=15,
                    )
                    excel_launched = True
                    log.info("Launched Microsoft Excel with the workbook open")
                except Exception as open_exc:
                    log.warning(f"Workbook saved, but could not auto-launch Excel: {open_exc}")

        return {
            "status": "success",
            "xlsx_path": str(xlsx_path),
            "rows": row_count,
            "excel_launched": excel_launched,
        }
    except Exception as exc:
        log.error(f"Failed to build Excel workbook: {exc}")
        return {"status": "error", "detail": str(exc)}


GOOGLE_SHEETS_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.file",
]


def _get_google_credentials():
    """OAuth Desktop-app user credentials, cached in GOOGLE_TOKEN_FILE after the first run.

    A service account can't be used here: personal (non-Workspace) Google accounts give
    service accounts zero Drive storage quota, so a service account can never actually
    create a Sheet there (confirmed: it fails with a 403 permission error on creation). A
    real user credential is the only way to create a file that lands in the user's own
    Drive. The first run opens a browser for one-time consent; every run after that reuses
    the cached refresh token with no browser interaction.
    """
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials as UserCredentials
    from google_auth_oauthlib.flow import InstalledAppFlow

    token_path = Path(GOOGLE_TOKEN_FILE)
    creds = None
    if token_path.exists():
        creds = UserCredentials.from_authorized_user_file(str(token_path), GOOGLE_SHEETS_SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not Path(GOOGLE_OAUTH_CLIENT_SECRET_FILE).exists():
                raise FileNotFoundError(
                    f"Google OAuth client secret not found at {GOOGLE_OAUTH_CLIENT_SECRET_FILE}"
                )
            flow = InstalledAppFlow.from_client_secrets_file(GOOGLE_OAUTH_CLIENT_SECRET_FILE, GOOGLE_SHEETS_SCOPES)
            creds = flow.run_local_server(port=0)
        token_path.write_text(creds.to_json())

    return creds


@retry(stop=stop_after_attempt(3), wait=wait_exponential(multiplier=1, min=2, max=10))
def _create_and_populate_sheet(csv_path: Path, title: str) -> dict:
    from googleapiclient.discovery import build

    creds = _get_google_credentials()
    sheets_service = build("sheets", "v4", credentials=creds)

    with open(csv_path, newline="") as f:
        reader = csv.reader(f)
        values = list(reader)

    spreadsheet = (
        sheets_service.spreadsheets()
        .create(body={"properties": {"title": title}}, fields="spreadsheetId,spreadsheetUrl")
        .execute()
    )
    spreadsheet_id = spreadsheet["spreadsheetId"]
    spreadsheet_url = spreadsheet["spreadsheetUrl"]

    sheets_service.spreadsheets().values().update(
        spreadsheetId=spreadsheet_id,
        range="A1",
        valueInputOption="USER_ENTERED",
        body={"values": values},
    ).execute()

    return {"spreadsheet_id": spreadsheet_id, "spreadsheet_url": spreadsheet_url, "rows": len(values) - 1}


@tool
def import_to_google_sheet(csv_path: str, title: str = "Employee Data") -> dict:
    """Create a new Google Sheet and import the data from a CSV file into it.

    Authenticates with Google (a service account, or a personal-account OAuth
    credential file), creates a brand new spreadsheet titled `title`, and
    writes all rows from the CSV (header + data) into it. Use this after
    generate_employee_csv, passing the csv_path it returned.

    Returns a dict with status ("success" or "error"), and on success the
    spreadsheet_url and row count.
    """
    log = get_logger("import_to_google_sheet")
    log.info(f"Importing {csv_path} into a new Google Sheet titled '{title}'")
    try:
        csv_p = Path(csv_path)
        if not csv_p.exists():
            raise FileNotFoundError(f"CSV file not found: {csv_path}")
        if not Path(GOOGLE_TOKEN_FILE).exists() and not Path(GOOGLE_OAUTH_CLIENT_SECRET_FILE).exists():
            raise FileNotFoundError(
                f"Google OAuth client secret not found at {GOOGLE_OAUTH_CLIENT_SECRET_FILE}"
            )

        result = _create_and_populate_sheet(csv_p, title)
        log.info(f"Google Sheet created: {result['spreadsheet_url']}")

        # Sharing/opening are best-effort: the sheet is already created and populated at
        # this point, so a failure here shouldn't flip the whole step to "error".
        if GOOGLE_USER_EMAIL:
            try:
                _share_sheet(result["spreadsheet_id"], GOOGLE_USER_EMAIL)
                log.info(f"Shared the sheet with {GOOGLE_USER_EMAIL}")
            except Exception as share_exc:
                log.warning(f"Sheet created, but could not share it: {share_exc}")
        try:
            webbrowser.open(result["spreadsheet_url"])
            log.info("Opened the Google Sheet in your default browser")
        except Exception as browser_exc:
            log.warning(f"Sheet created, but could not auto-open browser: {browser_exc}")

        result.pop("spreadsheet_id", None)
        return {"status": "success", **result}
    except Exception as exc:
        log.error(f"Failed to import into Google Sheets: {exc}")
        return {"status": "error", "detail": str(exc)}


def _share_sheet(spreadsheet_id: str, email: str) -> None:
    from googleapiclient.discovery import build
    from googleapiclient.errors import HttpError

    creds = _get_google_credentials()
    drive_service = build("drive", "v3", credentials=creds)
    try:
        drive_service.permissions().create(
            fileId=spreadsheet_id,
            body={"type": "user", "role": "writer", "emailAddress": email},
            fields="id",
            sendNotificationEmail=False,
        ).execute()
    except HttpError as exc:
        # Sharing a file with its own owner (e.g. GOOGLE_USER_EMAIL == the authenticated
        # personal account) is a no-op that Google's API rejects — that's fine, not an error.
        if exc.resp.status == 400:
            return
        raise
