import csv
import random
import subprocess
import sys
from datetime import datetime, timedelta
from pathlib import Path

from faker import Faker
from langchain_core.tools import tool
from tenacity import retry, stop_after_attempt, wait_exponential

from agent.config import GOOGLE_APPLICATION_CREDENTIALS, GOOGLE_USER_EMAIL, OUTPUT_DIR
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


@tool
def build_excel_workbook(csv_path: str) -> dict:
    """Build a Microsoft Excel (.xlsx) workbook from an existing CSV file and open it in Excel.

    Reads the CSV at csv_path, writes a formatted .xlsx workbook next to it,
    and (best-effort, macOS only) launches Microsoft Excel with that workbook
    open. Use this after generate_employee_csv, passing the csv_path it returned.

    Returns a dict with status ("success" or "error"), and on success the
    xlsx_path and row count.
    """
    log = get_logger("build_excel_workbook")
    log.info(f"Building Excel workbook from {csv_path}")
    try:
        csv_p = Path(csv_path)
        if not csv_p.exists():
            raise FileNotFoundError(f"CSV file not found: {csv_path}")

        xlsx_path = csv_p.with_suffix(".xlsx")
        row_count = _write_xlsx(csv_p, xlsx_path)
        log.info(f"Workbook written to {xlsx_path}")

        if sys.platform == "darwin":
            try:
                subprocess.run(
                    ["open", "-a", "Microsoft Excel", str(xlsx_path)],
                    check=True,
                    timeout=15,
                )
                log.info("Launched Microsoft Excel with the workbook open")
            except Exception as open_exc:
                log.warning(f"Workbook saved, but could not auto-launch Excel: {open_exc}")

        return {"status": "success", "xlsx_path": str(xlsx_path), "rows": row_count}
    except Exception as exc:
        log.error(f"Failed to build Excel workbook: {exc}")
        return {"status": "error", "detail": str(exc)}


@retry(stop=stop_after_attempt(3), wait=wait_exponential(multiplier=1, min=2, max=10))
def _create_and_populate_sheet(csv_path: Path, title: str) -> dict:
    from google.oauth2.service_account import Credentials
    from googleapiclient.discovery import build

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_file(GOOGLE_APPLICATION_CREDENTIALS, scopes=scopes)

    sheets_service = build("sheets", "v4", credentials=creds)
    drive_service = build("drive", "v3", credentials=creds)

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

    if GOOGLE_USER_EMAIL:
        drive_service.permissions().create(
            fileId=spreadsheet_id,
            body={"type": "user", "role": "writer", "emailAddress": GOOGLE_USER_EMAIL},
            fields="id",
            sendNotificationEmail=False,
        ).execute()

    return {"spreadsheet_url": spreadsheet_url, "rows": len(values) - 1}


@tool
def import_to_google_sheet(csv_path: str, title: str = "Employee Data") -> dict:
    """Create a new Google Sheet and import the data from a CSV file into it.

    Authenticates with a Google service account, creates a brand new
    spreadsheet titled `title`, writes all rows from the CSV (header +
    data) into it, and shares it with the configured user email so it
    appears in their Google Drive. Use this after generate_employee_csv,
    passing the csv_path it returned.

    Returns a dict with status ("success" or "error"), and on success the
    spreadsheet_url and row count.
    """
    log = get_logger("import_to_google_sheet")
    log.info(f"Importing {csv_path} into a new Google Sheet titled '{title}'")
    try:
        csv_p = Path(csv_path)
        if not csv_p.exists():
            raise FileNotFoundError(f"CSV file not found: {csv_path}")
        if not Path(GOOGLE_APPLICATION_CREDENTIALS).exists():
            raise FileNotFoundError(
                f"Google service account credentials not found at {GOOGLE_APPLICATION_CREDENTIALS}"
            )

        result = _create_and_populate_sheet(csv_p, title)
        log.info(f"Google Sheet created: {result['spreadsheet_url']}")
        return {"status": "success", **result}
    except Exception as exc:
        log.error(f"Failed to import into Google Sheets: {exc}")
        return {"status": "error", "detail": str(exc)}
