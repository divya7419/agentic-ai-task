from unittest.mock import MagicMock, patch

from agent.tools import import_to_google_sheet


def _fake_csv(tmp_path):
    csv_path = tmp_path / "employees.csv"
    csv_path.write_text("Employee ID,Name\nEMP001,John Smith\nEMP002,Alice Brown\n")
    return csv_path


def test_import_to_google_sheet_success(tmp_path, monkeypatch):
    creds_file = tmp_path / "service_account.json"
    creds_file.write_text("{}")
    monkeypatch.setattr("agent.tools.GOOGLE_APPLICATION_CREDENTIALS", str(creds_file))
    monkeypatch.setattr("agent.tools.GOOGLE_USER_EMAIL", "user@example.com")

    csv_path = _fake_csv(tmp_path)

    mock_sheets_service = MagicMock()
    mock_sheets_service.spreadsheets().create().execute.return_value = {
        "spreadsheetId": "abc123",
        "spreadsheetUrl": "https://docs.google.com/spreadsheets/d/abc123",
    }
    mock_drive_service = MagicMock()

    def fake_build(service_name, version, credentials):
        return mock_sheets_service if service_name == "sheets" else mock_drive_service

    with (
        patch("google.oauth2.service_account.Credentials.from_service_account_file", return_value=MagicMock()),
        patch("googleapiclient.discovery.build", side_effect=fake_build),
    ):
        result = import_to_google_sheet.invoke({"csv_path": str(csv_path), "title": "Employee Data"})

    assert result["status"] == "success"
    assert result["spreadsheet_url"] == "https://docs.google.com/spreadsheets/d/abc123"
    assert result["rows"] == 2

    mock_sheets_service.spreadsheets().create.assert_any_call(
        body={"properties": {"title": "Employee Data"}}, fields="spreadsheetId,spreadsheetUrl"
    )
    mock_sheets_service.spreadsheets().values().update.assert_called_once()
    mock_drive_service.permissions().create.assert_called_once()


def test_import_to_google_sheet_missing_credentials(tmp_path, monkeypatch):
    monkeypatch.setattr("agent.tools.GOOGLE_APPLICATION_CREDENTIALS", str(tmp_path / "missing.json"))

    csv_path = _fake_csv(tmp_path)

    result = import_to_google_sheet.invoke({"csv_path": str(csv_path)})

    assert result["status"] == "error"
    assert "credentials" in result["detail"].lower()


def test_import_to_google_sheet_missing_csv(tmp_path, monkeypatch):
    creds_file = tmp_path / "service_account.json"
    creds_file.write_text("{}")
    monkeypatch.setattr("agent.tools.GOOGLE_APPLICATION_CREDENTIALS", str(creds_file))

    result = import_to_google_sheet.invoke({"csv_path": str(tmp_path / "nope.csv")})

    assert result["status"] == "error"
    assert "not found" in result["detail"].lower()
