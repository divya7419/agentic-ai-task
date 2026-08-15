from unittest.mock import MagicMock, patch

from agent.tools import import_to_google_sheet


def _fake_csv(tmp_path):
    csv_path = tmp_path / "employees.csv"
    csv_path.write_text("Employee ID,Name\nEMP001,John Smith\nEMP002,Alice Brown\n")
    return csv_path


def test_import_to_google_sheet_success(tmp_path, monkeypatch):
    token_file = tmp_path / "token.json"
    token_file.write_text("{}")
    monkeypatch.setattr("agent.tools.GOOGLE_TOKEN_FILE", str(token_file))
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
        patch("agent.tools._get_google_credentials", return_value=MagicMock()),
        patch("googleapiclient.discovery.build", side_effect=fake_build),
        patch("agent.tools.webbrowser.open") as mock_browser_open,
    ):
        result = import_to_google_sheet.invoke({"csv_path": str(csv_path), "title": "Employee Data"})

    mock_browser_open.assert_called_once_with("https://docs.google.com/spreadsheets/d/abc123")

    assert result["status"] == "success"
    assert result["spreadsheet_url"] == "https://docs.google.com/spreadsheets/d/abc123"
    assert result["rows"] == 2
    assert "spreadsheet_id" not in result  # internal detail, shouldn't leak into the report

    mock_sheets_service.spreadsheets().create.assert_any_call(
        body={"properties": {"title": "Employee Data"}}, fields="spreadsheetId,spreadsheetUrl"
    )
    mock_sheets_service.spreadsheets().values().update.assert_called_once()
    mock_drive_service.permissions().create.assert_called_once()


def test_import_to_google_sheet_missing_credentials(tmp_path, monkeypatch):
    monkeypatch.setattr("agent.tools.GOOGLE_TOKEN_FILE", str(tmp_path / "missing_token.json"))
    monkeypatch.setattr("agent.tools.GOOGLE_OAUTH_CLIENT_SECRET_FILE", str(tmp_path / "missing_client.json"))

    csv_path = _fake_csv(tmp_path)

    result = import_to_google_sheet.invoke({"csv_path": str(csv_path)})

    assert result["status"] == "error"
    assert "oauth client secret" in result["detail"].lower()


def test_import_to_google_sheet_missing_csv(tmp_path, monkeypatch):
    token_file = tmp_path / "token.json"
    token_file.write_text("{}")
    monkeypatch.setattr("agent.tools.GOOGLE_TOKEN_FILE", str(token_file))

    result = import_to_google_sheet.invoke({"csv_path": str(tmp_path / "nope.csv")})

    assert result["status"] == "error"
    assert "not found" in result["detail"].lower()
