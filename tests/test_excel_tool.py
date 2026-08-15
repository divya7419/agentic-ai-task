from openpyxl import load_workbook

from agent.tools import build_excel_workbook, generate_employee_csv


def test_build_excel_workbook_from_csv(tmp_path, monkeypatch):
    monkeypatch.setattr("agent.tools.OUTPUT_DIR", tmp_path)
    monkeypatch.setattr("agent.tools.sys.platform", "linux")  # skip launching Excel in CI

    csv_result = generate_employee_csv.invoke({"num_rows": 20})
    assert csv_result["status"] == "success"

    xlsx_result = build_excel_workbook.invoke({"csv_path": csv_result["csv_path"]})

    assert xlsx_result["status"] == "success"
    assert xlsx_result["rows"] == 20

    wb = load_workbook(xlsx_result["xlsx_path"])
    ws = wb.active
    assert ws.max_row == 21  # header + 20 rows
    assert ws["A1"].value == "Employee ID"


def test_build_excel_workbook_missing_csv(tmp_path, monkeypatch):
    monkeypatch.setattr("agent.tools.OUTPUT_DIR", tmp_path)

    result = build_excel_workbook.invoke({"csv_path": str(tmp_path / "does_not_exist.csv")})

    assert result["status"] == "error"
    assert "not found" in result["detail"].lower()


def test_build_excel_workbook_uses_com_automation_on_windows(tmp_path, monkeypatch):
    monkeypatch.setattr("agent.tools.OUTPUT_DIR", tmp_path)
    monkeypatch.setattr("agent.tools.sys.platform", "win32")

    csv_result = generate_employee_csv.invoke({"num_rows": 20})
    monkeypatch.setattr("agent.tools._import_via_excel_com", lambda csv_p, xlsx_p, log: 20)

    result = build_excel_workbook.invoke({"csv_path": csv_result["csv_path"]})

    assert result["status"] == "success"
    assert result["rows"] == 20
    assert result["excel_launched"] is True


def test_build_excel_workbook_falls_back_when_com_fails(tmp_path, monkeypatch):
    monkeypatch.setattr("agent.tools.OUTPUT_DIR", tmp_path)
    monkeypatch.setattr("agent.tools.sys.platform", "win32")

    csv_result = generate_employee_csv.invoke({"num_rows": 20})

    def boom(*_args, **_kwargs):
        raise RuntimeError("Excel is not installed")

    monkeypatch.setattr("agent.tools._import_via_excel_com", boom)

    result = build_excel_workbook.invoke({"csv_path": csv_result["csv_path"]})

    assert result["status"] == "success"
    assert result["excel_launched"] is False
    assert result["rows"] == 20
