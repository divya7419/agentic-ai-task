import csv

from agent.tools import CSV_HEADERS, generate_employee_csv


def test_generate_employee_csv_creates_valid_file(tmp_path, monkeypatch):
    monkeypatch.setattr("agent.tools.OUTPUT_DIR", tmp_path)

    result = generate_employee_csv.invoke({"num_rows": 20})

    assert result["status"] == "success"
    assert result["rows"] == 20

    csv_path = result["csv_path"]
    with open(csv_path, newline="") as f:
        reader = csv.reader(f)
        rows = list(reader)

    assert rows[0] == CSV_HEADERS
    assert len(rows) - 1 == 20
    for row in rows[1:]:
        assert row[0].startswith("EMP")
        assert "@" in row[3]
        assert int(row[4]) > 0


def test_generate_employee_csv_enforces_minimum_rows(tmp_path, monkeypatch):
    monkeypatch.setattr("agent.tools.OUTPUT_DIR", tmp_path)

    result = generate_employee_csv.invoke({"num_rows": 5})

    assert result["status"] == "success"
    assert result["rows"] == 20
