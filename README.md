# Employee Data Agent

An autonomous agent (LangChain + DeepSeek) that takes one natural-language instruction
and completes a real-world multi-tool workflow: generate sample employee data, build an
Excel workbook from it, and import the same data into a brand-new Google Sheet — reporting
success/failure for each step, with no manual steps in between.

## How it works

- `agent/tools.py` — three LangChain tools the agent can call:
  - `generate_employee_csv` — writes a CSV with 20+ rows of realistic employee data
    (Employee ID, Name, Department, Email, Salary, Job Title, Hire Date).
  - `build_excel_workbook` — reads a CSV, writes a formatted `.xlsx` workbook, and
    (on macOS, best-effort) launches Microsoft Excel with it open.
  - `import_to_google_sheet` — authenticates with a Google service account, creates a new
    Google Sheet, writes the CSV data into it, and shares it with your Google account.
- `agent/agent_executor.py` — wires a DeepSeek chat model (via LangChain's OpenAI-compatible
  client) and the tools above into a `langchain.agents.AgentExecutor`. The agent decides
  which tools to call and in what order based on the instruction and each tool's docstring —
  nothing is a hardcoded linear script. It keeps conversation memory
  (`ConversationBufferMemory`) and streams progress via a callback handler.
- `main.py` — CLI entrypoint. Runs the agent on your instruction, then prints a
  deterministic per-step PASS/FAIL report built directly from each tool's structured
  return value (independent of what the LLM says in its summary).

Every tool catches its own errors and returns `{"status": "success"|"error", ...}` instead
of raising, so one failing step (e.g. missing Google credentials) doesn't stop the CSV/Excel
steps from completing and being reported.

## Setup

1. **Install dependencies**
   ```bash
   python -m venv venv && source venv/bin/activate
   pip install -r requirements.txt
   ```

2. **Configure environment**
   ```bash
   cp .env.example .env
   ```
   Edit `.env`:
   - `DEEPSEEK_API_KEY` — your DeepSeek API key.
   - `DEEPSEEK_MODEL` — the exact DeepSeek model id you want (defaults to `deepseek-chat`;
     set this to your "v4 flash" model's id per DeepSeek's docs).
   - `GOOGLE_USER_EMAIL` — the Google account the generated Sheet should be shared with.

3. **Google Sheets service account**
   - In Google Cloud Console: create a project, enable the **Google Sheets API** and
     **Google Drive API**.
   - Create a Service Account, add a JSON key, download it as `service_account.json` in the
     project root (already gitignored).
   - `GOOGLE_APPLICATION_CREDENTIALS` in `.env` should point at this file (default
     `./service_account.json` is fine if left in the project root).
   - No manual OAuth login is needed — the agent authenticates as the service account and
     shares each created sheet with `GOOGLE_USER_EMAIL` automatically.

4. **Microsoft Excel** must be installed locally for the auto-launch step (macOS only). If
   it isn't installed, the workbook is still generated — the launch step just logs a warning.

## Running the agent

```bash
python main.py "Create a sample employee CSV and import it into Excel and Google Sheets."
```

If you omit the prompt, it defaults to the sentence above. Any single natural-language
instruction describing the same workflow works, e.g.:

```bash
python main.py "Generate 25 fake employees and get them into both a spreadsheet on my Mac and Google Sheets."
```

Example console output:

```
Instruction: Create a sample employee CSV and import it into Excel and Google Sheets.

09:14:02 | INFO    | agent   | -> starting generate_employee_csv({"num_rows": 20})
09:14:02 | INFO    | agent   | <- finished: {'status': 'success', 'csv_path': '.../employees_20260814_091402.csv', 'rows': 20}
09:14:02 | INFO    | agent   | -> starting build_excel_workbook({"csv_path": "..."})
09:14:03 | INFO    | agent   | <- finished: {'status': 'success', 'xlsx_path': '.../employees_20260814_091402.xlsx', 'rows': 20}
09:14:03 | INFO    | agent   | -> starting import_to_google_sheet({"csv_path": "..."})
09:14:05 | INFO    | agent   | <- finished: {'status': 'success', 'spreadsheet_url': 'https://docs.google.com/spreadsheets/d/...', 'rows': 20}

=== Agent Summary ===
All three steps completed successfully: generated 20 rows of employee data, saved and
opened an Excel workbook, and created a Google Sheet at <url>.

=== Step Report ===
[PASS] Generate employee CSV: {'status': 'success', 'csv_path': '...', 'rows': 20}
[PASS] Build & open Excel workbook: {'status': 'success', 'xlsx_path': '...', 'rows': 20}
[PASS] Import into Google Sheets: {'status': 'success', 'spreadsheet_url': '...', 'rows': 20}
====================
```

## Tests

```bash
pytest tests/ -v
```

All tests run offline — the Google Sheets test mocks the Google API client, so no network
calls or real credentials are needed to run the suite.

## Configuration (bonus: configurable tools)

All behavior-affecting values are environment variables (see `.env.example`):
`DEEPSEEK_MODEL`, `DEEPSEEK_BASE_URL`, `OUTPUT_DIR`, `LOG_JSON`, `GOOGLE_USER_EMAIL`,
`GOOGLE_APPLICATION_CREDENTIALS`. Row count is also an LLM-exposed tool parameter — ask
for "40 employees" and the agent will pass `num_rows=40`.

## Notes on LangChain version

`requirements.txt` pins `langchain<0.4` deliberately: LangChain 1.x replaced the classic
`AgentExecutor` / `create_tool_calling_agent` API with a LangGraph-based `create_agent`.
Since this project intentionally avoids LangGraph, it uses LangChain's 0.3.x classic agent
API instead.

## Notes / scope

- Kept intentionally simple per requirements: no Docker, no MCP server, no FastAPI layer,
  no ODS export. These would be straightforward additions on top of the existing tool
  functions if needed later.
- Retry logic (`tenacity`) wraps the file-write and Google API steps; structured logging is
  available in JSON via `LOG_JSON=1`.
