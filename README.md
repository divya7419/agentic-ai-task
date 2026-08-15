# Employee Data Agent

An autonomous agent (native OpenAI-compatible tool calling + DeepSeek) that takes one
natural-language instruction and completes a real-world multi-tool workflow: generate sample
employee data, build an Excel workbook from it, and import the same data into a brand-new
Google Sheet — reporting success/failure for each step, with no manual steps in between.

## How it works

- `agent/tools.py` — three tools the agent can call, each defined with `langchain_core`'s
  `@tool` decorator purely for its automatic JSON-schema generation from type hints/docstrings
  (no LangChain agent runtime is involved):
  - `generate_employee_csv` — writes a CSV with 20+ rows of realistic employee data
    (Employee ID, Name, Department, Email, Salary, Job Title, Hire Date).
  - `build_excel_workbook` — on **Windows**, launches the real Microsoft Excel application via
    COM automation (`pywin32`) — a visible Excel window opens, the CSV is imported directly
    into it, and it's saved as `.xlsx`. On macOS it writes the `.xlsx` headlessly then
    best-effort launches Excel with it open. If Excel/COM isn't available at all, it falls
    back to writing the `.xlsx` with `openpyxl` so the workflow still completes.
  - `import_to_google_sheet` — authenticates as you via an OAuth Desktop client (cached after
    the first run), creates a new Google Sheet in your own Drive, writes the CSV data into it,
    and opens it in your default browser.
- `agent/agent_executor.py` — a small, self-written agentic loop: it sends the instruction plus
  all three tools' JSON schemas straight to DeepSeek's OpenAI-compatible `chat.completions`
  endpoint (via the official `openai` SDK), executes whichever tool calls the model returns,
  feeds each tool's result back to the model, and repeats until the model stops calling tools
  and returns a final summary. The model decides which tools to call, with what arguments, and
  in what order — nothing here is a hardcoded linear script. It also persists a short rolling
  history of past instructions/summaries to `output/conversation_history.jsonl` and reloads it
  on the next run as a labeled background note in the system prompt, so the agent has memory
  across separate CLI invocations, not just within one. (Earlier this injected history as fake
  prior user/assistant turns instead of a note — that made the model treat an identical repeat
  instruction as an already-finished conversation and skip calling any tools at all. Fixed by
  making it explicitly a text note plus an explicit "always execute fresh" instruction; verified
  by running the same instruction twice in a row and confirming two distinct new files/sheets.)
- `main.py` — CLI entrypoint. Runs the agent on your instruction, then prints a
  deterministic per-step PASS/FAIL report built directly from each tool's structured
  return value (independent of what the LLM says in its summary).

Every tool catches its own errors and returns `{"status": "success"|"error", ...}` instead
of raising, so one failing step (e.g. missing Google credentials) doesn't stop the CSV/Excel
steps from completing and being reported.

## Setup — step by step (Windows)

**1. Install dependencies** (from the project root, in PowerShell or Git Bash)
```bash
python -m venv venv
./venv/Scripts/pip install -r requirements.txt
```
This installs `pywin32` too, which is what drives real Excel automation on Windows.

**2. Configure environment**
```bash
cp .env.example .env
```
Edit `.env` and set:
- `DEEPSEEK_API_KEY` — your DeepSeek API key (from https://platform.deepseek.com/api_keys).
  ⚠️ Treat this like a password — don't paste it into chats, commits, or screenshots. If it
  has ever been shared somewhere outside this `.env` file, rotate it on that dashboard before
  relying on it.
- `DEEPSEEK_MODEL` — the real DeepSeek API model id. DeepSeek's actual model ids are
  `deepseek-chat` (DeepSeek-V3.2, general chat) and `deepseek-reasoner` (DeepSeek-R1,
  reasoning). There is no `v4-flash` model on DeepSeek's API — that name doesn't match their
  docs, so this repo defaults to `deepseek-chat`. If you were given a different model id,
  double check it against your DeepSeek dashboard before switching it.
- `GOOGLE_USER_EMAIL` — the Google account the generated Sheet should be shared with.

**3. Google Sheets — create your own OAuth Desktop client** (each person needs their own)

A **service account does not work here** and will fail with a 403 permission error: personal
(non-Workspace) Google accounts give service accounts zero Drive storage quota, so a service
account can never actually create a file in your Drive — this was verified directly while
building this, not just assumed. The fix is a real OAuth "Desktop app" client, which creates
the Sheet as *you*, in your own Drive:

1. Go to https://console.cloud.google.com/ and create a new project (or pick an existing one).
2. In **APIs & Services → Library**, enable the **Google Sheets API**.
3. Go to **APIs & Services → OAuth consent screen** (a.k.a. "Google Auth Platform"): choose
   **External**, fill in an app name and your email as both support and developer contact,
   skip the scopes screen, then on **Test users** click **+ Add users** and add your own
   Google account email. Save. (The app stays in "Testing" mode — that's fine, only accounts
   you explicitly list as test users can use it, but that's you.)
4. Go to **APIs & Services → Credentials → + Create Credentials → OAuth client ID**.
   Application type: **Desktop app**. Create it, then click **Download JSON**.
5. Save that downloaded file as `oauth_client.json` in the project root (already in
   `.gitignore`).
6. Leave `GOOGLE_OAUTH_CLIENT_SECRET_FILE=./oauth_client.json` in `.env` as-is.
7. The **first** time `import_to_google_sheet` runs, it opens a browser for a one-time consent
   click (approving your own app) and caches the resulting token to `token.json` (also
   gitignored). Every run after that reuses the cached token with **no browser interaction** —
   verified by running the same instruction twice in a row.

**4. Microsoft Excel** must be installed locally (Microsoft 365 / Office desktop). On Windows
the agent drives the real Excel application via COM automation — you'll see an Excel window
actually open, import the CSV, and save. If Excel isn't installed, the workbook is still
generated headlessly with `openpyxl` and the step is reported as a partial success
(`excel_launched: false`) instead of failing the whole run.

> Tip: close any Excel windows a previous run opened before starting a new one. Each run
> launches a brand-new Excel process (so runs never interfere with your other spreadsheets),
> but firing off several in quick succession without closing the earlier ones can make Windows'
> COM automation flaky — the agent retries once automatically and falls back to the headless
> path if it still can't get a clean window, so the step still succeeds either way, just
> without the visible Excel window that time.

**5. Run it** — see below.

## Running the agent

```bash
./venv/Scripts/python main.py "Create a sample employee CSV and import it into Excel and Google Sheets."
```

(Or activate the venv first — `./venv/Scripts/activate` in Git Bash, `./venv/Scripts/Activate.ps1`
in PowerShell — then just run `python main.py "..."`.)

If you omit the prompt, it defaults to the sentence above. Any single natural-language
instruction describing the same workflow works, e.g.:

```bash
python main.py "Generate 25 fake employees and get them into both an Excel workbook and Google Sheets."
```

Watch your taskbar / screen while it runs — an actual Excel window will pop up with the
imported data, and your default browser will open the new Google Sheet once it's created.

Example console output:

```
Instruction: Create a sample employee CSV and import it into Excel and Google Sheets.

13:47:35 | INFO    | agent   | -> starting generate_employee_csv({"num_rows": 20})
13:47:35 | INFO    | agent   | <- finished: {'status': 'success', 'csv_path': '.../employees_20260815_134735.csv', 'rows': 20}
13:47:35 | INFO    | agent   | -> starting build_excel_workbook({"csv_path": "..."})
13:47:40 | INFO    | agent   | <- finished: {'status': 'success', 'xlsx_path': '.../employees_20260815_134735.xlsx', 'rows': 20, 'excel_launched': True}
13:47:40 | INFO    | agent   | -> starting import_to_google_sheet({"csv_path": "..."})
13:47:43 | INFO    | agent   | <- finished: {'status': 'success', 'spreadsheet_url': 'https://docs.google.com/spreadsheets/d/...', 'rows': 20}

=== Agent Summary ===
All three steps completed successfully: generated 20 rows of employee data, opened Microsoft
Excel and saved a workbook, and created a Google Sheet at <url>.

=== Step Report ===
[PASS] Generate employee CSV: {'status': 'success', 'csv_path': '...', 'rows': 20}
[PASS] Build & open Excel workbook: {'status': 'success', 'xlsx_path': '...', 'rows': 20, 'excel_launched': True}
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
`GOOGLE_OAUTH_CLIENT_SECRET_FILE`, `GOOGLE_TOKEN_FILE`. Row count is also an LLM-exposed tool
parameter — ask for "40 employees" and the agent will pass `num_rows=40`.

## Why native tool calling instead of a LangChain agent runtime

This started as a `langchain.agents.AgentExecutor` (classic LangChain 0.3.x agent). On this
machine's Python 3.14, that classic `AgentExecutor`/`Chain` base class (built on pydantic v1
style class construction) fails at import time — Python 3.14's deferred annotation evaluation
(PEP 649) isn't compatible with it. Downgrading Python wasn't an option here, and LangChain 1.x
replaced the classic agent API with a LangGraph-based `create_agent`. Rather than pull in
LangGraph, `agent/agent_executor.py` was rewritten as a small native OpenAI-style tool-calling
loop (see "How it works" above) — one of the approaches this assessment explicitly allows, and
it has no dependency on the classic LangChain agent runtime at all. `langchain_core` is still
used, but only for its `@tool` decorator's schema generation.

## Notes / scope

- Kept intentionally simple per requirements: no Docker, no MCP server, no FastAPI layer,
  no ODS export. These would be straightforward additions on top of the existing tool
  functions if needed later.
- Retry logic (`tenacity`) wraps the file-write and Google API steps. `build_excel_workbook`'s
  real-Excel path (`_import_via_excel_com` in `agent/tools.py`) also retries once: if the COM
  call fails partway through, it closes that failed Excel instance first (so a broken attempt
  doesn't leave a stray window behind) before trying once more with a fresh one; if that also
  fails, it falls back to headless `.xlsx` generation via `openpyxl` and reports
  `excel_launched: false` instead of failing the step. Structured logging is available in JSON
  via `LOG_JSON=1`.
- Excel COM automation is driven through late-bound dynamic dispatch (`win32com.client.DispatchEx`,
  not `gencache.EnsureDispatch`) so it needs no generated type-library cache. One consequence:
  calling a collection directly as an indexer (e.g. `Sheets(1)`, `Rows(1)`) doesn't reliably
  resolve under dynamic dispatch — the code uses `.ActiveSheet` and `.Rows.Item(1)` instead,
  which are reliable.

## Recording the demo video

A natural walkthrough that hits every requirement in one take:
1. Show `.env` (with the API key redacted/blurred) and `oauth_client.json`/`token.json` present.
2. Run `python main.py "Create a sample employee CSV and import it into Excel and Google Sheets."`
3. Narrate the console log as it prints each tool call.
4. Show the Excel window that pops up with the imported data, and the saved `.xlsx` in `output/`.
5. Show the browser tab that opens on the new Google Sheet with the same data.
6. Show the final `=== Step Report ===` with all three steps marked `PASS`.
7. Optionally run `pytest tests/ -v` to show the offline test suite passing.
