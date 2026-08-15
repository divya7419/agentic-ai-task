import json
from dataclasses import dataclass, field
from datetime import datetime

from langchain_core.utils.function_calling import convert_to_openai_tool
from openai import OpenAI

from agent.config import DEEPSEEK_API_KEY, DEEPSEEK_BASE_URL, DEEPSEEK_MODEL, OUTPUT_DIR
from agent.logging_setup import get_logger
from agent.tools import build_excel_workbook, generate_employee_csv, import_to_google_sheet

SYSTEM_PROMPT = """You are an autonomous workflow agent. Given a single natural-language \
instruction, you must plan and execute the required steps yourself by calling tools \
- never ask the user for confirmation or fabricate results.

For a request to create sample employee data and import it into Excel and Google Sheets, \
follow this order:
1. Call generate_employee_csv to create the CSV file (at least 20 rows).
2. Call build_excel_workbook, passing the exact csv_path returned by step 1.
3. Call import_to_google_sheet, passing the exact csv_path returned by step 1.
4. Finish with a clear summary reporting the success/failure of each of the three steps, \
including the xlsx_path and spreadsheet_url when available.

If a step fails, still attempt the remaining steps if they don't depend on its output, and \
report the failure clearly instead of pretending it succeeded.

You will always execute the required tool calls for the instruction below, every single \
time, even if an earlier run (shown for background only, under "Recent past runs") already \
did something similar. Past runs are not proof the current one is done — files may have \
been deleted, credentials may have changed, and the user is asking again because they want \
it done again. Never skip a tool call, and never answer based on a past run's results \
instead of this run's.
"""

TOOLS = [generate_employee_csv, build_excel_workbook, import_to_google_sheet]
TOOLS_BY_NAME = {t.name: t for t in TOOLS}
TOOL_SCHEMAS = [convert_to_openai_tool(t) for t in TOOLS]

MAX_ITERATIONS = 8
HISTORY_PATH = OUTPUT_DIR / "conversation_history.jsonl"
MAX_HISTORY_TURNS = 3


@dataclass
class AgentResult:
    output: str
    intermediate_steps: list = field(default_factory=list)  # list of (tool_name, args, result)


def _load_history_note() -> str | None:
    """Summarize the last few prior runs as background context (not fake conversation turns).

    Earlier this fed history in as literal (user, assistant) message pairs, which made the
    model treat an identical repeated instruction as an already-finished conversation and
    skip calling any tools at all, just echoing the old summary as if it had run again. A
    plain text note appended to the system prompt (explicitly labeled as history, with
    explicit instructions elsewhere to always execute fresh) doesn't have that failure mode.
    """
    if not HISTORY_PATH.exists():
        return None
    lines = [line for line in HISTORY_PATH.read_text(encoding="utf-8").splitlines() if line.strip()]
    if not lines:
        return None

    entries = []
    for line in lines[-MAX_HISTORY_TURNS:]:
        try:
            entries.append(json.loads(line))
        except json.JSONDecodeError:
            continue
    if not entries:
        return None

    lines_out = ["Recent past runs (background only, not the current task):"]
    for entry in entries:
        lines_out.append(f"- [{entry.get('timestamp', '?')}] \"{entry.get('prompt', '')}\" -> {entry.get('summary', '')}")
    return "\n".join(lines_out)


def _append_history(prompt: str, summary: str) -> None:
    entry = {
        "timestamp": datetime.now().isoformat(timespec="seconds"),
        "prompt": prompt,
        "summary": summary,
    }
    with open(HISTORY_PATH, "a", encoding="utf-8") as f:
        f.write(json.dumps(entry) + "\n")


def run_agent(prompt: str) -> AgentResult:
    """Native OpenAI-compatible tool-calling agent loop (DeepSeek), with cross-run memory.

    No hardcoded pipeline: the model sees all three tools' schemas and decides which to
    call, with what arguments, and in what order, based on the instruction. Each tool call
    result is fed back to the model so it can react to failures (e.g. skip Google Sheets
    if credentials are missing, but still report Excel as successful).
    """
    log = get_logger("agent")
    client = OpenAI(api_key=DEEPSEEK_API_KEY, base_url=DEEPSEEK_BASE_URL)

    system_content = SYSTEM_PROMPT
    history_note = _load_history_note()
    if history_note:
        system_content = f"{SYSTEM_PROMPT}\n\n{history_note}"

    messages = [{"role": "system", "content": system_content}, {"role": "user", "content": prompt}]

    intermediate_steps = []

    for _ in range(MAX_ITERATIONS):
        response = client.chat.completions.create(
            model=DEEPSEEK_MODEL,
            messages=messages,
            tools=TOOL_SCHEMAS,
            temperature=0,
        )
        message = response.choices[0].message
        messages.append(message.model_dump(exclude_none=True))

        if not message.tool_calls:
            summary = message.content or "(no output)"
            _append_history(prompt, summary)
            return AgentResult(summary, intermediate_steps)

        for tool_call in message.tool_calls:
            name = tool_call.function.name
            try:
                args = json.loads(tool_call.function.arguments or "{}")
            except json.JSONDecodeError:
                args = {}

            log.info(f"-> starting {name}({args})")
            tool = TOOLS_BY_NAME.get(name)
            if tool is None:
                result = {"status": "error", "detail": f"Unknown tool: {name}"}
            else:
                try:
                    result = tool.invoke(args)
                except Exception as exc:
                    result = {"status": "error", "detail": str(exc)}
            log.info(f"<- finished: {result}")

            intermediate_steps.append((name, args, result))
            messages.append(
                {
                    "role": "tool",
                    "tool_call_id": tool_call.id,
                    "content": json.dumps(result),
                }
            )

    summary = "Stopped after reaching the maximum number of tool-call rounds."
    _append_history(prompt, summary)
    return AgentResult(summary, intermediate_steps)
