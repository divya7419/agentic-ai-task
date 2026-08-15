import sys

from agent.agent_executor import run_agent
from agent.logging_setup import get_logger

# Windows consoles often default to a legacy codepage (e.g. cp1252) that can't encode
# emoji/unicode the LLM may include in its summary (e.g. "✅"). Force UTF-8 on stdout/stderr.
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

log = get_logger("main")

DEFAULT_PROMPT = "Create a sample employee CSV and import it into Excel and Google Sheets."

STEP_NAMES = {
    "generate_employee_csv": "Generate employee CSV",
    "build_excel_workbook": "Build & open Excel workbook",
    "import_to_google_sheet": "Import into Google Sheets",
}


def print_step_report(intermediate_steps):
    print("\n=== Step Report ===")
    if not intermediate_steps:
        print("[WARN] The model didn't call any tools this run — nothing was actually done.")
        print("       Ignore any success claims above; re-run the instruction.")
        print("====================\n")
        return
    for name, _args, result in intermediate_steps:
        label = STEP_NAMES.get(name, name)
        status = result.get("status", "unknown") if isinstance(result, dict) else "unknown"
        symbol = "PASS" if status == "success" else "FAIL"
        detail = result.get("detail", "") if isinstance(result, dict) else ""
        print(f"[{symbol}] {label}: {result}" if not detail else f"[{symbol}] {label}: {detail}")
    print("====================\n")


def main():
    prompt = " ".join(sys.argv[1:]).strip() or DEFAULT_PROMPT
    print(f"Instruction: {prompt}\n")

    result = run_agent(prompt)

    print("\n=== Agent Summary ===")
    print(result.output)

    print_step_report(result.intermediate_steps)


if __name__ == "__main__":
    main()
