import ast
import sys

from agent.agent_executor import build_agent_executor
from agent.logging_setup import get_logger

log = get_logger("main")

DEFAULT_PROMPT = "Create a sample employee CSV and import it into Excel and Google Sheets."

STEP_NAMES = {
    "generate_employee_csv": "Generate employee CSV",
    "build_excel_workbook": "Build & open Excel workbook",
    "import_to_google_sheet": "Import into Google Sheets",
}


def _parse_tool_output(output):
    if isinstance(output, dict):
        return output
    try:
        parsed = ast.literal_eval(output)
        return parsed if isinstance(parsed, dict) else {}
    except (ValueError, SyntaxError):
        return {}


def print_step_report(intermediate_steps):
    print("\n=== Step Report ===")
    for action, output in intermediate_steps:
        name = STEP_NAMES.get(action.tool, action.tool)
        result = _parse_tool_output(output)
        status = result.get("status", "unknown")
        symbol = "PASS" if status == "success" else "FAIL"
        detail = result.get("detail", "")
        print(f"[{symbol}] {name}: {result}" if not detail else f"[{symbol}] {name}: {detail}")
    print("====================\n")


def main():
    prompt = " ".join(sys.argv[1:]).strip() or DEFAULT_PROMPT
    print(f"Instruction: {prompt}\n")

    executor = build_agent_executor()
    executor.return_intermediate_steps = True

    result = executor.invoke({"input": prompt})

    print("\n=== Agent Summary ===")
    print(result.get("output", "(no output)"))

    print_step_report(result.get("intermediate_steps", []))


if __name__ == "__main__":
    main()
