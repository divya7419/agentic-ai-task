from langchain.agents import AgentExecutor, create_tool_calling_agent
from langchain.memory import ConversationBufferMemory
from langchain_core.callbacks.base import BaseCallbackHandler
from langchain_core.prompts import ChatPromptTemplate, MessagesPlaceholder
from langchain_openai import ChatOpenAI

from agent.config import DEEPSEEK_API_KEY, DEEPSEEK_BASE_URL, DEEPSEEK_MODEL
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
"""


class ProgressCallbackHandler(BaseCallbackHandler):
    def __init__(self):
        self.log = get_logger("agent")

    def on_tool_start(self, serialized, input_str, **kwargs):
        name = serialized.get("name", "tool")
        self.log.info(f"-> starting {name}({input_str})")

    def on_tool_end(self, output, **kwargs):
        self.log.info(f"<- finished: {output}")

    def on_tool_error(self, error, **kwargs):
        self.log.error(f"tool error: {error}")


def build_agent_executor() -> AgentExecutor:
    llm = ChatOpenAI(
        model=DEEPSEEK_MODEL,
        api_key=DEEPSEEK_API_KEY,
        base_url=DEEPSEEK_BASE_URL,
        temperature=0,
    )

    tools = [generate_employee_csv, build_excel_workbook, import_to_google_sheet]

    prompt = ChatPromptTemplate.from_messages(
        [
            ("system", SYSTEM_PROMPT),
            MessagesPlaceholder(variable_name="chat_history", optional=True),
            ("human", "{input}"),
            MessagesPlaceholder(variable_name="agent_scratchpad"),
        ]
    )

    agent = create_tool_calling_agent(llm, tools, prompt)

    memory = ConversationBufferMemory(memory_key="chat_history", return_messages=True)

    return AgentExecutor(
        agent=agent,
        tools=tools,
        memory=memory,
        callbacks=[ProgressCallbackHandler()],
        verbose=False,
        handle_parsing_errors=True,
    )
