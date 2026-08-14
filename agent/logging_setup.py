import json
import logging
import sys

from agent.config import LOG_JSON


class _JsonFormatter(logging.Formatter):
    def format(self, record: logging.LogRecord) -> str:
        payload = {
            "timestamp": self.formatTime(record, "%Y-%m-%dT%H:%M:%S"),
            "level": record.levelname,
            "step": getattr(record, "step", record.name),
            "message": record.getMessage(),
        }
        return json.dumps(payload)


def get_logger(step: str) -> logging.LoggerAdapter:
    logger = logging.getLogger("agentic_employee_agent")
    if not logger.handlers:
        handler = logging.StreamHandler(sys.stdout)
        if LOG_JSON:
            handler.setFormatter(_JsonFormatter())
        else:
            handler.setFormatter(
                logging.Formatter("%(asctime)s | %(levelname)-7s | %(step)s | %(message)s", "%H:%M:%S")
            )
        logger.addHandler(handler)
        logger.setLevel(logging.INFO)
        logger.propagate = False
    return logging.LoggerAdapter(logger, {"step": step})
