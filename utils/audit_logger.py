from datetime import datetime
from pathlib import Path

LOG_PATH = Path("audit_log.txt")


def log_action(message):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    line = f"[{timestamp}] {message}"
    print("AUDIT LOG:", line)

    with open(LOG_PATH, "a", encoding="utf-8") as f:
        f.write(line + "\n")
