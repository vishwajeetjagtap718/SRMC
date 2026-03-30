# logger.py
from datetime import datetime
import os

# Path to Logs folder (will be created if not present)
LOG_DIR = os.path.join(os.getcwd(), "Logs")
os.makedirs(LOG_DIR, exist_ok=True)

def log(msg: str):
    """Custom logger: timestamped logs to console + daily log file in Logs/"""
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    print(line)

    # Daily log file inside Logs folder
    log_filename = os.path.join(LOG_DIR, f"log_{datetime.now().strftime('%Y-%m-%d')}.txt")

    try:
        with open(log_filename, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception as e:
        print(f"[{ts}] ⚠️ Failed to write log: {e}")
