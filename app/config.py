from pathlib import Path


APP_NAME = "TemsilciPanelBackend"

BASE_DIR = Path.home() / "Documents" / APP_NAME
OUTPUT_DIR = BASE_DIR / "output"
CACHE_DIR = BASE_DIR / "cache"
TEMP_DIR = BASE_DIR / "temp"

REQUEST_TIMEOUT = 25
RETRY_COUNT = 3
RETRY_SLEEP_SECONDS = 2

JOB_POLL_INTERVAL_SECONDS = 2

for folder in [BASE_DIR, OUTPUT_DIR, CACHE_DIR, TEMP_DIR]:
    folder.mkdir(parents=True, exist_ok=True)
MAX_WORKERS = 5