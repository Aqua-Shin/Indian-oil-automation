import os
from dataclasses import dataclass
from pathlib import Path

from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent
DOWNLOADS_DIR = BASE_DIR / "downloads"
MASTERS_DIR = BASE_DIR / "masters"
LOGS_DIR = BASE_DIR / "logs"
SCREENSHOTS_DIR = BASE_DIR / "screenshots"

REQUIRED_VARS = ("SITE_URL", "SITE_USERNAME", "SITE_PASSWORD")


@dataclass(frozen=True)
class Config:
    site_url: str
    username: str
    password: str
    headless: bool


def load_config() -> Config:
    # Explicit path so .env is found whatever folder the app is started from.
    load_dotenv(BASE_DIR / ".env")
    missing = [name for name in REQUIRED_VARS if not os.getenv(name, "").strip()]
    if missing:
        # RuntimeError, not sys.exit: the app's worker thread only reports Exception subclasses.
        raise RuntimeError(
            f"Missing in .env: {', '.join(missing)}. "
            "Copy .env.example to .env and fill in the values."
        )
    return Config(
        site_url=os.environ["SITE_URL"].strip(),
        username=os.environ["SITE_USERNAME"].strip(),
        password=os.environ["SITE_PASSWORD"],
        headless=os.getenv("HEADLESS", "false").strip().lower() == "true",
    )


def ensure_dirs() -> None:
    for d in (DOWNLOADS_DIR, MASTERS_DIR, LOGS_DIR, SCREENSHOTS_DIR):
        d.mkdir(exist_ok=True)
