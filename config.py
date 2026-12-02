"""Settings read from the environment / .env file."""
from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

DEPARTMENTS = ["bottom", "boys", "girls", "footwear", "newborn", "accessories"]


TITLES = {"newborn": "NewBorn"}  # spelled as in the old sheet's KM column


def dept_title(dept: str) -> str:
    return TITLES.get(dept, dept.capitalize())


@dataclass(frozen=True)
class Config:
    bot_token: str
    payment_manager_ids: frozenset[int]
    spreadsheet_id: str
    credentials_file: Path
    suppliers_file: Path
    timezone: ZoneInfo
    db_path: Path
    max_file_bytes: int


def _require(name: str) -> str:
    value = os.getenv(name, "").strip()
    if not value:
        raise RuntimeError(f"Environment variable {name} is required (see .env.example)")
    return value


def _path(value: str) -> Path:
    p = Path(value)
    return p if p.is_absolute() else BASE_DIR / p


def load_config() -> Config:
    creds = _path(os.getenv("GOOGLE_CREDENTIALS_FILE", "service_account.json").strip())
    if not creds.is_file():
        raise RuntimeError(f"Google credentials file not found: {creds}")
    suppliers = _path(os.getenv("SUPPLIERS_FILE", "suppliers.xlsx").strip())
    if not suppliers.is_file():
        raise RuntimeError(f"Supplier list not found: {suppliers}")
    pm_ids = {int(x) for x in _require("PAYMENT_MANAGER_IDS").replace(" ", "").split(",") if x}
    return Config(
        bot_token=_require("BOT_TOKEN"),
        payment_manager_ids=frozenset(pm_ids),
        spreadsheet_id=_require("SPREADSHEET_ID"),
        credentials_file=creds,
        suppliers_file=suppliers,
        timezone=ZoneInfo(os.getenv("TIMEZONE", "Asia/Tashkent").strip() or "Asia/Tashkent"),
        db_path=_path(os.getenv("DB_PATH", "data/payments.db").strip()),
        max_file_bytes=int(float(os.getenv("MAX_FILE_MB", "5")) * 1024 * 1024),
    )
