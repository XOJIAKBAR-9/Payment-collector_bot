"""SQLite storage: which departments submitted today, and how much."""
from __future__ import annotations

import sqlite3
import threading
from pathlib import Path


class Database:
    def __init__(self, path: Path):
        path.parent.mkdir(parents=True, exist_ok=True)
        self._conn = sqlite3.connect(str(path), check_same_thread=False)
        self._lock = threading.Lock()
        with self._lock, self._conn:
            self._conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS submissions (
                    day TEXT NOT NULL, department TEXT NOT NULL, total REAL NOT NULL,
                    user_id INTEGER NOT NULL, submitted_at TEXT NOT NULL, row_count INTEGER NOT NULL,
                    PRIMARY KEY (day, department));
                """
            )

    def _run(self, sql: str, args: tuple = ()):
        with self._lock, self._conn:
            return self._conn.execute(sql, args).fetchall()

    def save_submission(self, day: str, department: str, total: float, user_id: int,
                        submitted_at: str, row_count: int) -> None:
        self._run(
            "INSERT OR REPLACE INTO submissions VALUES (?,?,?,?,?,?)",
            (day, department, total, user_id, submitted_at, row_count),
        )

    def get_submission(self, day: str, department: str) -> tuple[float, int, str] | None:
        rows = self._run(
            "SELECT total, row_count, submitted_at FROM submissions WHERE day=? AND department=?",
            (day, department),
        )
        return rows[0] if rows else None
