"""SQLite storage: category managers, daily limits and today's submissions."""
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
                CREATE TABLE IF NOT EXISTS managers (
                    user_id INTEGER PRIMARY KEY, department TEXT NOT NULL, name TEXT NOT NULL DEFAULT '');
                CREATE TABLE IF NOT EXISTS limits (
                    day TEXT NOT NULL, department TEXT NOT NULL, amount REAL NOT NULL,
                    PRIMARY KEY (day, department));
                CREATE TABLE IF NOT EXISTS submissions (
                    day TEXT NOT NULL, department TEXT NOT NULL, total REAL NOT NULL,
                    user_id INTEGER NOT NULL, submitted_at TEXT NOT NULL, row_count INTEGER NOT NULL,
                    PRIMARY KEY (day, department));
                """
            )

    def _run(self, sql: str, args: tuple = ()):
        with self._lock, self._conn:
            return self._conn.execute(sql, args).fetchall()

    # category managers
    def add_manager(self, user_id: int, department: str, name: str = "") -> None:
        self._run(
            "INSERT INTO managers VALUES (?,?,?) ON CONFLICT(user_id) DO UPDATE "
            "SET department=excluded.department, name=excluded.name",
            (user_id, department, name),
        )

    def remove_manager(self, user_id: int) -> bool:
        with self._lock, self._conn:
            return self._conn.execute("DELETE FROM managers WHERE user_id=?", (user_id,)).rowcount > 0

    def department_of(self, user_id: int) -> str | None:
        rows = self._run("SELECT department FROM managers WHERE user_id=?", (user_id,))
        return rows[0][0] if rows else None

    def managers(self) -> list[tuple[int, str, str]]:
        return self._run("SELECT user_id, department, name FROM managers ORDER BY department, user_id")

    def managers_of(self, department: str) -> list[int]:
        return [r[0] for r in self._run("SELECT user_id FROM managers WHERE department=?", (department,))]

    # limits
    def set_limit(self, day: str, department: str, amount: float) -> None:
        self._run(
            "INSERT INTO limits VALUES (?,?,?) ON CONFLICT(day, department) DO UPDATE SET amount=excluded.amount",
            (day, department, amount),
        )

    def get_limit(self, day: str, department: str) -> float | None:
        rows = self._run("SELECT amount FROM limits WHERE day=? AND department=?", (day, department))
        return rows[0][0] if rows else None

    # submissions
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
