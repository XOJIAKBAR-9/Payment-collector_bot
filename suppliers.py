"""Supplier list (code + name) read from a separate Excel file.

Category managers only ever see supplier names. The bot looks the code up here.
The file is re-read automatically when it changes, so updating the list needs no restart.
"""
from __future__ import annotations

import difflib
import re
import threading
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

CODE_KEYS = ("код", "kod", "code")
NAME_KEYS = ("наименование", "nomi", "name", "supplier", "контрагент")


def normalize(text: str) -> str:
    """Case, spaces, quotes and punctuation are ignored: 'A.SAXIY G-83' == 'a saxiy g83'."""
    return "".join(ch for ch in str(text).casefold() if ch.isalnum())


@dataclass
class Match:
    name: str | None = None  # official name from the list, None when not found
    codes: list[str] = field(default_factory=list)  # more than one = the list is ambiguous
    suggestions: list[str] = field(default_factory=list)


class SupplierBook:
    def __init__(self, path: Path):
        self._path = path
        self._lock = threading.Lock()
        self._mtime = 0.0
        self._by_key: dict[str, tuple[str, list[str]]] = {}
        self._names: list[str] = []
        self._reload()

    def _reload(self) -> None:
        mtime = self._path.stat().st_mtime
        wb = load_workbook(self._path, read_only=True, data_only=True)
        try:
            rows = [tuple(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
        finally:
            wb.close()
        code_col = name_col = None
        start = 0
        for i, row in enumerate(rows[:10]):
            cells = [str(c).strip().lower() if c is not None else "" for c in row]
            c = next((j for j, v in enumerate(cells) if v and any(k in v for k in CODE_KEYS)), None)
            n = next((j for j, v in enumerate(cells) if v and any(k in v for k in NAME_KEYS) and j != c), None)
            if c is not None and n is not None:
                code_col, name_col, start = c, n, i + 1
                break
        if code_col is None:
            raise RuntimeError(f"{self._path.name}: header with code and name columns not found")
        by_key: dict[str, tuple[str, list[str]]] = {}
        for row in rows[start:]:
            if len(row) <= max(code_col, name_col) or not row[code_col] or not row[name_col]:
                continue
            code, name = str(row[code_col]).strip(), str(row[name_col]).strip()
            key = normalize(name)
            if not key:
                continue
            entry = by_key.setdefault(key, (name, []))
            if code not in entry[1]:
                entry[1].append(code)
        if not by_key:
            raise RuntimeError(f"{self._path.name}: no suppliers found")
        self._by_key = by_key
        self._names = sorted(v[0] for v in by_key.values())
        self._mtime = mtime

    def _fresh(self) -> None:
        with self._lock:
            try:
                if self._path.stat().st_mtime != self._mtime:
                    self._reload()
            except Exception:  # a half-saved file: keep serving the last good list
                pass

    def names(self) -> list[str]:
        self._fresh()
        return list(self._names)

    def search_index(self) -> list[tuple[str, str]]:
        """(key, name) pairs sorted by key, behind the suggestions in the Excel form's supplier cell.

        Every name gets one key per word ("Baby Pro Group" -> "Baby Pro Group", "Pro Group", "Group"),
        so a name is found by typing the start of any of its words. Matching keys sit next to each
        other, which lets the dropdown formula return them as one block.
        """
        pairs: list[tuple[str, str]] = []
        for name in self.names():
            words = name.split()
            for i in range(len(words)):
                key = re.sub(r"^[\W_]+", "", " ".join(words[i:]))
                if key:
                    pairs.append((key, name))
        pairs.sort(key=lambda p: (p[0].lower(), p[1].lower()))
        return pairs

    def lookup(self, text: str) -> Match:
        self._fresh()
        key = normalize(text)
        hit = self._by_key.get(key)
        if hit:
            return Match(name=hit[0], codes=list(hit[1]))
        close = difflib.get_close_matches(key, self._by_key.keys(), n=3, cutoff=0.6)
        return Match(suggestions=[self._by_key[k][0] for k in close])
