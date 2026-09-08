from __future__ import annotations

import sqlite3
from pathlib import Path

from walmart_xlsx_automation.errors import WorkflowBlockedError
from walmart_xlsx_automation.io.workbooks import iter_sheet_rows


def load_ean_pool(path: str | Path, sheet_name: str = "WAL_EAN") -> list[tuple[str, str]]:
    result: list[tuple[str, str]] = []
    for index, row in enumerate(iter_sheet_rows(path, sheet_name), 1):
        if index == 1 or not row or row[0] in (None, ""):
            continue
        ean = str(row[0]).strip()
        sku = str(row[1]).strip() if len(row) > 1 and row[1] not in (None, "") else ""
        result.append((ean, sku))
    return result


class EanRegistry:
    def __init__(self, database_path: str | Path):
        self.path = Path(database_path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.connection = sqlite3.connect(self.path)
        self.connection.execute("PRAGMA journal_mode=WAL")
        self.connection.execute(
            """
            CREATE TABLE IF NOT EXISTS ean_pool (
                ean TEXT PRIMARY KEY,
                sku TEXT UNIQUE,
                assigned_at TEXT,
                task_id TEXT
            )
            """
        )
        self.connection.commit()

    def close(self) -> None:
        self.connection.close()

    def seed(self, entries: list[tuple[str, str]]) -> None:
        with self.connection:
            for ean, sku in entries:
                self.connection.execute(
                    "INSERT OR IGNORE INTO ean_pool(ean, sku) VALUES (?, NULLIF(?, ''))",
                    (ean, sku),
                )

    def allocate(self, sku: str, task_id: str) -> str:
        self.connection.execute("BEGIN IMMEDIATE")
        try:
            existing = self.connection.execute(
                "SELECT ean FROM ean_pool WHERE sku = ?", (sku,)
            ).fetchone()
            if existing:
                self.connection.commit()
                return str(existing[0])
            available = self.connection.execute(
                "SELECT ean FROM ean_pool WHERE sku IS NULL OR sku = '' ORDER BY rowid LIMIT 1"
            ).fetchone()
            if not available:
                raise WorkflowBlockedError("EAN pool is exhausted")
            ean = str(available[0])
            self.connection.execute(
                "UPDATE ean_pool SET sku=?, assigned_at=CURRENT_TIMESTAMP, task_id=? WHERE ean=?",
                (sku, task_id, ean),
            )
            self.connection.commit()
            return ean
        except Exception:
            self.connection.rollback()
            raise

