# app/services/snapshot_storage.py
"""
SQLite storage for Excel document state snapshots.
Each snapshot stores the full formulas + number formats of the active sheet
so the user can restore the document to a previous state.
"""
import sqlite3
import uuid
import json
import logging
from datetime import datetime, timezone
from typing import List, Optional, Dict, Any
from pathlib import Path

logger = logging.getLogger(__name__)

DB_PATH = Path(__file__).resolve().parent.parent.parent / "sessions.db"


class SnapshotStorage:
    """Manages document state snapshots in SQLite."""

    def __init__(self, db_path: str = str(DB_PATH)):
        self.db_path = db_path
        self._init_db()

    def _conn(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("PRAGMA foreign_keys=ON")
        return conn

    def _init_db(self):
        with self._conn() as conn:
            conn.executescript("""
                CREATE TABLE IF NOT EXISTS snapshots (
                    id          TEXT PRIMARY KEY,
                    name        TEXT NOT NULL,
                    sheet_name  TEXT NOT NULL,
                    row_count   INTEGER NOT NULL,
                    col_count   INTEGER NOT NULL,
                    data        TEXT NOT NULL,
                    created_at  TEXT NOT NULL
                );
            """)
        logger.info(f"[SnapshotStorage] DB ready: {self.db_path}")

    # ── CRUD ──────────────────────────────────────────

    def save_snapshot(self, name: str, sheet_name: str,
                      row_count: int, col_count: int,
                      formulas: List[List[Any]],
                      number_formats: List[List[str]],
                      cell_styles: Optional[List[List[Any]]] = None) -> Dict[str, Any]:
        """Save a new document snapshot. Returns snapshot metadata."""
        sid = uuid.uuid4().hex[:12]
        now = _now_iso()

        payload: Dict[str, Any] = {
            "formulas": formulas,
            "number_formats": number_formats,
        }
        if cell_styles:
            payload["cell_styles"] = cell_styles

        data = json.dumps(payload, ensure_ascii=False)

        with self._conn() as conn:
            conn.execute(
                "INSERT INTO snapshots (id, name, sheet_name, row_count, col_count, data, created_at) "
                "VALUES (?, ?, ?, ?, ?, ?, ?)",
                (sid, name, sheet_name, row_count, col_count, data, now),
            )

        size_kb = round(len(data) / 1024, 1)
        logger.info(f"[SnapshotStorage] Saved snapshot {sid}: {name} ({row_count}x{col_count}, {size_kb} KB)")

        return {
            "id": sid,
            "name": name,
            "sheet_name": sheet_name,
            "row_count": row_count,
            "col_count": col_count,
            "created_at": now,
        }

    def list_snapshots(self, limit: int = 50) -> List[Dict[str, Any]]:
        """Return snapshots sorted by most recent first (without data)."""
        with self._conn() as conn:
            rows = conn.execute(
                "SELECT id, name, sheet_name, row_count, col_count, created_at "
                "FROM snapshots ORDER BY created_at DESC LIMIT ?",
                (limit,),
            ).fetchall()
        return [dict(r) for r in rows]

    def get_snapshot(self, snapshot_id: str) -> Optional[Dict[str, Any]]:
        """Return full snapshot with data."""
        with self._conn() as conn:
            row = conn.execute(
                "SELECT id, name, sheet_name, row_count, col_count, data, created_at "
                "FROM snapshots WHERE id = ?",
                (snapshot_id,),
            ).fetchone()
        if not row:
            return None

        result = dict(row)
        result["data"] = json.loads(result["data"])
        return result

    def delete_snapshot(self, snapshot_id: str) -> bool:
        """Delete a snapshot. Returns True if found."""
        with self._conn() as conn:
            cur = conn.execute("DELETE FROM snapshots WHERE id = ?", (snapshot_id,))
        return cur.rowcount > 0

    def rename_snapshot(self, snapshot_id: str, name: str) -> bool:
        """Rename a snapshot."""
        with self._conn() as conn:
            cur = conn.execute(
                "UPDATE snapshots SET name = ? WHERE id = ?",
                (name, snapshot_id),
            )
        return cur.rowcount > 0


def _now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")
