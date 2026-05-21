# app/services/session_storage.py
"""
SQLite-based session storage for chat history persistence.
"""
import sqlite3
import uuid
import json
import logging
from datetime import datetime, timezone
from typing import List, Optional, Dict, Any
from pathlib import Path

logger = logging.getLogger(__name__)

# DB file lives next to the backend package
DB_PATH = Path(__file__).resolve().parent.parent.parent / "sessions.db"


class SessionStorage:
    """Manages chat sessions in SQLite."""

    def __init__(self, db_path: str = str(DB_PATH)):
        self.db_path = db_path
        self._init_db()

    # ── DB setup ──────────────────────────────────────

    def _conn(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("PRAGMA foreign_keys=ON")
        return conn

    def _init_db(self):
        with self._conn() as conn:
            conn.executescript("""
                CREATE TABLE IF NOT EXISTS sessions (
                    id          TEXT PRIMARY KEY,
                    name        TEXT NOT NULL,
                    created_at  TEXT NOT NULL,
                    updated_at  TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS messages (
                    id          INTEGER PRIMARY KEY AUTOINCREMENT,
                    session_id  TEXT NOT NULL REFERENCES sessions(id) ON DELETE CASCADE,
                    role        TEXT NOT NULL,
                    content     TEXT NOT NULL,
                    action_data TEXT,
                    created_at  TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_messages_session
                    ON messages(session_id);
            """)
        logger.info(f"[SessionStorage] DB ready: {self.db_path}")

    # ── Sessions CRUD ─────────────────────────────────

    def create_session(self, name: str = "") -> Dict[str, Any]:
        """Create a new session. Returns session dict."""
        sid = uuid.uuid4().hex[:12]
        now = _now_iso()
        display_name = name or "Нова розмова"

        with self._conn() as conn:
            conn.execute(
                "INSERT INTO sessions (id, name, created_at, updated_at) VALUES (?, ?, ?, ?)",
                (sid, display_name, now, now),
            )
        logger.info(f"[SessionStorage] Created session {sid}: {display_name}")
        return {"id": sid, "name": display_name, "created_at": now, "updated_at": now}

    def list_sessions(self, limit: int = 50) -> List[Dict[str, Any]]:
        """Return sessions sorted by most recent first."""
        with self._conn() as conn:
            rows = conn.execute(
                "SELECT id, name, created_at, updated_at FROM sessions ORDER BY updated_at DESC LIMIT ?",
                (limit,),
            ).fetchall()
        return [dict(r) for r in rows]

    def get_session(self, session_id: str) -> Optional[Dict[str, Any]]:
        """Return session with its messages."""
        with self._conn() as conn:
            row = conn.execute(
                "SELECT id, name, created_at, updated_at FROM sessions WHERE id = ?",
                (session_id,),
            ).fetchone()
            if not row:
                return None

            messages = conn.execute(
                "SELECT role, content, action_data, created_at FROM messages WHERE session_id = ? ORDER BY id",
                (session_id,),
            ).fetchall()

        session = dict(row)
        session["messages"] = [
            {
                "role": m["role"],
                "content": m["content"],
                "action_data": json.loads(m["action_data"]) if m["action_data"] else None,
                "created_at": m["created_at"],
            }
            for m in messages
        ]
        return session

    def rename_session(self, session_id: str, name: str) -> bool:
        """Rename a session. Returns True if found."""
        with self._conn() as conn:
            cur = conn.execute(
                "UPDATE sessions SET name = ?, updated_at = ? WHERE id = ?",
                (name, _now_iso(), session_id),
            )
        return cur.rowcount > 0

    def delete_session(self, session_id: str) -> bool:
        """Delete a session and its messages. Returns True if found."""
        with self._conn() as conn:
            cur = conn.execute("DELETE FROM sessions WHERE id = ?", (session_id,))
        return cur.rowcount > 0

    # ── Messages ──────────────────────────────────────

    def add_messages(
        self,
        session_id: str,
        messages: List[Dict[str, Any]],
        auto_name: bool = True,
    ) -> bool:
        """
        Append messages to a session.
        If auto_name=True and session name is 'Нова розмова',
        rename it from the first user message.
        """
        now = _now_iso()
        with self._conn() as conn:
            # Verify session exists
            row = conn.execute("SELECT name FROM sessions WHERE id = ?", (session_id,)).fetchone()
            if not row:
                return False

            for msg in messages:
                conn.execute(
                    "INSERT INTO messages (session_id, role, content, action_data, created_at) VALUES (?, ?, ?, ?, ?)",
                    (
                        session_id,
                        msg["role"],
                        msg["content"],
                        json.dumps(msg["action_data"], ensure_ascii=False) if msg.get("action_data") else None,
                        now,
                    ),
                )

            # Auto-name from first user message
            if auto_name and row["name"] == "Нова розмова":
                first_user = next((m for m in messages if m["role"] == "user"), None)
                if first_user:
                    short_name = first_user["content"][:40].strip()
                    if len(first_user["content"]) > 40:
                        short_name += "…"
                    conn.execute(
                        "UPDATE sessions SET name = ?, updated_at = ? WHERE id = ?",
                        (short_name, now, session_id),
                    )

            conn.execute(
                "UPDATE sessions SET updated_at = ? WHERE id = ?",
                (now, session_id),
            )
        return True


def _now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")
