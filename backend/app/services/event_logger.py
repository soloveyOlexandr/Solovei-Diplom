# app/services/event_logger.py
"""
Event logger для самонавчання асистента.

Записує дві типи подій у JSONL файли (`backend/app/data/logs/events-YYYY-MM-DD.jsonl`):
  - `request` — коли backend віддав відповідь (одразу після generate_response)
  - `feedback` — коли фронтенд повідомив про виконання/скасування/undo дії

Дизайн:
  - Одна подія на рядок (JSONL) — стрімимо/парсимо pandas-ом, без БД
  - Daily rotation (один файл на добу) + retention 7 днів
  - Hybrid redaction `table_data`: за замовчуванням зберігаємо headers + shape +
    sha1-hash. `APP_LOG_TABLE_DATA_MODE=full` у середовищі → повне сире збереження
    (для dev-machine debug).
  - Persistent UI-setting `log_settings.json` ({"enabled": true/false}) керує
    вмиканням/вимиканням всієї телеметрії з UI-тумблера.
  - Асинхронний запис через thread pool — не блокує event loop.

`event_id` — UUID, який проставляється у `ExecuteResponse.event_id`. Фронтенд
передає його у зворотному виклику `/api/log/feedback` — так джоїнимо request↔feedback.
"""

from __future__ import annotations

import asyncio
import hashlib
import json
import logging
import os
import uuid
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional

logger = logging.getLogger(__name__)

# Шляхи (абсолютний, щоб не залежав від CWD)
_DATA_DIR = Path(__file__).resolve().parent.parent / "data"
LOG_DIR = _DATA_DIR / "logs"
SETTINGS_PATH = _DATA_DIR / "log_settings.json"

RETENTION_DAYS = 7

# Режим редакції: "redacted" (default) | "full"
# У redacted: headers sample + rows/cols + sha1(content)
# У full: dict() всієї TableData — лише для локального dev-debug
_TABLE_DATA_MODE = os.getenv("APP_LOG_TABLE_DATA_MODE", "redacted").strip().lower()
if _TABLE_DATA_MODE not in ("redacted", "full"):
    logger.warning(
        f"[EventLogger] Unknown APP_LOG_TABLE_DATA_MODE={_TABLE_DATA_MODE!r}, "
        f"falling back to 'redacted'"
    )
    _TABLE_DATA_MODE = "redacted"

_write_lock = asyncio.Lock()
_last_cleanup_date: Optional[Any] = None  # type: datetime.date


# ==================== SETTINGS ====================

def _default_settings() -> Dict[str, Any]:
    return {"enabled": True, "table_data_mode": _TABLE_DATA_MODE}


def load_settings() -> Dict[str, Any]:
    """Прочитати persistent settings (UI-тумблер тощо)."""
    try:
        if SETTINGS_PATH.exists():
            with SETTINGS_PATH.open("r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                merged = _default_settings()
                merged.update(data)
                # table_data_mode завжди з env (не з файла) — bezpieczniej
                merged["table_data_mode"] = _TABLE_DATA_MODE
                return merged
    except Exception as e:
        logger.warning(f"[EventLogger] Failed to load settings: {e}")
    return _default_settings()


def save_settings(new_settings: Dict[str, Any]) -> Dict[str, Any]:
    """Записати нові persistent settings. Повертає актуальний merged state."""
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    _DATA_DIR.mkdir(parents=True, exist_ok=True)

    current = load_settings()
    if "enabled" in new_settings:
        current["enabled"] = bool(new_settings["enabled"])
    # table_data_mode завжди з env — UI не може його переписати

    try:
        with SETTINGS_PATH.open("w", encoding="utf-8") as f:
            json.dump(
                {"enabled": current["enabled"]},
                f,
                ensure_ascii=False,
                indent=2,
            )
    except Exception as e:
        logger.error(f"[EventLogger] Failed to save settings: {e}")

    return current


def is_enabled() -> bool:
    """Чи увімкнена телеметрія зараз (з урахуванням UI-тумблера)."""
    return bool(load_settings().get("enabled", True))


# ==================== REDACTION ====================

def _redact_table_data(td: Any) -> Optional[Dict[str, Any]]:
    """
    td: TableData або None. Повертає dict-редакцію:
      - full mode  → повний dict()
      - redacted   → {rows, cols, headers_sample, sheet_name, content_hash}
    """
    if td is None:
        return None
    if _TABLE_DATA_MODE == "full":
        try:
            return td.dict() if hasattr(td, "dict") else td.model_dump()
        except Exception as e:
            logger.warning(f"[EventLogger] full-mode serialize failed: {e}")
            return {"serialize_error": str(e)}

    try:
        headers = list(getattr(td, "headers", None) or [])
        rows = getattr(td, "rows", None) or []
        cols_count = len(headers)
        rows_count = len(rows)

        # Стабільний hash для де-дуплікації при аналітиці.
        payload = json.dumps(
            {"headers": headers, "rows": rows},
            ensure_ascii=False,
            default=str,
        )
        content_hash = hashlib.sha1(payload.encode("utf-8")).hexdigest()[:16]

        return {
            "rows": rows_count,
            "cols": cols_count,
            "headers_sample": headers[:8],
            "sheet_name": getattr(td, "sheet_name", None),
            "content_hash": content_hash,
        }
    except Exception as e:
        logger.warning(f"[EventLogger] redaction failed: {e}")
        return {"redacted": True, "error": str(e)}


def _redact_selection(sel: Any) -> Optional[Dict[str, Any]]:
    if sel is None:
        return None
    return {
        "address": getattr(sel, "address", None),
        "cell_count": getattr(sel, "cell_count", None),
    }


def _action_to_dict(action: Any) -> Optional[Dict[str, Any]]:
    if action is None:
        return None
    try:
        return action.dict() if hasattr(action, "dict") else action.model_dump()
    except Exception:
        return {"action": getattr(action, "action", "unknown")}


# ==================== WRITE & ROTATION ====================

def _log_file_for_utc(ts: datetime) -> Path:
    return LOG_DIR / f"events-{ts.strftime('%Y-%m-%d')}.jsonl"


async def _cleanup_old_logs() -> None:
    """Видалити файли логів старші за RETENTION_DAYS. Виконуємо не частіше ніж раз на добу."""
    global _last_cleanup_date
    today = datetime.now(timezone.utc).date()
    if _last_cleanup_date == today:
        return
    _last_cleanup_date = today

    cutoff = today - timedelta(days=RETENTION_DAYS)
    try:
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        for p in LOG_DIR.glob("events-*.jsonl"):
            try:
                date_part = p.stem.replace("events-", "")
                file_date = datetime.strptime(date_part, "%Y-%m-%d").date()
                if file_date < cutoff:
                    p.unlink()
                    logger.info(f"[EventLogger] Deleted old log {p.name}")
            except Exception as e:
                logger.warning(f"[EventLogger] Cleanup failed for {p.name}: {e}")
    except Exception as e:
        logger.warning(f"[EventLogger] Cleanup error: {e}")


def _append_line_sync(path: Path, line: str) -> None:
    with path.open("a", encoding="utf-8") as f:
        f.write(line)


async def _append_event(event: Dict[str, Any]) -> None:
    if not is_enabled():
        return
    await _cleanup_old_logs()
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    ts = datetime.now(timezone.utc)
    path = _log_file_for_utc(ts)
    try:
        line = json.dumps(event, ensure_ascii=False, default=str) + "\n"
    except Exception as e:
        logger.warning(f"[EventLogger] Serialize failed: {e}")
        return
    async with _write_lock:
        try:
            await asyncio.to_thread(_append_line_sync, path, line)
        except Exception as e:
            logger.warning(f"[EventLogger] Write failed: {e}")


# ==================== PUBLIC API ====================

def new_event_id() -> str:
    return str(uuid.uuid4())


async def log_request(
    *,
    event_id: str,
    endpoint: str,
    query: str,
    session_id: Optional[str] = None,
    normalized_query: Optional[str] = None,
    table_data: Any = None,
    selection: Any = None,
    platform: Optional[str] = None,
    history_len: int = 0,
    intent: Optional[str] = None,
    tier: Optional[str] = None,
    model: Optional[str] = None,
    latency_ms: Optional[float] = None,
    tokens_used: Optional[int] = None,
    action: Any = None,
    actions: Optional[List[Any]] = None,
    requires_preview: bool = False,
    validation_warnings: Optional[List[str]] = None,
    status: Optional[str] = None,
    answer_preview: Optional[str] = None,
    extra: Optional[Dict[str, Any]] = None,
) -> None:
    """Записати подію `request` — рішення моделі + метадані запиту."""
    if not is_enabled():
        return
    actions_list = actions or ([] if action is None else [action])
    event: Dict[str, Any] = {
        "ts": datetime.now(timezone.utc).isoformat(),
        "type": "request",
        "event_id": event_id,
        "endpoint": endpoint,
        "session_id": session_id,
        "query": query,
        "normalized_query": normalized_query,
        "table_meta": _redact_table_data(table_data),
        "selection": _redact_selection(selection),
        "platform": platform,
        "history_len": history_len,
        "intent": intent,
        "tier": tier,
        "model": model,
        "latency_ms": round(latency_ms, 1) if latency_ms is not None else None,
        "tokens_used": tokens_used,
        "action": _action_to_dict(action),
        "actions_count": len(actions_list),
        "actions": [_action_to_dict(a) for a in actions_list] if len(actions_list) > 1 else None,
        "requires_preview": requires_preview,
        "validation_warnings": validation_warnings or [],
        "status": status,
        "answer_preview": (answer_preview[:300] if isinstance(answer_preview, str) else None),
    }
    if extra:
        event["extra"] = extra
    await _append_event(event)


async def log_feedback(
    *,
    event_id: str,
    outcome: str,  # executed_ok | executed_fail | cancelled | undone | partial
    exec_message: Optional[str] = None,
    step_results: Optional[List[Dict[str, Any]]] = None,
    extra: Optional[Dict[str, Any]] = None,
) -> None:
    """Записати подію `feedback` — результат виконання дії на фронтенді."""
    if not is_enabled():
        return
    event: Dict[str, Any] = {
        "ts": datetime.now(timezone.utc).isoformat(),
        "type": "feedback",
        "event_id": event_id,
        "outcome": outcome,
        "exec_message": exec_message,
        "step_results": step_results,
    }
    if extra:
        event["extra"] = extra
    await _append_event(event)


async def run_startup_cleanup() -> None:
    """Викликається з lifespan-startup: одразу підрізаємо старі логи."""
    global _last_cleanup_date
    _last_cleanup_date = None  # force run
    await _cleanup_old_logs()


def get_stats() -> Dict[str, Any]:
    """Метадані про поточний стан лог-файлів (для debug/моніторингу)."""
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    files = []
    total_bytes = 0
    for p in sorted(LOG_DIR.glob("events-*.jsonl")):
        try:
            sz = p.stat().st_size
            files.append({"name": p.name, "bytes": sz})
            total_bytes += sz
        except Exception:
            pass
    return {
        "enabled": is_enabled(),
        "table_data_mode": _TABLE_DATA_MODE,
        "retention_days": RETENTION_DAYS,
        "log_dir": str(LOG_DIR),
        "files": files,
        "total_bytes": total_bytes,
    }
