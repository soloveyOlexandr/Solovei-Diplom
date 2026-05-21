# app/services/document_store.py
"""Сховище документів: зберігання на диск, чанкінг, ембединг, RAG-пошук."""

import json
import logging
import shutil
import uuid
from datetime import datetime, timezone
from pathlib import Path

import numpy as np
import ollama

from app.config import settings
from app.models.schemas import DocumentInfo
from app.services.file_parser import parse_file, parse_file_to_table, get_file_type

logger = logging.getLogger(__name__)


class DocumentStore:
    """Зберігає один активний документ, підтримує RAG-пошук по ньому."""

    def __init__(self) -> None:
        self._upload_dir = Path(settings.UPLOAD_DIR)
        self._upload_dir.mkdir(parents=True, exist_ok=True)
        self._client = ollama.AsyncClient()

        # Поточний активний документ
        self._current: DocumentInfo | None = None
        self._full_text: str | None = None
        self._table_data: list[list] | None = None  # витягнута таблиця (2D масив)
        self._chunks: list[str] | None = None
        self._embed_matrix: np.ndarray | None = None  # (N, dim)
        self._embed_norms: np.ndarray | None = None

        # Спробувати відновити останній документ з диска
        self._restore_latest()

    # ── Публічний API ────────────────────────────────────────

    async def upload(self, file_bytes: bytes, filename: str) -> DocumentInfo:
        """Завантажити документ: парсинг → чанкінг → ембединг → збереження."""
        file_type = get_file_type(filename)
        if file_type is None:
            raise ValueError(f"Непідтримуваний формат: {filename}")

        full_text = parse_file(file_bytes, filename)
        if not full_text:
            raise ValueError("Не вдалося витягти текст з документа")

        # Програмне витягнення таблиці (без LLM)
        table_data = parse_file_to_table(file_bytes, filename)

        doc_id = uuid.uuid4().hex[:12]
        is_small = len(full_text) <= settings.SMALL_DOC_THRESHOLD_CHARS

        # Чанкінг
        chunks = self._make_chunks(full_text) if not is_small else []

        # Ембединг чанків (тільки для великих документів)
        embeddings: list[list[float]] = []
        if chunks:
            embeddings = await self._embed_texts(chunks)

        # Метадані
        doc_info = DocumentInfo(
            doc_id=doc_id,
            filename=filename,
            file_type=file_type,
            size_bytes=len(file_bytes),
            total_chars=len(full_text),
            total_chunks=len(chunks),
            is_small=is_small,
            uploaded_at=datetime.now(timezone.utc).isoformat(),
        )

        # Зберегти на диск
        self._save_to_disk(doc_id, doc_info, full_text, chunks, embeddings, table_data)

        # Активувати
        self._activate(doc_info, full_text, chunks, embeddings, table_data)

        logger.info(
            "Document uploaded: %s (%d chars, %d chunks, table=%d rows, small=%s)",
            filename, len(full_text), len(chunks), len(table_data), is_small,
        )
        return doc_info

    def get_current(self) -> DocumentInfo | None:
        """Повертає інформацію про поточний документ або None."""
        return self._current

    def get_table_data(self) -> list[list] | None:
        """Повертає витягнуту таблицю з документа або None."""
        return self._table_data if self._table_data else None

    def delete_current(self) -> bool:
        """Видалити поточний документ з пам'яті і диска."""
        if self._current is None:
            return False
        doc_dir = self._upload_dir / self._current.doc_id
        if doc_dir.exists():
            shutil.rmtree(doc_dir)
        self._current = None
        self._full_text = None
        self._table_data = None
        self._chunks = None
        self._embed_matrix = None
        self._embed_norms = None
        return True

    async def get_context(self, query: str) -> str | None:
        """Повертає контекст документа для LLM-запиту.

        Малий документ → повний текст.
        Великий документ → top-K релевантних чанків через RAG.
        """
        if self._current is None:
            return None

        if self._current.is_small:
            return self._full_text

        # RAG: знайти найрелевантніші чанки
        return await self._search_chunks(query)

    # ── Чанкінг ──────────────────────────────────────────────

    def _make_chunks(self, text: str) -> list[str]:
        """Розбити текст на чанки з перекриттям, з перевагою меж абзаців."""
        chunk_size = settings.CHUNK_SIZE_CHARS
        overlap = settings.CHUNK_OVERLAP_CHARS
        chunks = []
        start = 0
        while start < len(text):
            end = start + chunk_size
            if end < len(text):
                # Шукаємо кінець абзацу поблизу end
                newline_pos = text.rfind("\n\n", start + chunk_size // 2, end + overlap)
                if newline_pos != -1:
                    end = newline_pos + 2
            chunk = text[start:end].strip()
            if chunk:
                chunks.append(chunk)
            start = end - overlap if end < len(text) else len(text)
        return chunks

    # ── Ембединг ─────────────────────────────────────────────

    async def _embed_texts(self, texts: list[str]) -> list[list[float]]:
        """Отримати ембединги для списку текстів через Ollama."""
        embeddings = []
        for text in texts:
            resp = await self._client.embed(model=settings.EMBED_MODEL, input=text)
            embeddings.append(resp["embeddings"][0])
        return embeddings

    async def _embed_query(self, query: str) -> np.ndarray:
        """Ембединг одного запиту."""
        resp = await self._client.embed(model=settings.EMBED_MODEL, input=query)
        return np.array(resp["embeddings"][0], dtype=np.float32)

    # ── RAG-пошук ────────────────────────────────────────────

    async def _search_chunks(self, query: str) -> str:
        """Знайти top-K найрелевантніших чанків через cosine similarity."""
        if self._embed_matrix is None or self._chunks is None:
            return ""

        query_vec = await self._embed_query(query)
        query_norm = np.linalg.norm(query_vec)
        if query_norm < 1e-10:
            return ""

        similarities = self._embed_matrix @ query_vec / (self._embed_norms * query_norm)
        top_k = min(settings.RAG_TOP_K, len(self._chunks))
        top_indices = np.argsort(similarities)[-top_k:][::-1]

        parts = []
        for idx in top_indices:
            parts.append(f"[Фрагмент {idx + 1}]\n{self._chunks[idx]}")
        return "\n\n---\n\n".join(parts)

    # ── Збереження/відновлення з диску ────────────────────────

    def _save_to_disk(
        self,
        doc_id: str,
        doc_info: DocumentInfo,
        full_text: str,
        chunks: list[str],
        embeddings: list[list[float]],
        table_data: list[list] | None = None,
    ) -> None:
        doc_dir = self._upload_dir / doc_id
        doc_dir.mkdir(parents=True, exist_ok=True)

        (doc_dir / "metadata.json").write_text(
            doc_info.model_dump_json(indent=2), encoding="utf-8"
        )
        (doc_dir / "full_text.txt").write_text(full_text, encoding="utf-8")
        (doc_dir / "chunks.json").write_text(
            json.dumps(chunks, ensure_ascii=False), encoding="utf-8"
        )
        if table_data:
            (doc_dir / "table_data.json").write_text(
                json.dumps(table_data, ensure_ascii=False), encoding="utf-8"
            )
        if embeddings:
            np.save(str(doc_dir / "embeddings.npy"), np.array(embeddings, dtype=np.float32))

    def _restore_latest(self) -> None:
        """Відновити останній завантажений документ при старті."""
        if not self._upload_dir.exists():
            return
        doc_dirs = sorted(self._upload_dir.iterdir(), key=lambda p: p.stat().st_mtime, reverse=True)
        for doc_dir in doc_dirs:
            meta_path = doc_dir / "metadata.json"
            if not meta_path.exists():
                continue
            try:
                doc_info = DocumentInfo.model_validate_json(meta_path.read_text(encoding="utf-8"))
                full_text = (doc_dir / "full_text.txt").read_text(encoding="utf-8")
                chunks_data = json.loads((doc_dir / "chunks.json").read_text(encoding="utf-8"))
                table_path = doc_dir / "table_data.json"
                table_data = json.loads(table_path.read_text(encoding="utf-8")) if table_path.exists() else []
                emb_path = doc_dir / "embeddings.npy"
                embeddings = np.load(str(emb_path)).tolist() if emb_path.exists() else []
                self._activate(doc_info, full_text, chunks_data, embeddings, table_data)
                logger.info("Restored document: %s", doc_info.filename)
                return
            except Exception as e:
                logger.warning("Failed to restore document from %s: %s", doc_dir, e)

    def _activate(
        self,
        doc_info: DocumentInfo,
        full_text: str,
        chunks: list[str],
        embeddings: list[list[float]],
        table_data: list[list] | None = None,
    ) -> None:
        """Встановити документ як активний в пам'яті."""
        self._current = doc_info
        self._full_text = full_text
        self._table_data = table_data if table_data else None
        self._chunks = chunks if chunks else None
        if embeddings:
            self._embed_matrix = np.array(embeddings, dtype=np.float32)
            self._embed_norms = np.linalg.norm(self._embed_matrix, axis=1)
        else:
            self._embed_matrix = None
            self._embed_norms = None
