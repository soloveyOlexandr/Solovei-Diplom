# app/services/docs_store.py
"""
DocsStore — RAG-сховище для офіційної документації Excel (teacher mode).

Відрізняється від KnowledgeBase тим, що:
- Дані НЕ хардкодяться, а читаються з backend/app/data/excel_docs.json
- Ембединги кешуються на диск (excel_docs_embeddings.npy) — щоб не рахувати тисячі
  векторів на кожен старт backend
- Scope — розлога документація MS Learn (EN + UK), розбита на чанки по ~800 токенів
- Використовується виключно в teacher mode (окремий endpoint /api/ask), НЕ в Tier 3
  звичайного чату.
"""
from __future__ import annotations

import json
import logging
from pathlib import Path
from typing import Dict, List, Optional

import numpy as np
import ollama

from app.config import settings

logger = logging.getLogger(__name__)

# Шляхи до даних. Директорія backend/app/data/ створюється скриптами scripts/.
_DATA_DIR = Path(__file__).resolve().parent.parent / "data"
_DOCS_JSON = _DATA_DIR / "excel_docs.json"
_DOCS_EMBEDDINGS = _DATA_DIR / "excel_docs_embeddings.npy"


class DocsStore:
    """Embedding-based retrieval поверх офіційної документації Excel."""

    def __init__(self):
        self._loaded: bool = False
        self._entries: List[Dict] = []
        self._embed_matrix: Optional[np.ndarray] = None
        self._embed_norms: Optional[np.ndarray] = None
        self._async_client = ollama.AsyncClient()

    # ----------------------- loading -----------------------

    def load(self) -> None:
        """
        Завантажити чанки документації та їх ембединги з диска.
        Якщо файлів немає — вважаємо, що teacher mode ще не підготовлено,
        і залишаємо пусте сховище (retrieve поверне []).
        """
        if self._loaded:
            return

        if not _DOCS_JSON.exists():
            logger.warning(
                "[DocsStore] %s не знайдено. "
                "Запусти `python -m scripts.fetch_excel_docs` щоб скачати документацію.",
                _DOCS_JSON,
            )
            self._loaded = True
            return

        try:
            with _DOCS_JSON.open("r", encoding="utf-8") as f:
                raw = json.load(f)
        except Exception as e:
            logger.error(f"[DocsStore] Не вдалося прочитати {_DOCS_JSON}: {e}")
            self._loaded = True
            return

        # Формат запису: {id, lang, title, url, section, content}
        self._entries = [e for e in raw if isinstance(e, dict) and e.get("content")]

        if not self._entries:
            logger.warning("[DocsStore] JSON порожній — teacher mode не матиме контексту")
            self._loaded = True
            return

        # Спробувати завантажити кеш ембедингів
        if _DOCS_EMBEDDINGS.exists():
            try:
                matrix = np.load(_DOCS_EMBEDDINGS)
                if matrix.shape[0] == len(self._entries):
                    self._embed_matrix = matrix.astype(np.float32, copy=False)
                    self._embed_norms = np.linalg.norm(self._embed_matrix, axis=1)
                    self._loaded = True
                    logger.info(
                        "[DocsStore] Завантажено %d чанків + ембединги з кешу (%dd)",
                        len(self._entries), self._embed_matrix.shape[1]
                    )
                    return
                else:
                    logger.warning(
                        "[DocsStore] Розмір кешу (%d) != кількість чанків (%d) → перерахунок",
                        matrix.shape[0], len(self._entries),
                    )
            except Exception as e:
                logger.warning(f"[DocsStore] Не вдалося прочитати кеш ембедингів: {e}")

        # Фолбек: рахуємо ембединги на льоту (повільно; має робити scripts/build_docs_index)
        logger.info(
            "[DocsStore] Обчислення ембедингів для %d чанків (це може зайняти час)...",
            len(self._entries),
        )
        search_texts = [self._search_text(e) for e in self._entries]
        try:
            response = ollama.embed(model=settings.EMBED_MODEL, input=search_texts)
            self._embed_matrix = np.array(response["embeddings"], dtype=np.float32)
            self._embed_norms = np.linalg.norm(self._embed_matrix, axis=1)
            # Зберегти кеш для наступних запусків
            try:
                _DATA_DIR.mkdir(parents=True, exist_ok=True)
                np.save(_DOCS_EMBEDDINGS, self._embed_matrix)
                logger.info(f"[DocsStore] Кеш ембедингів збережено: {_DOCS_EMBEDDINGS}")
            except Exception as e:
                logger.warning(f"[DocsStore] Не вдалося зберегти кеш: {e}")
            self._loaded = True
            logger.info(
                "[DocsStore] Готово: %d чанків (%dd)",
                len(self._entries), self._embed_matrix.shape[1],
            )
        except Exception as e:
            logger.error(f"[DocsStore] Помилка обчислення ембедингів: {e}")
            self._entries = []
            self._loaded = True

    @staticmethod
    def _search_text(entry: Dict) -> str:
        """Текст, що йде в ембединг: title + section + перші ~400 символів контенту."""
        title = entry.get("title", "")
        section = entry.get("section", "")
        content = entry.get("content", "")[:400]
        return f"{title}. {section}. {content}".strip()

    # ----------------------- retrieval -----------------------

    async def retrieve(
        self,
        query: str,
        top_k: int = 5,
        min_similarity: float = 0.25,
    ) -> List[Dict]:
        """Знайти top-k найрелевантніших чанків документації для запиту."""
        if not self._loaded or not self._entries or self._embed_matrix is None:
            return []

        try:
            response = await self._async_client.embed(
                model=settings.EMBED_MODEL, input=query
            )
            query_vec = np.array(response["embeddings"][0], dtype=np.float32)
        except Exception as e:
            logger.error(f"[DocsStore] Embed query failed: {e}")
            return []

        query_norm = float(np.linalg.norm(query_vec))
        if query_norm == 0:
            return []

        similarities = self._embed_matrix @ query_vec / (self._embed_norms * query_norm)

        n = len(self._entries)
        if top_k >= n:
            top_indices = np.argsort(similarities)[::-1]
        else:
            top_indices = np.argpartition(similarities, -top_k)[-top_k:]
            top_indices = top_indices[np.argsort(similarities[top_indices])[::-1]]

        results: List[Dict] = []
        for idx in top_indices[:top_k]:
            sim = float(similarities[idx])
            if sim < min_similarity:
                break
            entry = self._entries[idx]
            results.append({
                "id": entry.get("id"),
                "lang": entry.get("lang", "en"),
                "title": entry.get("title", ""),
                "section": entry.get("section", ""),
                "url": entry.get("url", ""),
                "content": entry.get("content", ""),
                "similarity": round(sim, 4),
            })

        if results:
            logger.info(
                "[DocsStore] Query: '%s' → %d hits, best: '%s' (%.3f)",
                query[:60], len(results), results[0]["title"], results[0]["similarity"],
            )
        return results

    def format_context(self, entries: List[Dict], max_chars: int = 4000) -> str:
        """
        Сформувати блок контексту для system prompt teacher mode.
        Обрізає загальний обсяг до max_chars, щоб вміщатися в num_ctx.
        """
        if not entries:
            return ""

        parts: List[str] = ["## Джерела з документації Excel:"]
        used = len(parts[0])
        for e in entries:
            header = f"\n### {e['title']}"
            if e.get("section"):
                header += f" — {e['section']}"
            block = f"{header}\n{e['content']}\n[Джерело: {e.get('url', 'Microsoft Learn')}]"
            if used + len(block) > max_chars:
                break
            parts.append(block)
            used += len(block)
        return "\n".join(parts)

    # ----------------------- stats -----------------------

    def stats(self) -> Dict:
        return {
            "loaded": self._loaded,
            "entries": len(self._entries),
            "dim": int(self._embed_matrix.shape[1]) if self._embed_matrix is not None else 0,
            "languages": sorted({e.get("lang", "?") for e in self._entries}),
        }
