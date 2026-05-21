# app/services/workbook_index.py
"""
Multi-sheet workbook RAG index.

When a user has a 12-sheet Excel file and asks «де я записав витрати?»,
we don't want to dump every sheet into the LLM context. Instead, we
keep a per-workbook embedding index:

    workbook_id → list of sheets, each with a single embedding built from
    the sheet's name + headers + 3-5 sample rows.

At query time («витрати», «де я записав…») the index returns the
top-K most relevant sheets via cosine similarity. The ReACT agent
then surfaces those sheet names back to the user.

Storage is in-memory only — surviving while the FastAPI process runs.
That is enough for a single-user Excel add-in. Persistence (sqlite,
disk JSON) is a TODO listed in unresolved_issues.md.
"""

from __future__ import annotations
import asyncio
import logging
import threading
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

import numpy as np

from app.config import settings
from app.models.schemas import WorkbookSheet, WorkbookSearchHit

logger = logging.getLogger(__name__)


# ────────────────────────────────────────────────────────────────────
# Internal record
# ────────────────────────────────────────────────────────────────────

@dataclass
class _SheetRecord:
    """One sheet inside a workbook index."""
    name: str
    headers: List[str]
    sample_rows: List[List[Any]]
    bounds: str
    row_count: int
    col_count: int
    text: str                       # the embedded representation
    embedding: np.ndarray           # 1-D float32

    def to_search_hit(self, score: float) -> WorkbookSearchHit:
        return WorkbookSearchHit(
            sheet_name=self.name,
            score=float(score),
            headers=list(self.headers),
            row_count=self.row_count,
            bounds=self.bounds,
            snippet=_format_snippet(self.headers, self.sample_rows),
        )


def _format_snippet(headers: List[str], rows: List[List[Any]], max_rows: int = 3) -> str:
    """Produce a short textual preview of a sheet for UI / observations."""
    out: List[str] = []
    if headers:
        out.append(" | ".join(str(h) for h in headers[:6]))
    for row in rows[:max_rows]:
        cells = []
        for v in row[:6]:
            sv = "" if v is None else str(v)
            if len(sv) > 18:
                sv = sv[:15] + "…"
            cells.append(sv)
        out.append(" | ".join(cells))
    return " ;; ".join(out)[:250]


# ────────────────────────────────────────────────────────────────────
# Index
# ────────────────────────────────────────────────────────────────────

class WorkbookIndex:
    """
    Process-wide in-memory store. One instance — held by AIService.
    Thread-safe (FastAPI may run multiple coroutines that touch the
    same object via async embed calls — we serialise mutations under
    a lock; lookups don't need it because dict reads are atomic in
    CPython).
    """

    def __init__(self, embed_client: Any, embed_model: Optional[str] = None):
        self._client = embed_client                    # ollama AsyncClient
        self._model = embed_model or settings.EMBED_MODEL
        # workbook_id → list of _SheetRecord
        self._store: Dict[str, List[_SheetRecord]] = {}
        # workbook_id → 2-D matrix of normalized embeddings (for fast cosine)
        self._matrix: Dict[str, np.ndarray] = {}
        self._lock = threading.Lock()

    # ── Build text representation of a sheet ──────────────────────

    @staticmethod
    def _build_sheet_text(sheet: WorkbookSheet) -> str:
        """
        Concatenate sheet name + headers + a few sample rows into ONE string
        for embedding. Why all-in-one: a single embedding per sheet gives
        the simplest searchable unit ("which sheet matches this query?").
        Future improvement: per-row chunks for «in which ROW did I record X».
        """
        parts: List[str] = []
        if sheet.name:
            parts.append(f"sheet: {sheet.name}")
        if sheet.headers:
            parts.append("columns: " + ", ".join(str(h) for h in sheet.headers if h))
        # First few rows — names and content together carry semantic signal
        for row in sheet.sample_rows[:5]:
            cells = [str(c) for c in row[:8] if c is not None and c != ""]
            if cells:
                parts.append("row: " + " | ".join(cells))
        if sheet.row_count:
            parts.append(f"rows: {sheet.row_count}")
        return ". ".join(parts)[:1500]   # cap to avoid token blowup

    # ── Embedding helper ──────────────────────────────────────────

    async def _embed(self, text: str) -> Optional[np.ndarray]:
        """Single-text embedding; returns L2-normalised float32 vector."""
        if not text:
            return None
        try:
            resp = await self._client.embed(model=self._model, input=text)
        except Exception as e:
            logger.warning(f"[WorkbookIndex] embed error: {e}")
            return None
        # Ollama returns {"embeddings": [[...]]}, normalise to numpy
        emb_list = resp.get("embeddings") or []
        if not emb_list or not isinstance(emb_list, list):
            return None
        vec = np.array(emb_list[0], dtype=np.float32)
        norm = np.linalg.norm(vec)
        if norm == 0:
            return None
        return vec / norm

    # ── Index a workbook ──────────────────────────────────────────

    async def index_workbook(
        self,
        workbook_id: str,
        sheets: List[WorkbookSheet],
    ) -> Tuple[int, int]:
        """
        Build (or rebuild) the index for a workbook. Returns
        (indexed_count, skipped_count). Empty/invalid sheets are skipped.

        Each sheet → one embedding. We process sequentially because
        ollama embed endpoint can choke on parallel calls; sequential is
        fast enough (≤500ms per sheet) for typical 5-15-sheet workbooks.
        """
        if not workbook_id:
            return (0, len(sheets))

        records: List[_SheetRecord] = []
        skipped = 0
        for s in sheets:
            # Skip sheets that have neither headers nor sample rows — they
            # would just be a "sheet: name" string, indistinguishable from
            # any other empty sheet, and pollute search results.
            has_data = bool(s.headers) or bool(s.sample_rows)
            if not has_data:
                logger.info(f"[WorkbookIndex] skipping empty sheet {s.name!r}")
                skipped += 1
                continue
            text = self._build_sheet_text(s)
            if not text or len(text) < 10:
                logger.info(f"[WorkbookIndex] skipping sheet {s.name!r} (no text)")
                skipped += 1
                continue
            emb = await self._embed(text)
            if emb is None:
                logger.warning(
                    f"[WorkbookIndex] embedding failed for sheet {s.name!r}"
                )
                skipped += 1
                continue
            records.append(_SheetRecord(
                name=s.name,
                headers=list(s.headers or []),
                sample_rows=list(s.sample_rows or []),
                bounds=s.bounds,
                row_count=s.row_count,
                col_count=s.col_count,
                text=text,
                embedding=emb,
            ))

        with self._lock:
            self._store[workbook_id] = records
            if records:
                # Pre-compute the matrix once for fast cosine lookup
                self._matrix[workbook_id] = np.stack([r.embedding for r in records])
            else:
                self._matrix.pop(workbook_id, None)

        logger.info(
            f"[WorkbookIndex] {workbook_id}: indexed {len(records)} sheets, "
            f"skipped {skipped}"
        )
        return (len(records), skipped)

    # ── Search ───────────────────────────────────────────────────

    async def search(
        self,
        workbook_id: str,
        query: str,
        top_k: int = 3,
        min_score: float = 0.25,
    ) -> List[WorkbookSearchHit]:
        """
        Return top-K sheets matching the query, by cosine similarity to
        the query's embedding. Results below `min_score` are filtered —
        too low means «no real match», showing them confuses users.
        """
        if not workbook_id or not query:
            return []
        records = self._store.get(workbook_id)
        matrix = self._matrix.get(workbook_id)
        if not records or matrix is None or len(records) == 0:
            return []

        q_vec = await self._embed(query)
        if q_vec is None:
            return []

        # All embeddings are L2-normalised → dot product == cosine
        scores = matrix @ q_vec     # shape: (n_sheets,)

        # Sort descending
        order = np.argsort(-scores)
        hits: List[WorkbookSearchHit] = []
        for idx in order[:top_k]:
            score = float(scores[idx])
            if score < min_score:
                break
            hits.append(records[idx].to_search_hit(score))
        return hits

    # ── Inspection helpers ────────────────────────────────────────

    def status(self, workbook_id: str) -> Dict[str, Any]:
        records = self._store.get(workbook_id) or []
        return {
            "workbook_id": workbook_id,
            "sheets_indexed": len(records),
            "sheet_names": [r.name for r in records],
        }

    def has(self, workbook_id: str) -> bool:
        return workbook_id in self._store and bool(self._store[workbook_id])

    def clear(self, workbook_id: str) -> None:
        with self._lock:
            self._store.pop(workbook_id, None)
            self._matrix.pop(workbook_id, None)

    def all_workbook_ids(self) -> List[str]:
        return list(self._store.keys())


# ────────────────────────────────────────────────────────────────────
# Synchronous search wrapper for thinking-tools
# ────────────────────────────────────────────────────────────────────

def format_search_hits(query: str, hits: List[WorkbookSearchHit]) -> str:
    """
    Compact one-string summary used as the observation in ReACT loop.
    """
    if not hits:
        return f"No sheets found matching {query!r}."
    out = [f"Top {len(hits)} sheets matching {query!r}:"]
    for h in hits:
        headers = ", ".join(h.headers[:4]) if h.headers else "(no headers)"
        out.append(
            f"  - «{h.sheet_name}» (score {h.score:.2f}, {h.row_count} rows): "
            f"cols={headers}"
        )
        if h.snippet:
            out.append(f"      preview: {h.snippet[:120]}")
    return "\n".join(out)


def format_all_sheets(index: "WorkbookIndex", workbook_id: str) -> str:
    """
    List ALL indexed sheets in this workbook with their headers and row
    counts. Observation format used by `list_indexed_sheets` thinking tool
    when the user asks «які таблиці у мене є?» — there's no specific query
    to score against, so we return everything in a compact form.
    """
    records = index._store.get(workbook_id) or []
    if not records:
        return (
            f"Workbook {workbook_id!r} has no indexed sheets. "
            "User must click «Index workbook» first."
        )
    out = [f"All {len(records)} indexed sheets in this workbook:"]
    for r in records:
        headers = ", ".join(str(h) for h in r.headers[:6]) if r.headers else "(no headers)"
        out.append(
            f"  - «{r.name}» ({r.row_count} rows × {r.col_count} cols, "
            f"bounds {r.bounds}): {headers}"
        )
    return "\n".join(out)
