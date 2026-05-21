# app/services/intent_classifier.py
"""
Embedding-based Intent Classifier.
Порівнює запит користувача з прикладами через cosine similarity (numpy).
Визначає яку дію виконати без LLM tool calling.
"""
import logging
import numpy as np
import ollama
from typing import List, Dict, Optional, Tuple

from app.models.excel_functions import EXCEL_FUNCTIONS

logger = logging.getLogger(__name__)

EMBED_MODEL = "nomic-embed-text"

# Questions and analysis requests that should NOT trigger direct actions.
# These go to LLM for a text response.
NO_ACTION_EXAMPLES = [
    # Analysis / summary requests
    "Підсумуй основні показники з цієї таблиці",
    "Проаналізуй дані та знайди цікаві тренди",
    "Які формули можна використати для аналізу цих даних?",
    "Розкажи про ці дані",
    "Що ти можеш порадити щодо цієї таблиці?",
    "Опиши структуру цих даних",
    "Опиши таблицю, яку маємо на даний момент",
    "Опиши таблицю",
    "Опиши що є в таблиці",
    "Розкажи що зараз у таблиці",
    "Опиши дані",
    "Які висновки можна зробити з цих даних?",
    "Поясни що означають ці числа",
    "Поясни цю таблицю",
    "Дай рекомендації щодо оформлення",
    "Як покращити цю таблицю?",
    "Допоможи розібратися з цими даними",
    "Що означає ця формула?",
    "Summarize this data",
    "What insights can you find?",
    "Explain this table",
    "Describe the current table",
    "Describe what is in the table",
    "What does this data mean?",
    # Questions about data
    "Що тут є?",
    "Що в цій таблиці?",
    "Що зараз у таблиці?",
    "Які дані тут є?",
    "Скільки тут рядків?",
    "Яка структура таблиці?",
    "Розкажи про колонки",
    "Що означає колонка B?",
    "Який найбільший показник?",
    "Де найменше значення?",
    "Порівняй ці дані",
    "Знайди аномалії",
    "Чи є дублікати?",
    "Яка тенденція?",
    "What columns are there?",
    "How many rows?",
    "Are there any patterns?",
    # Greetings / general
    "Привіт",
    "Дякую",
    "Допоможи",
    "Що ти вмієш?",
    "Як справи?",
    "Хто ти?",
    "Що ти можеш робити?",
    "Hello",
    "Thank you",
    "Help me",
]


#EXAMPLE ENTRY

class ExampleEntry:
    """One example query with its action and params."""
    __slots__ = ("query", "action", "params")

    def __init__(self, query: str, action: str, params: dict):
        self.query = query
        self.action = action
        self.params = params


#CLASSIFIER

class IntentClassifier:
    """
    Embedding-based intent classifier.
    At startup, precomputes embeddings for all examples from EXCEL_FUNCTIONS.
    At runtime, finds the closest example via vectorized cosine similarity (numpy).
    """

    def __init__(self):
        self.examples: List[ExampleEntry] = []
        self._loaded = False
        self._embed_matrix: Optional[np.ndarray] = None
        self._embed_norms: Optional[np.ndarray] = None
        self._async_client = ollama.AsyncClient()

    def load(self) -> None:
        """Precompute embeddings for all examples. Call once at startup (sync)."""
        if self._loaded:
            return

        # Collect all example queries
        queries: List[str] = []
        meta: List[Tuple[str, dict]] = []  # (action_name, params)

        for func in EXCEL_FUNCTIONS:
            for ex in func.get("examples", []):
                queries.append(ex["query"])
                meta.append((ex["action"], ex.get("params", {})))

        # Add no-action examples (questions, analysis, greetings)
        for q in NO_ACTION_EXAMPLES:
            queries.append(q)
            meta.append(("no_action", {}))

        if not queries:
            logger.warning("[IntentClassifier] No examples found in EXCEL_FUNCTIONS")
            return

        logger.info(f"[IntentClassifier] Computing embeddings for {len(queries)} examples...")

        # Batch embed all queries at once (sync — runs once at startup)
        response = ollama.embed(model=EMBED_MODEL, input=queries)
        embeddings = response["embeddings"]

        # Store as numpy matrix for vectorized cosine similarity
        self._embed_matrix = np.array(embeddings, dtype=np.float32)
        self._embed_norms = np.linalg.norm(self._embed_matrix, axis=1)

        for query, (action, params) in zip(queries, meta):
            self.examples.append(ExampleEntry(
                query=query,
                action=action,
                params=params,
            ))

        self._loaded = True
        logger.info(
            f"[IntentClassifier] Loaded {len(self.examples)} examples "
            f"({self._embed_matrix.shape[1]}d vectors)"
        )

    async def classify(
        self,
        query: str,
        top_k: int = 5,
    ) -> Optional[Dict]:
        """
        Classify user query via weighted voting over all examples.

        Instead of just picking the single closest example, we aggregate
        similarity scores per action across ALL examples.  This makes the
        classifier robust to individual noisy examples.

        Returns dict with:
            action: str              — best action (by aggregated score)
            confidence: float        — aggregated score for the best action
            matched_query: str       — single closest example query
            matched_params: dict     — its params (for Tier-1 regex hint)
            top_matches: list        — top actions with aggregated scores
            ambiguous: bool          — True when top-2 actions are very close
            alternatives: list[str]  — other plausible actions (for multi-tool fallback)

        Returns None if classifier is not loaded.
        """
        if not self._loaded or not self.examples:
            return None

        # Embed user query (async — non-blocking)
        response = await self._async_client.embed(model=EMBED_MODEL, input=query)
        query_vec = np.array(response["embeddings"][0], dtype=np.float32)
        query_norm = np.linalg.norm(query_vec)

        if query_norm == 0:
            return None

        # Vectorized cosine similarity: single matrix-vector multiply
        similarities = self._embed_matrix @ query_vec / (self._embed_norms * query_norm)

        #Weighted voting: aggregate per action
        # For each action, take the MAX similarity among its examples
        # plus a small bonus from the 2nd-best example (diversity signal).
        action_best: Dict[str, float] = {}      # action → max similarity
        action_second: Dict[str, float] = {}     # action → 2nd best similarity
        action_best_idx: Dict[str, int] = {}     # action → index of best example

        for i, ex in enumerate(self.examples):
            sim = float(similarities[i])
            a = ex.action
            if a not in action_best or sim > action_best[a]:
                action_second[a] = action_best.get(a, 0.0)
                action_best[a] = sim
                action_best_idx[a] = i
            elif a not in action_second or sim > action_second[a]:
                action_second[a] = sim

        # Aggregated score = max_sim + 0.15 * second_sim  (rewards consistent matches)
        SECOND_WEIGHT = 0.15
        action_scores: Dict[str, float] = {}
        for a in action_best:
            action_scores[a] = action_best[a] + SECOND_WEIGHT * action_second.get(a, 0.0)

        # Sort actions by aggregated score (descending)
        sorted_actions = sorted(action_scores.items(), key=lambda x: -x[1])

        best_action = sorted_actions[0][0]
        best_score = sorted_actions[0][1]
        best_idx = action_best_idx[best_action]
        best_ex = self.examples[best_idx]
        best_raw_sim = action_best[best_action]

        #Ambiguity detection
        # If top-2 actions are very close, flag as ambiguous
        ambiguous = False
        alternatives = []
        AMBIGUITY_DELTA = 0.04  # if gap < 4%, it's ambiguous

        if len(sorted_actions) >= 2:
            second_action = sorted_actions[1][0]
            second_score = sorted_actions[1][1]
            gap = best_score - second_score

            if gap < AMBIGUITY_DELTA and second_action != "no_action":
                ambiguous = True

            # Collect alternatives: actions within 8% of the best
            for a, s in sorted_actions[1:4]:
                if a != "no_action" and (best_score - s) < 0.08:
                    alternatives.append(a)

        #Build top_matches (per-action, not per-example)
        top_matches = [
            {
                "action": a,
                "query": self.examples[action_best_idx[a]].query,
                "confidence": round(action_best[a], 4),
                "aggregated": round(s, 4),
            }
            for a, s in sorted_actions[:top_k]
        ]

        logger.info(
            f"[IntentClassifier] Query: '{query}' → "
            f"action={best_action} (raw={best_raw_sim:.3f}, agg={best_score:.3f}), "
            f"matched='{best_ex.query}'"
            f"{', AMBIGUOUS with ' + str(alternatives) if ambiguous else ''}"
        )

        return {
            "action": best_action,
            "confidence": round(best_raw_sim, 4),
            "aggregated_score": round(best_score, 4),
            "matched_query": best_ex.query,
            "matched_params": best_ex.params,
            "top_matches": top_matches,
            "ambiguous": ambiguous,
            "alternatives": alternatives,
        }
