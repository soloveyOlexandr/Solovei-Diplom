# app/services/query_normalizer.py
"""
Гібридний нормалізатор запитів.
Ланцюжок: keyboard layout fix → synonyms → range patterns → value patterns → LLM rewriter (optional).
Всі regex-патерни прекомпільовані при імпорті модуля.
"""
import re
import ollama
import logging
from typing import Tuple, Optional
from app.config import settings

logger = logging.getLogger(__name__)


# ==================== KEYBOARD LAYOUT ====================
# English QWERTY → Ukrainian ЙЦУКЕН

_EN_CHARS = "qwertyuiop[]asdfghjkl;'zxcvbnm,./`QWERTYUIOP{}ASDFGHJKL:\"ZXCVBNM<>?~"
_UA_CHARS = "йцукенгшщзхїфівапролджєячсмитьбю.ёЙЦУКЕНГШЩЗХЇФІВАПРОЛДЖЄЯЧСМИТЬБЮ,Ё"
EN_TO_UA = str.maketrans(_EN_CHARS, _UA_CHARS)

# Маркерні слова — якщо після транслітерації вони з'являються, значить розкладка була неправильна
_UA_MARKER_WORDS = [
    "заповни", "запиши", "зроби", "видали", "створи", "додай",
    "напиши", "введи", "встав", "очисти", "формул", "стовп",
    "рядок", "рядки", "колонк", "клітин", "комірк", "значенн",
    "число", "текст", "діапазон", "відсортуй", "фільтр", "графік",
    "середн", "підрахуй", "порахуй", "покажи", "прочитай",
]

_CYRILLIC_RE = re.compile(r'[а-яА-ЯіїєґІЇЄҐ]')
_LATIN_RE = re.compile(r'[a-zA-Z]')


# ==================== SYNONYMS ====================
# Ключ — фраза-синонім (lowercase), значення — канонічна форма.
# Довші фрази йдуть першими, щоб "зроби жирним" не перетворилося через "зроби".

ACTION_SYNONYMS = [
    # Multi-word (order matters: longer first)
    # Protected phrases: prevent single-word "встав"→"заповни" from firing
    ("встав рядок",    "встав рядок"),     # protect insert_row
    ("встав стовпчик", "встав стовпчик"),  # protect insert_column context
    ("встав стовпець", "встав стовпець"),  # protect insert_column context
    ("встав колонку",  "встав колонку"),   # protect insert_column context
    ("встав стовп",    "встав стовп"),     # protect insert_column (short form)
    ("встав колонк",   "встав колонк"),    # protect insert_column (short form)
    ("зроби жирним",   "відформатуй жирним"),
    ("зроби курсивом", "відформатуй курсивом"),
    ("виділи жирним",  "відформатуй жирним"),
    ("зміни колір",    "відформатуй колір"),
    ("зміни шрифт",    "відформатуй шрифт"),
    ("побудуй графік", "створи діаграму"),
    ("створи графік",  "створи діаграму"),
    ("зроби графік",   "створи діаграму"),
    ("намалюй графік", "створи діаграму"),
    ("побудуй діаграму", "створи діаграму"),
    ("додай значення", "заповни"),
    # Single-word verbs
    ("запиши",   "заповни"),
    ("введи",    "заповни"),
    ("вставь",   "заповни"),
    ("встав",    "заповни"),
    ("внеси",    "заповни"),
    ("поставь",  "заповни"),
    ("постав",   "заповни"),
    ("помісти",  "заповни"),
    ("розмісти", "заповни"),
    ("напиши",   "заповни"),
    ("впиши",    "заповни"),
    ("прибери",  "видали"),
    ("зітри",    "видали"),
    ("вилучи",   "видали"),
    ("очисти",   "видали"),
    ("посортуй", "відсортуй"),
    ("сортуй",   "відсортуй"),
    ("сортируй", "відсортуй"),
    ("зафарбуй", "відформатуй колір фону"),
    ("пофарбуй", "відформатуй колір фону"),
]

# Precompile synonym patterns (done once at import time)
_COMPILED_SYNONYMS = [
    (
        re.compile(r'(?<!\w)' + re.escape(syn) + r'(?!\w)', re.IGNORECASE | re.UNICODE),
        canonical,
    )
    for syn, canonical in ACTION_SYNONYMS
]


# ==================== RANGE PATTERNS ====================
# Regex + lambda-заміна.  Кожен патерн перетворює природну мову на "діапазон X:Y".

_RANGE_PATTERNS_RAW = [
    # "стовпчик A від 1 до 50 рядка" / "стовпець B від рядка 3 до рядка 200"
    (
        r'стовп(?:чик|ець|ця|ці)?\s+([A-Za-z]{1,3})\s+від\s+(?:рядка\s+)?(\d+)\s+до\s+(?:рядка\s+)?(\d+)(?:\s*рядк[іаув]?)?',
        lambda m: f'діапазон {m.group(1).upper()}{m.group(2)}:{m.group(1).upper()}{m.group(3)}'
    ),
    # "колонку A від 1 до 50"
    (
        r'колонк[уіа]\s+([A-Za-z]{1,3})\s+від\s+(?:рядка\s+)?(\d+)\s+до\s+(?:рядка\s+)?(\d+)',
        lambda m: f'діапазон {m.group(1).upper()}{m.group(2)}:{m.group(1).upper()}{m.group(3)}'
    ),
    # "рядок 5 від A до Z"
    (
        r'рядо?к\s+(\d+)\s+від\s+([A-Za-z]{1,3})\s+до\s+([A-Za-z]{1,3})',
        lambda m: f'діапазон {m.group(2).upper()}{m.group(1)}:{m.group(3).upper()}{m.group(1)}'
    ),
    # "від A1 до A50"
    (
        r'від\s+([A-Za-z]{1,3}\d+)\s+до\s+([A-Za-z]{1,3}\d+)',
        lambda m: f'діапазон {m.group(1).upper()}:{m.group(2).upper()}'
    ),
    # "стовпчик A рядки 1-50" / "стовпчик B рядки 10–200"
    (
        r'стовп(?:чик|ець|ця|ці)?\s+([A-Za-z]{1,3})\s+рядки\s+(\d+)\s*[-–—]\s*(\d+)',
        lambda m: f'діапазон {m.group(1).upper()}{m.group(2)}:{m.group(1).upper()}{m.group(3)}'
    ),
    # "колонку A рядки 1-50"
    (
        r'колонк[уіа]\s+([A-Za-z]{1,3})\s+рядки\s+(\d+)\s*[-–—]\s*(\d+)',
        lambda m: f'діапазон {m.group(1).upper()}{m.group(2)}:{m.group(1).upper()}{m.group(3)}'
    ),
]

# Precompile range patterns
_COMPILED_RANGES = [
    (re.compile(pattern, re.IGNORECASE), replacement)
    for pattern, replacement in _RANGE_PATTERNS_RAW
]


# ==================== VALUE PATTERNS ====================

_VALUE_PATTERNS_RAW = [
    (r'числом\s+(\S+)',             r'значенням \1'),
    (r'текстом\s+(.+?)(?:\s*$)',    r'значенням \1'),
    (r'словом\s+(\S+)',             r'значенням \1'),
    (r'нулями',                     'значенням 0'),
    (r'нулем',                      'значенням 0'),
]

# Precompile value patterns
_COMPILED_VALUES = [
    (re.compile(pattern, re.IGNORECASE), replacement)
    for pattern, replacement in _VALUE_PATTERNS_RAW
]


# ==================== LLM REWRITER PROMPT ====================

_LLM_REWRITE_PROMPT = """Rewrite the user's Excel command into a clearer form.

Rules:
- If a column + row range is mentioned, convert to range notation: "column A rows 1 to 50" → "range A1:A50"
- If a row + column range is mentioned, convert similarly: "row 3 from A to F" → "range A3:F3"
- Keep the user's language (Ukrainian/English)
- Keep all values and cell references exactly as-is
- Reply with ONLY the rewritten command, nothing else
- If the command is already clear — return it unchanged

Command: {query}
Rewritten:"""


# ==================== LLM REWRITE TRIGGERS ====================
# Якщо після rule-based нормалізації в запиті все ще є ці слова — викликаємо LLM

_AMBIGUOUS_MARKERS = [
    'весь стовп', 'всю колонк', 'весь рядок', 'всі рядки', 'усі рядки',
    'кожн', 'порожн', 'непорожн',
    'все від', 'усе від',
]

_HAS_RANGE_RE = re.compile(r'[A-Za-z]{1,3}\d+:[A-Za-z]{1,3}\d+')
_LLM_CLEANUP_QUOTES_RE = re.compile(r'^["\']|["\']$')
_LLM_CLEANUP_REWRITTEN_RE = re.compile(r'^Rewritten:\s*', re.IGNORECASE)
_LLM_CLEANUP_REWRITTEN_UA_RE = re.compile(r'^Переписаний запит:\s*', re.IGNORECASE)
_THINK_BLOCK_RE = re.compile(r'<think>.*?</think>', re.DOTALL)


# ==================== NORMALIZER CLASS ====================

class QueryNormalizer:
    """
    Гібридний нормалізатор запитів.
    Layer 1 — швидкі regex-правила (~0 ms).
    Layer 2 — LLM-переписувач (тільки якщо правила не впоралися).
    """

    def __init__(self, use_llm_rewriter: bool = True):
        self.use_llm_rewriter = use_llm_rewriter
        self._async_client = ollama.AsyncClient()
        self.model = settings.OLLAMA_MODEL

    async def normalize(self, query: str) -> Tuple[str, bool]:
        """
        Нормалізує запит (async для підтримки LLM rewriter).
        Returns (normalized_query, was_modified).
        """
        original = query.strip()
        query = original

        # ── Layer 1: Deterministic rules ──────────────────────
        query = self._fix_layout(query)
        query = self._apply_synonyms(query)
        query = self._normalize_ranges(query)
        query = self._normalize_values(query)

        rules_modified = (query != original)
        if rules_modified:
            logger.info(f"[Normalizer/rules] '{original}' → '{query}'")

        # ── Layer 2: LLM rewriter (optional) ──────────────────
        if self.use_llm_rewriter and self._needs_llm_rewrite(query):
            rewritten = await self._llm_rewrite(query)
            if rewritten and rewritten != query:
                logger.info(f"[Normalizer/LLM] '{query}' → '{rewritten}'")
                return rewritten, True

        return query, rules_modified

    # ── Private: layout fix ─────────────────────────────────

    def _fix_layout(self, text: str) -> str:
        """Detect and fix wrong keyboard layout (EN typed instead of UA)."""
        if _CYRILLIC_RE.search(text):
            return text  # Already Cyrillic — nothing to fix

        if not _LATIN_RE.search(text):
            return text

        translated = text.translate(EN_TO_UA)
        lower = translated.lower()

        if any(word in lower for word in _UA_MARKER_WORDS):
            logger.info(f"[Normalizer/layout] Detected wrong layout: '{text}' → '{translated}'")
            return translated

        return text

    # ── Private: synonyms ───────────────────────────────────

    @staticmethod
    def _apply_synonyms(text: str) -> str:
        """Replace action synonyms with canonical forms (one replacement per query)."""
        for pattern, canonical in _COMPILED_SYNONYMS:
            if pattern.search(text):
                text = pattern.sub(canonical, text, count=1)
                break  # One action verb replacement per query
        return text

    # ── Private: range normalization ────────────────────────

    @staticmethod
    def _normalize_ranges(text: str) -> str:
        """Convert natural-language ranges to standard A1:B2 notation."""
        for pattern, replacement in _COMPILED_RANGES:
            text = pattern.sub(replacement, text)
        return text

    # ── Private: value normalization ────────────────────────

    @staticmethod
    def _normalize_values(text: str) -> str:
        """Normalize value expressions."""
        for pattern, replacement in _COMPILED_VALUES:
            text = pattern.sub(replacement, text)
        return text

    # ── Private: LLM rewriter ──────────────────────────────

    @staticmethod
    def _needs_llm_rewrite(query: str) -> bool:
        """Decide if query still needs LLM rewriting after rules."""
        # Already has explicit range — probably fine
        if _HAS_RANGE_RE.search(query):
            return False

        # Very short queries — don't rewrite
        if len(query.split()) <= 3:
            return False

        # Check for ambiguous markers
        lower = query.lower()
        return any(marker in lower for marker in _AMBIGUOUS_MARKERS)

    async def _llm_rewrite(self, query: str) -> Optional[str]:
        """Call LLM to rewrite query into canonical form (async)."""
        try:
            prompt = _LLM_REWRITE_PROMPT.format(query=query)

            response = await self._async_client.chat(
                model=self.model,
                messages=[{'role': 'user', 'content': prompt}],
                options={
                    'temperature': 0.1,
                    'num_ctx': 1024,
                    'num_predict': 150,
                }
            )

            result = response['message']['content'].strip()

            # Clean up common LLM artifacts
            result = _LLM_CLEANUP_QUOTES_RE.sub('', result)
            result = _LLM_CLEANUP_REWRITTEN_RE.sub('', result)
            result = _LLM_CLEANUP_REWRITTEN_UA_RE.sub('', result)
            result = _THINK_BLOCK_RE.sub('', result).strip()

            # Sanity check: not empty, not way too long
            if result and len(result) < len(query) * 3:
                return result

            return None

        except Exception as e:
            logger.warning(f"[Normalizer/LLM] Rewrite failed: {e}")
            return None
