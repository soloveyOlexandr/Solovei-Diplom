# app/services/react_executor.py
"""
ReACT (Reasoning + Acting) executor for multi-step user requests.

Loop:
    [user query] → THOUGHT → ACTION → OBSERVATION → THOUGHT → ... → FINAL_PLAN

The LLM has two kinds of tools:
  - THINKING tools (server-side, see react_tools.py) — read the table,
    count things, generate sequences. They produce short observations.
  - ACTION tools (existing Excel actions like write_cell, fill_range,
    apply_formula, apply_color, etc.) — these are NOT executed during the
    loop. They are appended to a plan. After the loop, the plan is
    returned as a composite preview; the user confirms; the client
    executes atomically.

This keeps the loop entirely on the server (no Excel round-trips) while
still giving the LLM real observations from the user's data.

Strict step-limit and observation-size caps are critical to keep tokens
bounded — see config.REACT_*.
"""

from __future__ import annotations
import asyncio
import json
import logging
import re
import time
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

from app.config import settings
from app.models.schemas import TableData
from app.models.excel_functions import EXCEL_FUNCTIONS, AVAILABLE_FUNCTION_NAMES
from app.services.react_tools import (
    THINKING_TOOLS,
    call_thinking_tool,
    cap_observation,
)

logger = logging.getLogger(__name__)


# Detect language for prompt localisation (kept local — duplicated tiny helper
# instead of importing from ai_service to avoid circular imports).
def _detect_lang_simple(text: str) -> str:
    if not text:
        return "uk"
    cyrillic = sum(1 for c in text if 0x0400 <= ord(c) <= 0x04FF)
    latin = sum(1 for c in text if c.isascii() and c.isalpha())
    return "uk" if cyrillic >= latin else "en"


# ────────────────────────────────────────────────────────────────────────
# Activation detector
# ────────────────────────────────────────────────────────────────────────

# Words that signal a multi-step intent.
_MULTI_STEP_CUES = [
    "потім", "після цього", "після того", "затим", "далі",
    " і ", " та ", " й ", " then ", " and then ", " after that ",
]

# Action verbs (non-exhaustive). 2+ → multi-action signal.
_ACTION_VERBS = [
    "видали", "запиши", "встав", "введи", "заповни", "очисти",
    "зафарбуй", "замалюй", "розфарбуй", "пофарбуй", "виділи",
    "обчисли", "застосуй", "додай", "знайди",
    "delete", "write", "fill", "clear", "color", "highlight",
    "find", "calculate", "apply", "add",
]

# Generative requests that almost always benefit from ReACT.
_GENERATIVE_CUES = [
    # Sequences
    "фібоначч", "fibonacci",
    "послідовніст", "sequence",
    "випадков", "random",
    "алфавіт", "alphabet",
    "арифметичн", "геометричн", "arithmetic", "geometric",
    "прост числ", "primes",
    "квадрат", "square num",
    "кратн",  # «кратні 7» → multiples
    "степен", "powers of",
    "факторіал", "factorial",
    # Cleanup / re-organize. Many phrasings — users seldom say the same thing twice.
    "приведи до ладу", "приведіть до ладу", "приведи в порядок",
    "впорядкуй", "впорядкуйте",
    "наведи порядок", "навести порядок",
    "виправ таблиц", "виправити таблиц", "виправ", "поправ",
    "почисти таблиц", "очисти таблиц", "почистити таблиц", "прибери в таблиц",
    "оптиміз", "оптимізуй",
    "помилки в таблиц", "виправити помилки",
    "structure the table", "tidy", "tidy up", "clean up",
    "fix the table", "fix the data", "fix this",
    "organize", "organise",
    # Summary / aggregate write
    "підсумк", "запиши підсумк", "summary",
    "статистик", "stats",
    # Multi-sheet workbook search — «де я записав витрати?»
    "де я записав", "де я зберіг", "де знаходиться", "де лежить",
    "на якому листі", "в якому листі", "в якому аркуші", "на якому аркуші",
    "де записані", "де я зберігав", "де у мене", "знайди лист", "пошукай лист",
    "where did i", "which sheet", "find sheet", "search workbook",
    # List-all-sheets — «які таблиці у мене?», «що на аркушах?»
    "які таблиці", "які листи", "які аркуші",
    "список таблиць", "список листів", "список аркушів",
    "що у мене в листах", "що на аркушах", "що в книзі", "що в файлі",
    "покажи листи", "покажи аркуші", "покажи таблиці",
    "перелік таблиць", "перелік листів", "перелік аркушів",
    "таблиці в книзі", "таблиці на аркушах", "таблиці у книзі",
    "all sheets", "list sheets", "list tables", "show sheets",
    "show tables", "what tables", "what sheets", "all tables",
    "які таблиці записані", "як таблиці", "які в мене таблиці",
]


def is_react_candidate(query: str) -> bool:
    """
    Heuristic: is this a multi-step query that should use ReACT instead of
    one-shot Tier 2?

    Returns True when:
      - REACT_ENABLED config flag is on, AND
      - the query contains a multi-step cue + ≥2 action verbs, OR
      - the query contains a generative cue (sequences, "fix the table"…)
    """
    if not settings.REACT_ENABLED:
        return False
    q = (query or "").lower()
    if not q.strip():
        return False

    # Generative — strong signal alone
    if any(cue in q for cue in _GENERATIVE_CUES):
        return True

    # Multi-step + multiple actions
    multi_step = any(cue in q for cue in _MULTI_STEP_CUES)
    n_actions = sum(1 for v in _ACTION_VERBS if v in q)
    if multi_step and n_actions >= 2:
        return True

    return False


# ────────────────────────────────────────────────────────────────────────
# Plan validation
# ────────────────────────────────────────────────────────────────────────

# Action verbs in the USER QUERY that imply at least one queued action is required
# before the loop is allowed to finalize. If the LLM tries to set final:true with
# an empty plan despite these verbs, we reject and ask it to keep going.
_ACTION_VERB_PATTERNS = [
    "запиши", "напиши", "встав", "введи", "заповни",
    "видали", "очисти", "зітри",
    "зафарбуй", "замалюй", "розфарбуй", "пофарбуй", "виділи", "підсвіти",
    "обчисли", "застосуй", "додай формул", "додай рядок", "додай стовп",
    "знайди",  # find usually maps to highlight or copy_range
    "відсортуй", "посортуй",
    "об'єднай", "обʼєднай", "розʼєднай", "роз'єднай",
    "поміняй", "swap",
    "побудуй", "створи граф", "створи діаграм",
    # «впорядкуй цю таблицю», «приведи до ладу» — semantic clean-up requests.
    # Без цих токенів модель раніше робила final:true на step 1 → fallthrough
    # в chat, користувач отримував prose, не actions.
    "приведи до ладу", "приведіть до ладу", "приведи в порядок",
    "впорядкуй", "впорядкуйте",
    "наведи порядок", "навести порядок",
    "вирівняй", "полагодь",
    "виправ", "поправ",
    "почисти", "прибери",
    "оптиміз",
    # English equivalents
    "write", "delete", "fill", "clear", "color", "highlight",
    "sort", "merge", "swap", "draw", "plot", "build chart",
    "clean up", "tidy up", "fix the", "organize the", "organise the",
    "structure the", "tidy",
]


def _query_demands_action(query: str) -> bool:
    """Check if user query implies the loop must produce at least one action."""
    if not query:
        return False
    q = query.lower()
    return any(p in q for p in _ACTION_VERB_PATTERNS)


def _validate_plan(plan: List[Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], List[str]]:
    """
    Drop pathological plan entries:
      - Multiple write_cell to the same `cell` — Qwen-style "write 1, write 1, write 1"
        failure mode. Replace with empty list (better to fall through than to
        execute a broken plan).

    Returns (cleaned_plan, list_of_warnings_for_logging).
    """
    if not plan:
        return [], []

    warnings: List[str] = []
    seen_writes: Dict[str, int] = {}  # cell → count
    for action in plan:
        if action.get("action") == "write_cell":
            cell = str(action.get("params", {}).get("cell", "")).upper()
            if cell:
                seen_writes[cell] = seen_writes.get(cell, 0) + 1

    # If any single cell got >= 2 writes, the plan is corrupted (looping LLM).
    duplicates = {c: n for c, n in seen_writes.items() if n >= 2}
    if duplicates:
        msg = (
            f"Duplicate write_cell to {duplicates} — looks like the agent looped "
            f"on the same cell. Plan rejected; will fall through."
        )
        warnings.append(msg)
        return [], warnings

    return plan, warnings


# Action-family expectations: which action types are needed to satisfy each
# verb family in the user query. Used by _check_plan_coverage to detect
# "queued only half the request" cases (e.g. delete-and-color → only delete).
_COLOR_VERBS = [
    "зафарбуй", "зафарбуйте", "зафарбувати",
    "замалюй", "замалюйте", "замалювати",
    "розфарбуй", "розфарбувати",
    "пофарбуй", "пофарбувати",
    "виділи", "виділіть", "виділити",
    "підсвіти", "підсвітіть",
    "highlight", "color the", "colour the", "paint",
]
_COLOR_ACTIONS = {
    "highlight_matching_cells", "format_range", "apply_color",
    "conditional_format",
}

_DELETE_VERBS = [
    "видали", "видалити",
    "очисти", "очистити",
    "зітри", "зітерти",
    "delete", "remove", "clear",
]
_DELETE_ACTIONS = {
    "clear_matching_cells", "clear_range",
    "delete_rows_matching", "delete_columns_matching",
    "delete_rows", "delete_columns",
}

_SORT_VERBS = ["відсортуй", "посортуй", "сортуй", "sort"]
_SORT_ACTIONS = {"sort_range"}

_FORMULA_VERBS = ["формул", "обчисли", "calculate", "formula"]
_FORMULA_ACTIONS = {"apply_formula", "fill_formula"}

# Write verbs ловлять випадки, коли модель «замість» виконати запис робить
# clear_range на цільовому стовпчику і завершує план. Спостерігалось для
# «запиши в стовпчик A числа Фібоначчі до 12» — план = [clear_range],
# дані ніколи не записувалися.
_WRITE_VERBS = [
    "запиши", "запишіть", "запис",
    "напиши", "напишіть",
    "введи", "введіть",
    "заповни", "заповніть",
    "встав значення", "встав число",
    "write", "enter ", "put ", "place ",
]
_WRITE_ACTIONS = {
    "write_cell", "fill_range", "write_table", "fill_formula", "apply_formula",
}


def _check_plan_coverage(query: str, plan: List[Dict[str, Any]]) -> str:
    """
    Returns a non-empty string describing what's missing from the plan
    relative to the user query, OR "" if the plan covers all verb families
    mentioned. The string is fed back to the LLM so it can add the missing
    action and try again.

    Example failures:
      query: "видали кратні 3 та зафарбуй червоним"
      plan:  [clear_matching_cells]
      → returns: "you said to highlight/color cells but no color action queued"
    """
    if not query or not plan:
        return ""
    q = query.lower()
    actions_in_plan = {a.get("action", "") for a in plan}

    missing: List[str] = []

    if any(v in q for v in _COLOR_VERBS):
        if not (actions_in_plan & _COLOR_ACTIONS):
            missing.append(
                "the request mentions colouring/highlighting cells but no "
                "color action is queued (need highlight_matching_cells / "
                "format_range / conditional_format)"
            )

    if any(v in q for v in _DELETE_VERBS):
        # NB: a generic "очисти" keyword can also hit "clean up" semantics —
        # but if the user was specific (видали/delete), we expect a clear/delete.
        # We do NOT require a delete action when the user is fuzzy («приведи
        # до ладу» — no clear delete intent).
        if not (actions_in_plan & _DELETE_ACTIONS):
            missing.append(
                "the request mentions deleting/clearing cells but no delete "
                "action is queued (need clear_matching_cells / clear_range / "
                "delete_rows_matching / delete_columns_matching)"
            )

    if any(v in q for v in _SORT_VERBS):
        if not (actions_in_plan & _SORT_ACTIONS):
            missing.append(
                "the request mentions sorting but sort_range is not queued"
            )

    if any(v in q for v in _FORMULA_VERBS):
        if not (actions_in_plan & _FORMULA_ACTIONS):
            missing.append(
                "the request mentions a formula but no apply_formula/"
                "fill_formula is queued"
            )

    if any(v in q for v in _WRITE_VERBS):
        if not (actions_in_plan & _WRITE_ACTIONS):
            missing.append(
                "the request says to write/enter values but no write action "
                "is queued (need write_cell / fill_range / write_table / "
                "fill_formula). A clear_range alone does NOT satisfy a "
                "write request."
            )

    return "; ".join(missing)


# ────────────────────────────────────────────────────────────────────────
# State & parsing
# ────────────────────────────────────────────────────────────────────────

@dataclass
class ReactStep:
    """One iteration of the loop."""
    iteration: int
    raw_response: str
    thought: str = ""
    tool: str = ""           # tool name OR "" if final
    params: Dict[str, Any] = field(default_factory=dict)
    is_final: bool = False
    final_message: str = ""
    observation: str = ""    # only for thinking tools
    queued_action: bool = False  # True when an action got added to plan
    parse_error: str = ""


@dataclass
class ReactResult:
    """Outcome of the loop."""
    success: bool
    plan: List[Dict[str, Any]]   # [{action, params, reasoning}]
    steps: List[ReactStep]
    final_message: str = ""
    abort_reason: str = ""

    @property
    def total_iterations(self) -> int:
        return len(self.steps)


# ────────────────────────────────────────────────────────────────────────
# JSON parsing helpers
# ────────────────────────────────────────────────────────────────────────

_JSON_FENCE = re.compile(r"^```(?:json)?\s*|\s*```$", re.MULTILINE)


def _strip_json_fence(s: str) -> str:
    return _JSON_FENCE.sub("", s.strip()).strip()


def _strip_think(s: str) -> str:
    s = re.sub(r"<think>.*?</think>", "", s, flags=re.DOTALL)
    s = re.sub(r"<think>.*$", "", s, flags=re.DOTALL)
    return s.strip()


def _parse_step_response(raw: str) -> Tuple[Dict[str, Any], str]:
    """
    Parse an LLM response. Expected shape:
        {"thought": "...", "tool": "name", "params": {...}}
      or
        {"thought": "...", "final": true, "message": "..."}

    Returns (parsed_dict, error_string).
    """
    cleaned = _strip_think(raw)
    cleaned = _strip_json_fence(cleaned)

    # Try direct parse
    try:
        return json.loads(cleaned), ""
    except json.JSONDecodeError:
        pass

    # Try to find first JSON object inside
    m = re.search(r"\{.*\}", cleaned, re.DOTALL)
    if m:
        try:
            return json.loads(m.group(0)), ""
        except json.JSONDecodeError as e:
            return {}, f"json parse failed: {e}"

    return {}, "no json object in response"


# ────────────────────────────────────────────────────────────────────────
# Prompt building
# ────────────────────────────────────────────────────────────────────────

def _build_thinking_tools_block(lang: str) -> str:
    lines = []
    if lang == "en":
        lines.append("THINKING TOOLS (do NOT change the spreadsheet, just inspect it):")
    else:
        lines.append("ДУМАЛЬНІ ІНСТРУМЕНТИ (НЕ змінюють таблицю, лише оглядають):")
    for name, meta in THINKING_TOOLS.items():
        lines.append(f"  - {name}: {meta['description']}")
    # Multi-sheet search & list — окремі тули, обробляються спеціальним
    # dispatch'ем у run(), бо потребують workbook_index, а не table_data.
    if lang == "en":
        lines.append(
            "  - search_workbook(query, top_k=3): search across ALL sheets in "
            "the workbook (multi-sheet RAG). Use for «where did I record X?» — "
            "returns top sheets matching the query."
        )
        lines.append(
            "  - list_indexed_sheets(): return the complete list of indexed "
            "sheets in this workbook (names + headers + row counts). Use for "
            "«what tables / sheets do I have?» — no specific query needed."
        )
    else:
        lines.append(
            "  - search_workbook(query, top_k=3): пошук по ВСІХ листах workbook "
            "(multi-sheet RAG). Для «де я записав X?» — повертає топ-листи, "
            "що відповідають запиту."
        )
        lines.append(
            "  - list_indexed_sheets(): повертає ПОВНИЙ список проіндексованих "
            "листів (назви + заголовки + кількість рядків). Використовуй для "
            "«які таблиці / листи у мене є?» — без конкретного query."
        )
    return "\n".join(lines)


def _build_action_tools_block(lang: str) -> str:
    lines = []
    if lang == "en":
        lines.append(
            "ACTION TOOLS (these will be APPLIED to the spreadsheet after you finish):"
        )
    else:
        lines.append(
            "ДІЇ (будуть ВИКОНАНІ над таблицею після завершення твого плану):"
        )
    for f in EXCEL_FUNCTIONS:
        params_compact = ",".join(f.get("required", []))
        lines.append(f"  - {f['name']}({params_compact}): {f['description'][:100]}")
    return "\n".join(lines)


# Conversational few-shot — модель бачить це як свою власну попередню розмову,
# а не як описовий текст у system prompt. Емпірично це УСУВАЄ більшість
# проблем з multi-step планами на стандартних reasoning-моделях, бо
# модель просто продовжує паттерн, який щойно «робила сама».
#
# Розмір: 1 example × ~7 messages = ~14 повідомлень overhead. Cloud
# модель поглине, локальна 4B + 8B — теж, бо контент короткий.

# ── Few-shot example library ────────────────────────────────────────────
# Кожен few-shot — окремий conversation, який ілюструє конкретний паттерн.
# `_pick_few_shot(query, lang)` обирає найбільш релевантний за словами.
# Вибір замість «один на всіх» — токено-економно (модель отримує приклад,
# що схожий на її задачу, а не три загальних).

def _fs_sequence_uk() -> List[Dict[str, str]]:
    """compute_sequence + write_table. Для генеративних запитів."""
    return [
        {"role": "user",
         "content": "ТАБЛИЦЯ: порожня (A1:A1).\n\nЗАПИТ КОРИСТУВАЧА: запиши в стовпчик A 5 чисел Фібоначчі"},
        {"role": "assistant",
         "content": '{"thought":"Спочатку згенерую послідовність.","tool":"compute_sequence","params":{"name":"fibonacci","count":5}}'},
        {"role": "user",
         "content": "Observation: sequence(fibonacci,5) = [1,1,2,3,5] (full list returned to plan)"},
        {"role": "assistant",
         "content": '{"thought":"Запишу всі 5 чисел одним write_table — НЕ через 5 write_cell.","tool":"write_table","params":{"start_cell":"A1","data":[[1],[1],[2],[3],[5]]}}'},
        {"role": "user",
         "content": "Observation: queued write_table (plan size: 1)"},
        {"role": "assistant",
         "content": '{"thought":"План готовий.","final":true,"message":"5 чисел Фібоначчі записано в A1:A5"}'},
    ]


def _fs_delete_and_color_uk() -> List[Dict[str, str]]:
    """Composite: highlight + clear, обидві дії queued."""
    return [
        {"role": "user",
         "content": "ТАБЛИЦЯ: 12 рядків × 3 кол. (A1:C13).\n\nЗАПИТ КОРИСТУВАЧА: у стовпчику B видали значення кратні 5 та зафарбуй червоним"},
        {"role": "assistant",
         "content": '{"thought":"Знайду рядки де B mod0=5.","tool":"find_matching_rows","params":{"column":"B","operator":"mod0","value":5}}'},
        {"role": "user",
         "content": "Observation: Column B mod0=5: 3 matching rows. Excel rows: row 4=25, row 7=100, row 11=15"},
        {"role": "assistant",
         "content": '{"thought":"Зафарбую СПОЧАТКУ — після clear нема що матчити.","tool":"highlight_matching_cells","params":{"range":"B:B","operator":"mod0","value":5,"color":"#FF0000"}}'},
        {"role": "user",
         "content": "Observation: queued highlight_matching_cells (plan size: 1)"},
        {"role": "assistant",
         "content": '{"thought":"Тепер очищу ті ж клітинки.","tool":"clear_matching_cells","params":{"range":"B:B","operator":"mod0","value":5}}'},
        {"role": "user",
         "content": "Observation: queued clear_matching_cells (plan size: 2)"},
        {"role": "assistant",
         "content": '{"thought":"Обидві дії в плані.","final":true,"message":"Зафарбовано і очищено клітинки в B кратні 5"}'},
    ]


def _fs_highlight_only_uk() -> List[Dict[str, str]]:
    """Conditional highlight WITHOUT delete. Для запитів типу «зафарбуй пусті»."""
    return [
        {"role": "user",
         "content": "ТАБЛИЦЯ: 10 рядків × 3 кол. (A1:C11).\n\nЗАПИТ КОРИСТУВАЧА: зафарбуй пусті комірки в колонці A жовтим"},
        {"role": "assistant",
         "content": '{"thought":"Перевірю скільки порожніх в A.","tool":"count_in_column","params":{"column":"A","operator":"empty"}}'},
        {"role": "user",
         "content": "Observation: Column A: 4 cells match empty (out of 6 non-empty / 10 total rows)"},
        {"role": "assistant",
         "content": '{"thought":"Зафарбую тільки порожні (highlight_matching_cells, не format_range).","tool":"highlight_matching_cells","params":{"range":"A:A","operator":"empty","color":"#FFFF00"}}'},
        {"role": "user",
         "content": "Observation: queued highlight_matching_cells (plan size: 1)"},
        {"role": "assistant",
         "content": '{"thought":"Готово.","final":true,"message":"4 порожні комірки в A зафарбовано жовтим"}'},
    ]


def _fs_summary_uk() -> List[Dict[str, str]]:
    """Аналіз → запис формул-підсумків у вільні клітинки."""
    return [
        {"role": "user",
         "content": "ТАБЛИЦЯ: 12 рядків × 3 кол. (A1:C13). Headers: місяць, продажі, товар.\n\nЗАПИТ КОРИСТУВАЧА: запиши в B14 суму продажів, в B15 середнє, в B16 максимум"},
        {"role": "assistant",
         "content": '{"thought":"Огляну таблицю щоб переконатись де кінчаються дані.","tool":"scan_table_summary","params":{}}'},
        {"role": "user",
         "content": "Observation: Table 12 rows × 3 cols (A1:C13). Columns: A«місяць»(text); B«продажі»(num); C«товар»(text)"},
        {"role": "assistant",
         "content": '{"thought":"Сума у B14.","tool":"apply_formula","params":{"cell":"B14","formula":"=SUM(B2:B13)"}}'},
        {"role": "user",
         "content": "Observation: queued apply_formula (plan size: 1)"},
        {"role": "assistant",
         "content": '{"thought":"Середнє у B15.","tool":"apply_formula","params":{"cell":"B15","formula":"=AVERAGE(B2:B13)"}}'},
        {"role": "user",
         "content": "Observation: queued apply_formula (plan size: 2)"},
        {"role": "assistant",
         "content": '{"thought":"Максимум у B16.","tool":"apply_formula","params":{"cell":"B16","formula":"=MAX(B2:B13)"}}'},
        {"role": "user",
         "content": "Observation: queued apply_formula (plan size: 3)"},
        {"role": "assistant",
         "content": '{"thought":"Усі три формули в плані.","final":true,"message":"Записано sum, avg, max у B14:B16"}'},
    ]


def _fs_workbook_search_uk() -> List[Dict[str, str]]:
    """Multi-sheet RAG: «де я записав витрати?» → search_workbook → final."""
    return [
        {"role": "user",
         "content": "ТАБЛИЦЯ: активний лист «Аркуш1» (порожній).\n\nЗАПИТ КОРИСТУВАЧА: де я записав витрати по проєкту?"},
        {"role": "assistant",
         "content": '{"thought":"Користувач не пам\'ятає на якому листі. Шукну по індексу workbook.","tool":"search_workbook","params":{"query":"витрати по проєкту","top_k":3}}'},
        {"role": "user",
         "content": "Observation: Top 2 sheets matching 'витрати по проєкту':\n  - «Витрати-Жовтень» (score 0.78, 24 rows): cols=Дата, Сума, Категорія, Опис\n  - «Бюджет2024» (score 0.51, 12 rows): cols=Місяць, Витрати, Дохід"},
        {"role": "assistant",
         "content": '{"thought":"Знайшов — найбільш релевантний лист «Витрати-Жовтень».","final":true,"message":"Витрати по проєкту на листі «Витрати-Жовтень» (24 рядки, колонки: Дата, Сума, Категорія, Опис). Менш релевантний — «Бюджет2024»."}'},
    ]


def _fs_workbook_list_uk() -> List[Dict[str, str]]:
    """List-all-sheets: «які таблиці у мене є?» → list_indexed_sheets → final."""
    return [
        {"role": "user",
         "content": "ТАБЛИЦЯ: активний лист «Аркуш1».\n\nЗАПИТ КОРИСТУВАЧА: які таблиці я маю в книзі?"},
        {"role": "assistant",
         "content": '{"thought":"Запит загальний — потрібен повний перелік. Викличу list_indexed_sheets, не search.","tool":"list_indexed_sheets","params":{}}'},
        {"role": "user",
         "content": "Observation: All 4 indexed sheets in this workbook:\n  - «Витрати-Жовтень» (24 rows × 4 cols, bounds A1:D25): Дата, Сума, Категорія, Опис\n  - «Продажі-Q4» (12 rows × 3 cols, bounds A1:C13): Місяць, Продажі, Менеджер\n  - «Співробітники» (49 rows × 3 cols, bounds A1:C50): Імя, Посада, Зарплата\n  - «Аркуш1» (0 rows): empty"},
        {"role": "assistant",
         "content": '{"thought":"Маю повний перелік. Сформулюю користувачу.","final":true,"message":"У вашій книзі 4 листи:\\n• Витрати-Жовтень (24 рядки): Дата, Сума, Категорія, Опис\\n• Продажі-Q4 (12 рядків): Місяць, Продажі, Менеджер\\n• Співробітники (49 рядків): Імя, Посада, Зарплата\\n• Аркуш1 (порожній)"}'},
    ]


def _fs_workbook_search_en() -> List[Dict[str, str]]:
    return [
        {"role": "user",
         "content": "TABLE: active sheet «Sheet1» (empty).\n\nUSER REQUEST: where did I record my expenses?"},
        {"role": "assistant",
         "content": '{"thought":"User does not remember which sheet. Query the workbook index.","tool":"search_workbook","params":{"query":"expenses","top_k":3}}'},
        {"role": "user",
         "content": "Observation: Top 2 sheets matching 'expenses':\n  - «Expenses-October» (score 0.78, 24 rows): cols=Date, Amount, Category\n  - «Budget2024» (score 0.51, 12 rows): cols=Month, Expenses, Income"},
        {"role": "assistant",
         "content": '{"thought":"Found — best match is «Expenses-October».","final":true,"message":"Expenses are on sheet «Expenses-October» (24 rows, columns: Date, Amount, Category). Less relevant: «Budget2024»."}'},
    ]


def _fs_workbook_list_en() -> List[Dict[str, str]]:
    return [
        {"role": "user",
         "content": "TABLE: active sheet «Sheet1».\n\nUSER REQUEST: what tables do I have?"},
        {"role": "assistant",
         "content": '{"thought":"Generic query — need the full list. Call list_indexed_sheets, not search.","tool":"list_indexed_sheets","params":{}}'},
        {"role": "user",
         "content": "Observation: All 4 indexed sheets in this workbook:\n  - «Expenses-October» (24 rows × 4 cols, bounds A1:D25): Date, Amount, Category, Note\n  - «Sales-Q4» (12 rows × 3 cols, bounds A1:C13): Month, Sales, Manager\n  - «Employees» (49 rows × 3 cols, bounds A1:C50): Name, Position, Salary\n  - «Sheet1» (0 rows): empty"},
        {"role": "assistant",
         "content": '{"thought":"Got the complete list. Format for the user.","final":true,"message":"Your workbook has 4 sheets:\\n• Expenses-October (24 rows): Date, Amount, Category, Note\\n• Sales-Q4 (12 rows): Month, Sales, Manager\\n• Employees (49 rows): Name, Position, Salary\\n• Sheet1 (empty)"}'},
    ]


def _fs_cleanup_uk() -> List[Dict[str, str]]:
    """«Приведи до ладу» — інспекція + clear порожніх + format заголовків."""
    return [
        {"role": "user",
         "content": "ТАБЛИЦЯ: 8 рядків × 3 кол. (A1:C9).\n\nЗАПИТ КОРИСТУВАЧА: приведи до ладу цю таблицю"},
        {"role": "assistant",
         "content": '{"thought":"Огляну структуру.","tool":"scan_table_summary","params":{}}'},
        {"role": "user",
         "content": "Observation: Table 8 rows × 3 cols (A1:C9). Columns: A«Date»(text, 2 empty); B«Sales»(num); C«Region»(text, 1 empty)"},
        {"role": "assistant",
         "content": '{"thought":"Виділю заголовки жирним.","tool":"format_range","params":{"range":"A1:C1","format_type":"bold"}}'},
        {"role": "user",
         "content": "Observation: queued format_range (plan size: 1)"},
        {"role": "assistant",
         "content": '{"thought":"Очищу порожні рядки за стовпчиком A.","tool":"delete_rows_matching","params":{"column":"A","operator":"empty"}}'},
        {"role": "user",
         "content": "Observation: queued delete_rows_matching (plan size: 2)"},
        {"role": "assistant",
         "content": '{"thought":"Готово — bold заголовки + видалені порожні.","final":true,"message":"Жирні заголовки + очищено 2 порожні рядки"}'},
    ]


def _fs_sequence_en() -> List[Dict[str, str]]:
    return [
        {"role": "user",
         "content": "TABLE: empty (A1:A1).\n\nUSER REQUEST: write 5 Fibonacci numbers into column A"},
        {"role": "assistant",
         "content": '{"thought":"First generate the sequence.","tool":"compute_sequence","params":{"name":"fibonacci","count":5}}'},
        {"role": "user",
         "content": "Observation: sequence(fibonacci,5) = [1,1,2,3,5] (full list returned to plan)"},
        {"role": "assistant",
         "content": '{"thought":"Write all 5 numbers in one shot via write_table — NOT via 5 write_cell calls.","tool":"write_table","params":{"start_cell":"A1","data":[[1],[1],[2],[3],[5]]}}'},
        {"role": "user",
         "content": "Observation: queued write_table (plan size: 1)"},
        {"role": "assistant",
         "content": '{"thought":"Plan complete.","final":true,"message":"5 Fibonacci numbers written to A1:A5"}'},
    ]


def _fs_delete_and_color_en() -> List[Dict[str, str]]:
    return [
        {"role": "user",
         "content": "TABLE: 12 rows × 3 cols (A1:C13).\n\nUSER REQUEST: in column B delete cells divisible by 5 and highlight them red"},
        {"role": "assistant",
         "content": '{"thought":"Find which rows match B mod0=5.","tool":"find_matching_rows","params":{"column":"B","operator":"mod0","value":5}}'},
        {"role": "user",
         "content": "Observation: Column B mod0=5: 3 matching rows."},
        {"role": "assistant",
         "content": '{"thought":"Highlight FIRST — after clear there is nothing to match.","tool":"highlight_matching_cells","params":{"range":"B:B","operator":"mod0","value":5,"color":"#FF0000"}}'},
        {"role": "user",
         "content": "Observation: queued highlight_matching_cells (plan size: 1)"},
        {"role": "assistant",
         "content": '{"thought":"Now clear those cells.","tool":"clear_matching_cells","params":{"range":"B:B","operator":"mod0","value":5}}'},
        {"role": "user",
         "content": "Observation: queued clear_matching_cells (plan size: 2)"},
        {"role": "assistant",
         "content": '{"thought":"Both actions queued.","final":true,"message":"Highlighted then cleared B-cells divisible by 5"}'},
    ]


def _fs_highlight_only_en() -> List[Dict[str, str]]:
    return [
        {"role": "user",
         "content": "TABLE: 10 rows × 3 cols (A1:C11).\n\nUSER REQUEST: highlight empty cells in column A with yellow"},
        {"role": "assistant",
         "content": '{"thought":"Count empties in A.","tool":"count_in_column","params":{"column":"A","operator":"empty"}}'},
        {"role": "user",
         "content": "Observation: Column A: 4 cells match empty"},
        {"role": "assistant",
         "content": '{"thought":"Highlight only matching cells (highlight_matching_cells, not format_range).","tool":"highlight_matching_cells","params":{"range":"A:A","operator":"empty","color":"#FFFF00"}}'},
        {"role": "user",
         "content": "Observation: queued highlight_matching_cells (plan size: 1)"},
        {"role": "assistant",
         "content": '{"thought":"Done.","final":true,"message":"4 empty cells in A highlighted yellow"}'},
    ]


def _fs_summary_en() -> List[Dict[str, str]]:
    return [
        {"role": "user",
         "content": "TABLE: 12 rows × 3 cols (A1:C13).\n\nUSER REQUEST: write sum to B14, avg to B15, max to B16"},
        {"role": "assistant",
         "content": '{"thought":"Inspect table bounds.","tool":"scan_table_summary","params":{}}'},
        {"role": "user",
         "content": "Observation: Table 12 rows × 3 cols (A1:C13)."},
        {"role": "assistant",
         "content": '{"thought":"Sum to B14.","tool":"apply_formula","params":{"cell":"B14","formula":"=SUM(B2:B13)"}}'},
        {"role": "user",
         "content": "Observation: queued apply_formula (plan size: 1)"},
        {"role": "assistant",
         "content": '{"thought":"Avg to B15.","tool":"apply_formula","params":{"cell":"B15","formula":"=AVERAGE(B2:B13)"}}'},
        {"role": "user",
         "content": "Observation: queued apply_formula (plan size: 2)"},
        {"role": "assistant",
         "content": '{"thought":"Max to B16.","tool":"apply_formula","params":{"cell":"B16","formula":"=MAX(B2:B13)"}}'},
        {"role": "user",
         "content": "Observation: queued apply_formula (plan size: 3)"},
        {"role": "assistant",
         "content": '{"thought":"All three formulas queued.","final":true,"message":"sum/avg/max written to B14:B16"}'},
    ]


def _fs_cleanup_en() -> List[Dict[str, str]]:
    return [
        {"role": "user",
         "content": "TABLE: 8 rows × 3 cols (A1:C9).\n\nUSER REQUEST: tidy this table up"},
        {"role": "assistant",
         "content": '{"thought":"Inspect structure.","tool":"scan_table_summary","params":{}}'},
        {"role": "user",
         "content": "Observation: Table 8 rows × 3 cols. Columns: A«Date»(text, 2 empty); B«Sales»(num); C«Region»(text, 1 empty)"},
        {"role": "assistant",
         "content": '{"thought":"Bold the headers.","tool":"format_range","params":{"range":"A1:C1","format_type":"bold"}}'},
        {"role": "user",
         "content": "Observation: queued format_range (plan size: 1)"},
        {"role": "assistant",
         "content": '{"thought":"Drop empty rows by column A.","tool":"delete_rows_matching","params":{"column":"A","operator":"empty"}}'},
        {"role": "user",
         "content": "Observation: queued delete_rows_matching (plan size: 2)"},
        {"role": "assistant",
         "content": '{"thought":"Done — bold headers + removed empties.","final":true,"message":"Headers bold + 2 empty rows removed"}'},
    ]


def _pick_few_shot(query: str, lang: str) -> List[Dict[str, str]]:
    """
    Choose the most relevant few-shot example for this query. We look at
    keywords and route to the matching pattern. Falls back to the
    sequence example when nothing matches — it's still a good template
    for «inspect → act → final».
    """
    q = (query or "").lower()
    is_uk = (lang == "uk")

    # Workbook list FIRST — для абстрактних «які таблиці я маю»; список,
    # не пошук. Перевіряємо ПЕРЕД search-cues, бо «які таблиці на яких
    # аркушах» інакше попадає в search-template.
    workbook_list_words = [
        "які таблиці", "які листи", "які аркуші",
        "список таблиць", "список листів", "список аркушів",
        "перелік таблиць", "перелік листів", "перелік аркушів",
        "що у мене в листах", "що на аркушах", "що в книзі", "що в файлі",
        "покажи листи", "покажи аркуші", "покажи таблиці",
        "покажи всі листи", "покажи всі аркуші", "покажи всі таблиці",
        "таблиці в книзі", "таблиці на аркушах", "таблиці у книзі",
        "як таблиці", "які в мене таблиці", "які таблиці записані",
        "all sheets", "list sheets", "list tables", "show sheets",
        "show tables", "what tables", "what sheets", "all tables",
        "show all sheets", "show all tables",
    ]
    if any(w in q for w in workbook_list_words):
        return _fs_workbook_list_uk() if is_uk else _fs_workbook_list_en()

    # Multi-sheet search — щоб «де я записав витрати» / «на якому листі X»
    # йшло сюди, не в cleanup. Cue-words чітко вказують на cross-sheet lookup.
    workbook_search_words = [
        "де я записав", "де я зберіг", "де знаходиться", "де лежить",
        "на якому листі", "в якому листі", "в якому аркуші", "на якому аркуші",
        "де записані", "де я зберігав", "де у мене",
        "знайди лист", "пошукай лист", "знайти серед листів",
        "where did i", "where is", "which sheet", "find sheet",
        "search workbook", "across sheets",
    ]
    if any(w in q for w in workbook_search_words):
        return _fs_workbook_search_uk() if is_uk else _fs_workbook_search_en()

    # Delete + color → composite example
    delete_words = ["видали", "очисти", "delete", "clear", "remove"]
    color_words  = ["зафарбуй", "замалюй", "розфарбуй", "пофарбуй",
                    "виділи", "підсвіти", "підсвіч",
                    "highlight", "color", "colour", "paint"]
    has_delete = any(w in q for w in delete_words)
    has_color  = any(w in q for w in color_words)
    if has_delete and has_color:
        return _fs_delete_and_color_uk() if is_uk else _fs_delete_and_color_en()

    # Color + condition (no delete) → highlight-only example
    cond_words = ["порожн", "пуст", "empty", "кратн", "більш", "менш",
                  "greater", "less", "more than", "ділиться", "нул"]
    if has_color and any(w in q for w in cond_words):
        return _fs_highlight_only_uk() if is_uk else _fs_highlight_only_en()

    # Cleanup / tidy / fix → cleanup example
    cleanup_words = ["приведи", "впорядкуй", "наведи порядок", "виправ",
                     "поправ", "почисти", "прибери",
                     "tidy", "clean up", "fix", "organize", "organise"]
    if any(w in q for w in cleanup_words):
        return _fs_cleanup_uk() if is_uk else _fs_cleanup_en()

    # Summary / aggregate → summary example
    summary_words = ["підсумк", "сум", "середнє", "максимум", "мінімум",
                     "статистик", "stats", "summary",
                     "sum to", "avg to", "max to", "min to"]
    if any(w in q for w in summary_words):
        return _fs_summary_uk() if is_uk else _fs_summary_en()

    # Default — sequence example (most general «inspect → write» pattern)
    return _fs_sequence_uk() if is_uk else _fs_sequence_en()


def _build_system_prompt(lang: str) -> str:
    """
    System prompt is intentionally short. Most of the «how» is shown
    through the conversational few-shot (see _few_shot_messages_*) rather
    than told in rules — modern reasoning models follow demonstrations
    far better than long imperative instructions.
    """
    if lang == "en":
        return (
            "You are an Excel agent solving a complex multi-step request via the "
            "ReACT pattern. On every turn the user posts an Observation; you "
            "reply with ONE strict JSON object — either a tool call or a final.\n\n"
            f"{_build_thinking_tools_block('en')}\n\n"
            f"{_build_action_tools_block('en')}\n\n"
            "RESPONSE FORMAT — output ONLY one JSON object, no markdown, no prose.\n"
            '  Inspect: {"thought":"...","tool":"<thinking-tool>","params":{...}}\n'
            '  Queue:   {"thought":"...","tool":"<action-tool>","params":{...}}\n'
            '  Done:    {"thought":"...","final":true,"message":"..."}\n\n'
            "RULES:\n"
            "1. ONE tool call per response. Never chain.\n"
            "2. Address grammar: A1 single cell · A1:B10 range · A:A whole column.\n"
            "3. For sequences / multi-value writes use write_table "
            "(data=[[v1],[v2],...]) — ONE action, all values at once. "
            "NEVER queue write_cell twice with the same cell.\n"
            "4. \"delete AND highlight\" → queue BOTH actions. "
            "highlight FIRST, then clear/delete (after clear there is nothing to match).\n"
            "5. If the user query contains action verbs but you have NOTHING in "
            "the plan, you MUST keep planning — do not finalize empty.\n"
            "6. Thoughts BRIEF (one sentence)."
        )
    return (
        "Ти — агент Excel, який розв'язує складний багатоетапний запит через "
        "патерн ReACT. На кожному кроці користувач надсилає Observation, ти "
        "відповідаєш ОДНИМ строгим JSON-об'єктом — або виклик інструмента, або final.\n\n"
        f"{_build_thinking_tools_block('uk')}\n\n"
        f"{_build_action_tools_block('uk')}\n\n"
        "ФОРМАТ — лише ОДИН JSON-об'єкт, без markdown, без тексту навколо.\n"
        '  Інспекція: {"thought":"...","tool":"<думальний-інструмент>","params":{...}}\n'
        '  План:      {"thought":"...","tool":"<інструмент-дії>","params":{...}}\n'
        '  Готово:    {"thought":"...","final":true,"message":"..."}\n\n'
        "ПРАВИЛА:\n"
        "1. ОДИН виклик на відповідь. Не ланцюжи.\n"
        "2. Адреси: A1 — одна клітинка · A1:B10 — діапазон · A:A — вся колонка.\n"
        "3. Для послідовностей і мульти-значень — write_table "
        "(data=[[v1],[v2],...]) — ОДНА дія, всі значення відразу. "
        "НІКОЛИ не клади write_cell двічі з тим самим cell.\n"
        "4. «видали ТА зафарбуй» → queue ОБИДВІ дії. "
        "highlight ПЕРШИЙ, потім clear/delete (після clear нема чого матчити).\n"
        "5. Якщо у запиті є дієслова-дії, а в плані ще НІЧОГО немає — "
        "продовжуй планувати, НЕ закінчуй з порожнім планом.\n"
        "6. Думки — КОРОТКІ (одне речення)."
    )


def _build_history_block(steps: List[ReactStep], lang: str, cap: int) -> str:
    """Compact log of previous steps for the model to see."""
    if not steps:
        return ""
    lines = []
    label = "PREVIOUS STEPS" if lang == "en" else "ПОПЕРЕДНІ КРОКИ"
    lines.append(f"{label}:")
    for s in steps:
        if s.parse_error:
            lines.append(f"  step {s.iteration}: PARSE ERROR — {s.parse_error}")
            continue
        if s.is_final:
            lines.append(f"  step {s.iteration}: final → {s.final_message[:80]}")
            continue
        params_str = ", ".join(f"{k}={_compact_param(v)}" for k, v in (s.params or {}).items())
        thought_short = (s.thought or "")[:100]
        if s.queued_action:
            lines.append(
                f"  step {s.iteration}: thought={thought_short!r} → "
                f"QUEUED {s.tool}({params_str})"
            )
        else:
            obs = cap_observation(s.observation, cap)
            lines.append(
                f"  step {s.iteration}: thought={thought_short!r} → "
                f"{s.tool}({params_str})\n    OBSERVATION: {obs}"
            )
    return "\n".join(lines)


def _compact_param(v: Any) -> str:
    if isinstance(v, (list, dict)):
        s = json.dumps(v, ensure_ascii=False)
        if len(s) > 60:
            s = s[:57] + "…"
        return s
    s = str(v)
    if len(s) > 60:
        s = s[:57] + "…"
    return s


def _build_initial_user_message(query: str, table_summary: str, lang: str) -> str:
    """The single user-turn that starts the conversation. Pattern matches
    the few-shot — TABLE summary line, blank line, USER REQUEST."""
    if lang == "en":
        return (
            f"TABLE: {table_summary or '(empty)'}.\n\n"
            f"USER REQUEST: {query}"
        )
    return (
        f"ТАБЛИЦЯ: {table_summary or '(порожня)'}.\n\n"
        f"ЗАПИТ КОРИСТУВАЧА: {query}"
    )


def _format_observation(text: str, lang: str) -> str:
    """Wrap observation text so the model sees a recognizable user-turn."""
    if lang == "en":
        return f"Observation: {text}"
    return f"Observation: {text}"


def _format_rejection(reason: str, lang: str) -> str:
    """User-turn pushing back when we reject a final or unknown tool."""
    if lang == "en":
        return f"Observation: REJECTED — {reason}"
    return f"Observation: ВІДХИЛЕНО — {reason}"


# ────────────────────────────────────────────────────────────────────────
# The executor
# ────────────────────────────────────────────────────────────────────────

class ReactExecutor:
    """
    Runs the ReACT loop using an Ollama AsyncClient. Caller supplies the
    client + model name (we don't construct them — keeps the tier as an
    optional add-on without owning Ollama lifecycle).
    """

    def __init__(self, client, model: str):
        self.client = client
        self.model = model

    async def run(
        self,
        query: str,
        table_data: Optional[TableData],
        *,
        workbook_id: Optional[str] = None,
        workbook_index: Any = None,
    ) -> ReactResult:
        """
        Multi-turn ReACT loop.

        The conversation is built ONCE at the start (system + few-shot +
        initial user message) and grows monotonically: every iteration
        appends the assistant's raw response and the corresponding
        observation/rejection as a user turn. The model thereby sees its
        own previous outputs as `assistant` messages and our observations
        as `user` messages — the natural ReACT format from Yao et al. 2022.

        Returns ReactResult with the queued plan + full step trace.
        """
        from app.services.react_tools import scan_table_summary as _summary

        lang = _detect_lang_simple(query)
        system_prompt = _build_system_prompt(lang)
        table_summary = _summary(table_data) if table_data else ""

        # Build the persistent message log. Few-shot is attached as a prior
        # user/assistant exchange — the model sees it as «work I did before»,
        # not as instructions in a system prompt. The example chosen depends
        # on the query (sequence / delete+color / highlight-only / summary
        # / cleanup) so the model gets the most-relevant pattern, not a
        # generic one.
        few_shot = _pick_few_shot(query, lang)
        logger.info(
            f"[ReACT] Selected few-shot ({len(few_shot)} messages) for query "
            f"language={lang}"
        )
        messages: List[Dict[str, str]] = [
            {"role": "system", "content": system_prompt},
        ]
        messages.extend(few_shot)
        messages.append({
            "role": "user",
            "content": _build_initial_user_message(query, table_summary, lang),
        })

        steps: List[ReactStep] = []
        plan: List[Dict[str, Any]] = []
        max_steps = max(1, int(settings.REACT_MAX_STEPS))
        obs_cap_chars = max(80, int(settings.REACT_OBSERVATION_CAP_CHARS))
        deadline = time.monotonic() + max(5.0, float(settings.REACT_TIMEOUT_SEC))

        for iteration in range(1, max_steps + 1):
            time_left = deadline - time.monotonic()
            if time_left <= 0:
                logger.warning(f"[ReACT] Total timeout exceeded at step {iteration}")
                return ReactResult(
                    success=bool(plan), plan=plan, steps=steps,
                    abort_reason="timeout",
                )

            try:
                response = await asyncio.wait_for(
                    self.client.chat(
                        model=self.model,
                        messages=messages,
                        think=False,
                        # NOTE: No format="json". Conversational few-shot already
                        # primes the model to emit JSON; format="json" was
                        # observed to suppress system-prompt rules in Ollama.
                        options={
                            "temperature": 0.2,
                            "num_ctx": 8192,
                            "num_predict": int(settings.REACT_STEP_MAX_TOKENS),
                        },
                    ),
                    timeout=time_left,
                )
            except asyncio.TimeoutError:
                logger.warning(f"[ReACT] LLM timeout at step {iteration}")
                return ReactResult(
                    success=bool(plan), plan=plan, steps=steps,
                    abort_reason="llm_timeout",
                )
            except Exception as e:
                logger.warning(f"[ReACT] LLM error at step {iteration}: {e}")
                return ReactResult(
                    success=bool(plan), plan=plan, steps=steps,
                    abort_reason=f"llm_error: {e}",
                )

            raw = (response.get("message", {}).get("content") or "").strip()
            parsed, err = _parse_step_response(raw)
            step = ReactStep(iteration=iteration, raw_response=raw)

            # Always record the assistant turn — even on parse errors, so the
            # model sees its own malformed output and our pushback together.
            messages.append({"role": "assistant", "content": raw})

            # ── Parse error path ─────────────────────────────────────────
            if err or not parsed:
                step.parse_error = err or "empty response"
                steps.append(step)
                logger.warning(f"[ReACT] step {iteration}: {step.parse_error}")
                pushback = (
                    "PARSE ERROR — your last response was not a valid JSON "
                    "object. Return EXACTLY one JSON object: "
                    '{"thought":"...","tool":"...","params":{...}} '
                    'or {"thought":"...","final":true,"message":"..."}. '
                    "No prose, no markdown."
                )
                messages.append({
                    "role": "user",
                    "content": _format_observation(pushback, lang),
                })
                if iteration >= 2 and steps[-2].parse_error:
                    return ReactResult(
                        success=bool(plan), plan=plan, steps=steps,
                        abort_reason="repeated_parse_error",
                    )
                continue

            step.thought = str(parsed.get("thought") or "").strip()
            tool_name = str(parsed.get("tool") or "").strip()
            params = parsed.get("params") or {}
            if not isinstance(params, dict):
                params = {}
            step.params = params

            # ── Final path ───────────────────────────────────────────────
            if parsed.get("final") is True or (not tool_name and not parsed.get("tool")):
                # Rule 1: empty plan + action verbs in query → reject final.
                if not plan and _query_demands_action(query) and iteration < max_steps:
                    rej = (
                        "user query contains action verbs; you must queue at "
                        "least one action tool before final:true. Keep planning."
                    )
                    step.parse_error = f"rejected: {rej}"
                    steps.append(step)
                    messages.append({
                        "role": "user",
                        "content": _format_rejection(rej, lang),
                    })
                    logger.info(
                        f"[ReACT] step {iteration}: REJECTED premature final (empty plan)"
                    )
                    continue

                # Rule 2: coverage gap (e.g. "delete + highlight" but only
                # one queued) → reject final, tell the model what's missing.
                coverage_gap = _check_plan_coverage(query, plan)
                if coverage_gap and iteration < max_steps:
                    rej = (
                        f"plan does not cover the full request — "
                        f"{coverage_gap}. Queue the missing action(s) before final."
                    )
                    step.parse_error = f"rejected: {rej}"
                    steps.append(step)
                    messages.append({
                        "role": "user",
                        "content": _format_rejection(rej, lang),
                    })
                    logger.info(
                        f"[ReACT] step {iteration}: REJECTED partial final "
                        f"(coverage gap: {coverage_gap})"
                    )
                    continue

                # Accept finalization.
                step.is_final = True
                step.final_message = str(parsed.get("message") or "").strip()
                steps.append(step)
                logger.info(
                    f"[ReACT] step {iteration}: FINAL — {step.final_message[:120]}"
                )
                clean_plan, plan_warnings = _validate_plan(plan)
                for w in plan_warnings:
                    logger.warning(f"[ReACT] {w}")
                return ReactResult(
                    success=bool(clean_plan),
                    plan=clean_plan,
                    steps=steps,
                    final_message=step.final_message,
                    abort_reason="" if clean_plan else "plan_rejected",
                )

            step.tool = tool_name

            # ── Thinking tool path ───────────────────────────────────────
            if tool_name == "search_workbook":
                # Special-case: needs the WorkbookIndex + workbook_id, not
                # table_data. Async lookup against the in-memory embedding
                # store the user just built via /api/workbook/index.
                obs = await self._call_search_workbook(
                    workbook_id, workbook_index, params
                )
                step.observation = cap_observation(obs, obs_cap_chars)
                steps.append(step)
                logger.info(
                    f"[ReACT] step {iteration}: search_workbook"
                    f"({_compact_param(params)}) → {step.observation[:120]}"
                )
                messages.append({
                    "role": "user",
                    "content": _format_observation(step.observation, lang),
                })
                continue

            if tool_name == "list_indexed_sheets":
                # Same wiring as search_workbook — needs workbook_index +
                # workbook_id, doesn't care about table_data. Returns the
                # complete list of indexed sheets so the model can answer
                # «які таблиці я маю?» without scoring.
                obs = self._call_list_indexed_sheets(workbook_id, workbook_index)
                step.observation = cap_observation(obs, obs_cap_chars)
                steps.append(step)
                logger.info(
                    f"[ReACT] step {iteration}: list_indexed_sheets() → "
                    f"{step.observation[:120]}"
                )
                messages.append({
                    "role": "user",
                    "content": _format_observation(step.observation, lang),
                })
                continue

            if tool_name in THINKING_TOOLS:
                obs = call_thinking_tool(tool_name, table_data, params)
                step.observation = cap_observation(obs, obs_cap_chars)
                steps.append(step)
                logger.info(
                    f"[ReACT] step {iteration}: {tool_name}"
                    f"({_compact_param(params)}) → {step.observation[:120]}"
                )
                messages.append({
                    "role": "user",
                    "content": _format_observation(step.observation, lang),
                })
                continue

            # ── Action tool path ─────────────────────────────────────────
            if tool_name in AVAILABLE_FUNCTION_NAMES:
                func_def = next(
                    (f for f in EXCEL_FUNCTIONS if f["name"] == tool_name),
                    None,
                )
                missing = []
                if func_def:
                    missing = [p for p in func_def.get("required", []) if p not in params]
                if missing:
                    step.observation = (
                        f"ERROR: missing required params for {tool_name}: {missing}"
                    )
                    steps.append(step)
                    logger.info(
                        f"[ReACT] step {iteration}: {tool_name} rejected — missing {missing}"
                    )
                    messages.append({
                        "role": "user",
                        "content": _format_observation(step.observation, lang),
                    })
                    continue

                plan.append({
                    "action": tool_name,
                    "params": params,
                    "reasoning": step.thought or f"ReACT step {iteration}",
                })
                step.queued_action = True
                step.observation = f"queued {tool_name} (plan size: {len(plan)})"
                steps.append(step)
                logger.info(
                    f"[ReACT] step {iteration}: QUEUED {tool_name}"
                    f"({_compact_param(params)})"
                )
                messages.append({
                    "role": "user",
                    "content": _format_observation(step.observation, lang),
                })
                continue

            # ── Unknown tool ─────────────────────────────────────────────
            step.observation = (
                f"ERROR: tool {tool_name!r} is not in thinking-tools or actions"
            )
            steps.append(step)
            logger.warning(f"[ReACT] step {iteration}: unknown tool {tool_name!r}")
            messages.append({
                "role": "user",
                "content": _format_observation(step.observation, lang),
            })

        # Loop exhausted
        clean_plan, plan_warnings = _validate_plan(plan)
        for w in plan_warnings:
            logger.warning(f"[ReACT] {w}")
        logger.info(
            f"[ReACT] Step limit ({max_steps}) reached. Plan size: {len(clean_plan)}"
        )
        return ReactResult(
            success=bool(clean_plan),
            plan=clean_plan,
            steps=steps,
            abort_reason="step_limit" if clean_plan else "step_limit_plan_rejected",
        )

    @staticmethod
    def _call_list_indexed_sheets(
        workbook_id: Optional[str],
        workbook_index: Any,
    ) -> str:
        """Return the full list of indexed sheets for this workbook."""
        if workbook_index is None:
            return (
                "ERROR: workbook is not indexed. Ask the user to click "
                "«Index workbook» first."
            )
        if not workbook_id:
            return "ERROR: no workbook_id provided in this request."
        if not workbook_index.has(workbook_id):
            return (
                f"ERROR: workbook {workbook_id!r} has not been indexed yet. "
                "Click «Index workbook» to build the index."
            )
        from app.services.workbook_index import format_all_sheets
        return format_all_sheets(workbook_index, workbook_id)

    @staticmethod
    async def _call_search_workbook(
        workbook_id: Optional[str],
        workbook_index: Any,
        params: Dict[str, Any],
    ) -> str:
        """Dispatcher for the search_workbook thinking tool.

        Returns a compact observation string. Errors are also returned
        as strings (starting with ERROR:) so the LLM can react instead
        of the loop crashing.
        """
        if workbook_index is None:
            return (
                "ERROR: workbook is not indexed. Ask the user to click "
                "«Index workbook» first."
            )
        if not workbook_id:
            return "ERROR: no workbook_id provided in this request."
        if not workbook_index.has(workbook_id):
            return (
                f"ERROR: workbook {workbook_id!r} has not been indexed yet. "
                "Click «Index workbook» to build the index."
            )
        query = str(params.get("query") or "").strip()
        if not query:
            return "ERROR: search_workbook requires `query` (string)."
        top_k = int(params.get("top_k") or 3)
        top_k = max(1, min(top_k, 10))
        try:
            hits = await workbook_index.search(workbook_id, query, top_k=top_k)
        except Exception as e:
            return f"ERROR: search failed: {e}"
        # Local import to avoid top-level cycle
        from app.services.workbook_index import format_search_hits
        return format_search_hits(query, hits)

    @staticmethod
    def summarise_plan(result: ReactResult, lang: str = "uk") -> str:
        """One-line user-facing summary of what the agent did."""
        if not result.plan:
            if lang == "en":
                return f"No plan produced ({result.abort_reason or 'unknown'})."
            return f"План не сформовано ({result.abort_reason or 'невідомо'})."
        if result.final_message:
            return result.final_message
        if lang == "en":
            return f"Planned {len(result.plan)} action(s) over {result.total_iterations} step(s).";
        return f"Заплановано {len(result.plan)} дій за {result.total_iterations} крок(ів)."

    @staticmethod
    def serialise_trace(result: ReactResult) -> List[Dict[str, Any]]:
        """
        Convert ReactResult.steps to a UI-friendly list of dicts.
        Used for ExecuteResponse.react_trace — frontend renders this as an
        expandable «ReACT trace» panel in the preview card.

        Each entry has:
          iteration       — 1-based step number
          kind            — "thinking" | "action" | "final" | "error"
          thought         — short LLM thought (truncated)
          tool            — tool name or "" for final
          params          — params dict (small)
          observation     — capped observation string
          is_final        — bool
          final_message   — only for final-kind
          parse_error     — only for error-kind
        """
        trace: List[Dict[str, Any]] = []
        for s in result.steps:
            if s.parse_error:
                trace.append({
                    "iteration": s.iteration,
                    "kind": "error",
                    "thought": (s.thought or "")[:160],
                    "tool": s.tool or "",
                    "params": s.params or {},
                    "observation": "",
                    "is_final": False,
                    "final_message": "",
                    "parse_error": s.parse_error[:200],
                })
                continue
            if s.is_final:
                trace.append({
                    "iteration": s.iteration,
                    "kind": "final",
                    "thought": (s.thought or "")[:160],
                    "tool": "",
                    "params": {},
                    "observation": "",
                    "is_final": True,
                    "final_message": s.final_message[:300],
                    "parse_error": "",
                })
                continue
            kind = "action" if s.queued_action else "thinking"
            trace.append({
                "iteration": s.iteration,
                "kind": kind,
                "thought": (s.thought or "")[:160],
                "tool": s.tool or "",
                "params": _compact_trace_params(s.params or {}),
                "observation": (s.observation or "")[:300],
                "is_final": False,
                "final_message": "",
                "parse_error": "",
            })
        return trace


def _compact_trace_params(params: Dict[str, Any]) -> Dict[str, Any]:
    """Trim long values inside params for trace display."""
    out: Dict[str, Any] = {}
    for k, v in params.items():
        if isinstance(v, list):
            # Show length + first 3 items
            head = v[:3]
            if len(v) > 3:
                out[k] = head + [f"…+{len(v) - 3}"]
            else:
                out[k] = head
        elif isinstance(v, dict):
            s = json.dumps(v, ensure_ascii=False)
            out[k] = s if len(s) <= 80 else s[:77] + "…"
        else:
            s = str(v)
            out[k] = s if len(s) <= 60 else s[:57] + "…"
    return out
