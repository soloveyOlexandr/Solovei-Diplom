# app/services/parameter_extractor.py
"""
Regex-based parameter extractor.
After the intent classifier determines the ACTION, this module
extracts concrete parameters (cells, ranges, values) from the query text.
"""
import re
import logging
from typing import Dict, Optional, Any

logger = logging.getLogger(__name__)


# ==================== CYRILLIC → LATIN COLUMN FIX ====================
# Users often type column letters in Cyrillic (А, В, С, Е...) instead of Latin (A, B, C, E...)

_CYR_TO_LAT = {
    'А': 'A', 'В': 'B', 'С': 'C', 'Е': 'E', 'Н': 'H',
    'І': 'I', 'К': 'K', 'М': 'M', 'О': 'O', 'Р': 'P',
    'Т': 'T', 'Х': 'X',
    'а': 'a', 'в': 'b', 'с': 'c', 'е': 'e', 'о': 'o',
    'р': 'p', 'х': 'x', 'і': 'i', 'к': 'k', 'м': 'm',
}
_CYR_LETTERS = set(_CYR_TO_LAT.keys())

# Precompiled regex patterns (compiled once at import time)
_CYR_BEFORE_DIGIT_RE = re.compile(r'(?<!\w)([' + ''.join(_CYR_LETTERS) + r']{1,3})(?=\d|:)')
_CYR_AFTER_KEYWORD_RE = re.compile(
    r'((?:стовп(?:чик|ець|ця|ці|чиком|чику|цем|ців)?|колонк[уіае]|колонці)\s+)'
    r'([А-Яа-яA-Za-z]{1,3})\b',
    re.IGNORECASE,
)
# "від А до B", "від С до F" — Cyrillic letters in range context
_CYR_RANGE_CONTEXT_RE = re.compile(
    r'(від\s+)([А-Яа-яA-Za-z]{1,3})(\s+до\s+)([А-Яа-яA-Za-z]{1,3})',
    re.IGNORECASE,
)
# "перед Е", "після С" — Cyrillic letters in insert context
_CYR_INSERT_CONTEXT_RE = re.compile(
    r'((?:перед|після)\s+)([А-Яа-яA-Za-z]{1,3})\b',
    re.IGNORECASE,
)
_CELL_RE = re.compile(r'\b([A-Za-z]{1,3}\d{1,7})\b')
_RANGE_EXPLICIT_RE = re.compile(r'\b([A-Za-z]{1,3}\d{1,7}:[A-Za-z]{1,3}\d{1,7})\b')
_RANGE_COL_RE = re.compile(r'\b([A-Za-z]{1,3}:[A-Za-z]{1,3})\b')
_RANGE_ROW_RE = re.compile(r'\b(\d{1,7}:\d{1,7})\b')

def _fix_cyrillic_columns(text: str) -> str:
    """Replace Cyrillic look-alike letters in column references with Latin equivalents."""
    def _replace_cyr(match):
        s = match.group(1)
        return ''.join(_CYR_TO_LAT.get(ch, ch) for ch in s)

    # Pattern 1: Cyrillic letter(s) directly before digit or colon (А1, В2:С3)
    text = _CYR_BEFORE_DIGIT_RE.sub(_replace_cyr, text)

    # Pattern 2: After "стовпчик/колонку" — column reference that may not be next to a digit
    # "стовпчик А до значення 50" → "стовпчик A до значення 50"
    def _replace_col_after_keyword(match):
        prefix = match.group(1)
        col = match.group(2)
        fixed_col = ''.join(_CYR_TO_LAT.get(ch, ch) for ch in col)
        return prefix + fixed_col

    text = _CYR_AFTER_KEYWORD_RE.sub(_replace_col_after_keyword, text)

    # Pattern 3: "від А до B" — range context
    def _replace_range_context(match):
        prefix1 = match.group(1)
        col1 = ''.join(_CYR_TO_LAT.get(ch, ch) for ch in match.group(2))
        mid = match.group(3)
        col2 = ''.join(_CYR_TO_LAT.get(ch, ch) for ch in match.group(4))
        return prefix1 + col1 + mid + col2

    text = _CYR_RANGE_CONTEXT_RE.sub(_replace_range_context, text)

    # Pattern 4: "перед Е", "після С" — insert context
    def _replace_insert_context(match):
        prefix = match.group(1)
        col = ''.join(_CYR_TO_LAT.get(ch, ch) for ch in match.group(2))
        return prefix + col

    text = _CYR_INSERT_CONTEXT_RE.sub(_replace_insert_context, text)

    return text


# ==================== HELPERS ====================

def _find_cell(text: str) -> Optional[str]:
    """Find a single cell address like A1, B5, AA100."""
    m = _CELL_RE.search(text)
    return m.group(1).upper() if m else None


def _find_range(text: str) -> Optional[str]:
    """Find a range like A1:B10, C:C, 5:5."""
    # Explicit range A1:B10
    m = _RANGE_EXPLICIT_RE.search(text)
    if m:
        return m.group(1).upper()
    # Column range C:C
    m = _RANGE_COL_RE.search(text)
    if m:
        return m.group(1).upper()
    # Row range 5:5
    m = _RANGE_ROW_RE.search(text)
    if m:
        return m.group(1)
    return None


def _find_range_from_natural(text: str) -> Optional[str]:
    """
    Extract range from natural language:
    - 'стовпчик A від 1 до 50' → A1:A50
    - 'колонку B від рядка 3 до 200' → B3:B200
    - 'рядок 5 від A до F' → A5:F5
    - 'від A1 до C10' → A1:C10
    - 'A до значення/рядка 50' → A1:A50
    """
    t = text.lower()

    # "стовпчик/колонку X від Y до Z"
    m = re.search(
        r'(?:стовп(?:чик|ець|ця|ці|чиком|чику|цем|ців)?|колонк[уіае])\s+([A-Za-z]{1,3})\s+від\s+(?:рядка\s+)?(\d+)\s+до\s+(?:рядка\s+)?(\d+)',
        t, re.IGNORECASE
    )
    if m:
        col = m.group(1).upper()
        return f"{col}{m.group(2)}:{col}{m.group(3)}"

    # "стовпчик X до значення/рядка Y" (implicit start from 1)
    m = re.search(
        r'(?:стовп(?:чик|ець|ця|ці|чиком|чику|цем|ців)?|колонк[уіае])\s+([A-Za-z]{1,3})\s+до\s+(?:значення|рядка|рядку)?\s*(\d+)',
        t, re.IGNORECASE
    )
    if m:
        col = m.group(1).upper()
        return f"{col}1:{col}{m.group(2)}"

    # "рядок X від A до Z"
    m = re.search(
        r'рядо?к\s+(\d+)\s+від\s+([A-Za-z]{1,3})\s+до\s+([A-Za-z]{1,3})',
        t, re.IGNORECASE
    )
    if m:
        row = m.group(1)
        return f"{m.group(2).upper()}{row}:{m.group(3).upper()}{row}"

    # "від A1 до B10"
    m = re.search(
        r'від\s+([A-Za-z]{1,3}\d+)\s+до\s+([A-Za-z]{1,3}\d+)',
        t, re.IGNORECASE
    )
    if m:
        return f"{m.group(1).upper()}:{m.group(2).upper()}"

    # "стовпчик X рядки Y-Z"
    m = re.search(
        r'(?:стовп(?:чик|ець|ця|ці)?|колонк[уіа])\s+([A-Za-z]{1,3})\s+рядки\s+(\d+)\s*[-–—]\s*(\d+)',
        t, re.IGNORECASE
    )
    if m:
        col = m.group(1).upper()
        return f"{col}{m.group(2)}:{col}{m.group(3)}"

    # Bare "стовпчик X" / "колонку X" → whole column "X:X"
    m = re.search(
        r'(?:стовп(?:чик|ець|ця|ці|чиком|чику|цем|ців)?|колонк[уіае]|колонці)\s+([A-Za-z]{1,3})\b',
        t, re.IGNORECASE
    )
    if m:
        col = m.group(1).upper()
        return f"{col}:{col}"

    # Bare "рядок N" → whole row "N:N"
    m = re.search(
        r'рядо?к\s+(\d+)\b',
        t, re.IGNORECASE
    )
    if m:
        return f"{m.group(1)}:{m.group(1)}"

    return None


def _find_value(text: str) -> Optional[Any]:
    """
    Extract the value to write/fill from text.
    Tries to find: 'значенням X', 'числом X', 'текстом X', 'одиницями', 'нулями',
    or a standalone number/word after action context.
    """
    t = text.lower()

    # Special words FIRST (unambiguous, highest priority)
    if re.search(r'\bодиниц[яіьями]+\b', t):
        return 1
    if re.search(r'\bнул[яіьями]+\b', t):
        return 0

    # Quoted values first (highest priority): "значенням 'abc def'" or 'реченням "hello world"'
    m = re.search(r'(?:значенням|числом|текстом|словом|реченням)\s+["\'](.+?)["\']', text)
    if m:
        return m.group(1)

    # Named value patterns: "реченням X Y Z" (captures rest of line, preserves case)
    m = re.search(r'(?:реченням|текстом|словом)\s+(.+?)$', text, re.IGNORECASE)
    if m:
        val = m.group(1).strip().strip('"\'')
        if val:
            return _parse_value(val)

    # "значенням X" (single word, exclude "до значення X")
    m = re.search(r'(?<!до\s)значенням\s+(\S+)', t)
    if m:
        return _parse_value(m.group(1))

    # "числом X" (single word)
    m = re.search(r'числом\s+(\S+)', t)
    if m:
        return _parse_value(m.group(1))

    # "заповни ... X" — value at end after range context
    # Find explicit value after range like "C5:C100" or "діапазон X:Y"
    m = re.search(r'(?:[A-Z]\d+:[A-Z]\d+|діапазон\s+\S+)\s+(.+?)$', text, re.IGNORECASE)
    if m:
        val = m.group(1).strip()
        if val:
            return _parse_value(val)

    # Value before range: "заповни X в діапазон..."
    m = re.search(r'заповни\s+(.+?)\s+(?:в|у)\s+(?:діапазон|стовп|колонк|рядо)', text, re.IGNORECASE)
    if m:
        val = m.group(1).strip()
        if val and not re.match(r'^(?:стовп|колонк|рядо|діапазон|від)', val, re.IGNORECASE):
            return _parse_value(val)

    # "запиши/заповни VALUE в CELL"
    m = re.search(r'(?:запиши|заповни|встав|введи|напиши|помісти)\s+(.+?)\s+(?:в|у)\s+', text, re.IGNORECASE)
    if m:
        val = m.group(1).strip()
        # Strip noise words: "значення", "число", "текст", "слово"
        val = re.sub(r'^(?:значення|число|текст|слово)\s+', '', val, flags=re.IGNORECASE)
        if val and not re.match(r'^(?:стовп|колонк|рядо|діапазон)', val, re.IGNORECASE):
            return _parse_value(val)

    return None


def _parse_value(val: str) -> Any:
    """Parse string value to number if possible."""
    # Remove trailing punctuation
    val = val.rstrip('.,;:!?')
    try:
        if '.' in val:
            return float(val)
        return int(val)
    except ValueError:
        return val


def _find_formula(text: str) -> Optional[str]:
    """Find an Excel formula starting with =, or generate one from natural language."""
    # 0. Normalize range separators: користувачі часто пишуть "A14-A16" замість
    # "A14:A16". Замінюємо ТІЛЬКИ якщо обидва кінці виглядають як cell-refs,
    # щоб не ламати "стовпчик A-B" (не діапазон) чи "2024-12-01" (дата).
    normalized = re.sub(
        r'\b([A-Za-z]{1,3}\d+)\s*-\s*([A-Za-z]{1,3}\d+)\b',
        r'\1:\2',
        text
    )

    # 1. Explicit formula in text
    m = re.search(r'(=[A-Z]+\(.+?\))', normalized, re.IGNORECASE)
    if m:
        return m.group(1)
    m = re.search(r'(=[A-Za-z0-9+\-*/().,:]+)', normalized)
    if m:
        return m.group(1)

    # 2. Generate formula from natural language
    return _generate_formula_from_text(normalized)


def _generate_formula_from_text(text: str) -> Optional[str]:
    """Generate an Excel formula from Ukrainian/English description."""
    t = text.lower()

    # Find target column or range
    col = None
    rng = None

    # "стовпчик B" / "колонку A"
    m = re.search(
        r'(?:стовп(?:чик|ець|ця|ці|чиком|чику|цем|ців|чика)?|колонк[уіае]|колонці|column)\s+([A-Za-z]{1,3})',
        text, re.IGNORECASE
    )
    if m:
        col = m.group(1).upper()

    # Explicit range like A1:A100
    m = re.search(r'([A-Za-z]{1,3}\d+:[A-Za-z]{1,3}\d+)', text)
    if m:
        rng = m.group(1).upper()

    target = rng or (f"{col}:{col}" if col else None)
    if not target:
        return None

    # Formula patterns. ВАЖЛИВО: PRODUCT/MULTIPLY перевіряються РАНІШЕ за SUM,
    # бо "добуток" і "сума" — різні агрегації. Аналогічно PRODUCT trigger
    # "помнож" не повинен сплутатись з нічим.
    formulas = [
        # PRODUCT / multiply — "добуток", "помнож", "перемнож"
        (r'(?:добутк|добуток|помнож|перемнож|product|multiply)', f'=PRODUCT({target})'),
        # SUM — підтримуємо «сума/суму/суми/сум»
        (r'(?:підсум|сум[уаи]|\bсум\b|sum|додай все|загальн)', f'=SUM({target})'),
        # AVERAGE
        (r'(?:середн|average|avg)', f'=AVERAGE({target})'),
        # COUNT
        (r'(?:кільк|порахуй|підрахуй|count|скільки)', f'=COUNTA({target})'),
        # MAX
        (r'(?:максим|найбільш|max)', f'=MAX({target})'),
        # MIN
        (r'(?:мінім|найменш|min)', f'=MIN({target})'),
        # COUNTIF >0
        (r'(?:ненул|не\s*нул|nonzero)', f'=COUNTIF({target},"<>0")'),
    ]

    for pattern, formula in formulas:
        if re.search(pattern, t):
            return formula

    return None


def _find_format_type(text: str) -> Optional[str]:
    """Detect format type from text."""
    t = text.lower()
    if any(w in t for w in ['жирн', 'bold', 'товст']):
        return 'bold'
    if any(w in t for w in ['курсив', 'italic', 'похил']):
        return 'italic'
    if any(w in t for w in ['підкресл', 'underline']):
        return 'underline'
    if any(w in t for w in ['зафарбуй', 'залий', 'заливк', 'fill', 'фон', 'колір фону', 'пофарбуй', 'замалюй', 'розфарбуй', 'покрась', 'підсвіти', 'кольоров']):
        return 'fill'
    return None


def _find_color(text: str) -> Optional[str]:
    """Extract color from text. Returns hex code."""
    # Explicit hex
    m = re.search(r'#[0-9A-Fa-f]{6}', text)
    if m:
        return m.group(0).upper()

    t = text.lower()
    colors = {
        'червон': '#FF0000', 'red': '#FF0000',
        'зелен': '#00FF00', 'green': '#00FF00',
        'син': '#0000FF', 'blue': '#0000FF',
        'жовт': '#FFFF00', 'yellow': '#FFFF00',
        'помаранч': '#FFA500', 'orange': '#FFA500',
        'сір': '#808080', 'gray': '#808080', 'grey': '#808080',
        'білий': '#FFFFFF', 'white': '#FFFFFF',
        'чорн': '#000000', 'black': '#000000',
        'рожев': '#FFC0CB', 'pink': '#FFC0CB',
        'фіолетов': '#800080', 'purple': '#800080',
        'блакитн': '#87CEEB', 'cyan': '#00FFFF',
    }
    for keyword, hex_code in colors.items():
        if keyword in t:
            return hex_code
    return None


def _find_chart_type(text: str) -> str:
    """
    Detect chart type from text.

    Якщо користувач явно вказав тип ключовим словом — повертаємо його.
    Якщо ні — повертаємо 'auto', сигналізуючи бекенду, що тип треба
    обрати на основі аналізу даних (LLM + heuristic fallback).
    Раніше дефолт був 'line', що ламало AI-керований вибір.
    """
    t = text.lower()
    if any(w in t for w in ['кругов', 'pie', 'пирог']):
        return 'pie'
    if any(w in t for w in ['лінійн', 'линейн', 'line ', 'line\n', 'line.', 'графік-лінія']):
        return 'line'
    if any(w in t for w in ['стовпчик', 'column', 'гістограм', 'столбч']):
        return 'column'
    if any(w in t for w in ['horizontal bar', 'bar chart', 'смугов', 'горизонтальн']):
        return 'bar'
    if any(w in t for w in ['area', 'площ']):
        return 'area'
    if any(w in t for w in ['scatter', 'розсіюв', 'точков', 'кореляц']):
        return 'scatter'
    return 'auto'  # AI-driven selection in backend


def _find_sort_direction(text: str) -> bool:
    """Detect sort direction. Returns True for ascending, False for descending."""
    t = text.lower()
    if any(w in t for w in ['спадан', 'descend', 'desc', 'найбільш', 'зменш']):
        return False
    return True  # ascending by default


def _find_column_letter(text: str) -> Optional[str]:
    """
    Find a column letter reference like 'за стовпчиком B', 'у колонці C',
    'з колонки A'.

    Раніше regex `колонк[уіае]` не покривав «колонки» (Р.в.) і «колонок»
    (Р.в. множ.) — через що запит «з колонки A видали…» не повертав
    column='A' і extractor падав на дефолтний range='A1:Z10000'.
    Тепер використовуємо `колонк\\w*` що покриває всі відмінки.
    """
    m = re.search(
        r'(?:стовп\w*|колонк\w*|колон\w*|column)\s+([A-Za-z]{1,3})\b',
        text, re.IGNORECASE
    )
    if m:
        return m.group(1).upper()
    # "за B", "по C", "де B" (filter context)
    m = re.search(r'(?:за|по|де|where)\s+([A-Za-z]{1,3})\b', text, re.IGNORECASE)
    if m and len(m.group(1)) <= 3:
        return m.group(1).upper()
    return None


def _find_row_index(text: str) -> Optional[int]:
    """Find row index for insert_row."""
    m = re.search(r'(?:перед|після|before|after)\s+(?:рядком?\s+)?(\d+)', text, re.IGNORECASE)
    if m:
        idx = int(m.group(1))
        if 'після' in text.lower() or 'after' in text.lower():
            return idx + 1
        return idx
    m = re.search(r'рядо?к\s+(\d+)', text, re.IGNORECASE)
    if m:
        return int(m.group(1))
    # "на початку"
    if re.search(r'початк', text.lower()):
        return 1
    return None


def _find_condition(text: str) -> Optional[str]:
    """Find filter condition like >100, <50, =Kyiv."""
    m = re.search(r'([><=!]+\s*\S+)', text)
    if m:
        return m.group(1).strip()
    # "більше X", "менше X", "дорівнює X"
    t = text.lower()
    m = re.search(r'більше\s+(\d+)', t)
    if m:
        return f">{m.group(1)}"
    m = re.search(r'менше\s+(\d+)', t)
    if m:
        return f"<{m.group(1)}"
    m = re.search(r'(?:дорівнює|рівне?)\s+(\S+)', t)
    if m:
        return f"={m.group(1)}"
    m = re.search(r'не\s+(?:дорівнює|рівне?)\s+(\S+)', t)
    if m:
        return f"<>{m.group(1)}"
    return None


# ==================== MAIN EXTRACTOR ====================

# Maps action names to their parameter extraction logic.
# Each extractor returns a dict of params or None if extraction failed.

def _extract_write_cell(text: str) -> Optional[Dict[str, Any]]:
    cell = _find_cell(text)
    value = _find_value(text)
    if cell and value is not None:
        return {"cell": cell, "value": value}
    return None


def _extract_fill_range(text: str) -> Optional[Dict[str, Any]]:
    rng = _find_range(text) or _find_range_from_natural(text)
    value = _find_value(text)
    if rng and value is not None:
        return {"range": rng, "value": value}
    return None


def _extract_read_cell(text: str) -> Optional[Dict[str, Any]]:
    cell = _find_cell(text)
    if cell:
        return {"cell": cell}
    return None


def _extract_read_range(text: str) -> Optional[Dict[str, Any]]:
    rng = _find_range(text) or _find_range_from_natural(text)
    if rng:
        return {"range": rng}
    return None


def _find_target_cell(text: str) -> Optional[str]:
    """Find target cell for formula result — skip cells that are part of ranges."""
    # Remove ranges first so we don't pick A1 from A1:A100. Підтримуємо обидва
    # варіанти: A1:A100 (canonical) і A1-A100 (як часто пишуть користувачі).
    cleaned = re.sub(r'[A-Za-z]{1,3}\d+\s*[:\-]\s*[A-Za-z]{1,3}\d+', '', text)
    # «у клітинці D5», «в комірці D5», «в комірку D5»
    m = re.search(
        r'(?:у|в|in)\s+(?:клітинці|клітинку|клітину|комірці|комірку|cell)\s+([A-Za-z]{1,3}\d{1,7})\b',
        cleaned, re.IGNORECASE
    )
    if m:
        return m.group(1).upper()
    # «в B1», «у C1», «in D1»
    m = re.search(r'(?:в|у|in)\s+([A-Za-z]{1,3}\d{1,7})\b', cleaned, re.IGNORECASE)
    if m:
        return m.group(1).upper()
    # Any standalone cell
    return _find_cell(cleaned)


def _extract_apply_formula(text: str) -> Optional[Dict[str, Any]]:
    cell = _find_target_cell(text)
    formula = _find_formula(text)
    if formula and cell:
        return {"cell": cell, "formula": formula}
    if formula:
        # Try to pick a sensible default cell
        # If formula references column B, put result in a different column
        m = re.search(r'=\w+\(([A-Z])', formula)
        if m:
            # Put result one column to the right
            src_col = m.group(1)
            dst_col = chr(ord(src_col) + 1) if src_col < 'Z' else 'A'
            return {"cell": f"{dst_col}1", "formula": formula}
        return {"cell": "A1", "formula": formula}
    return None


def _extract_clear_range(text: str) -> Optional[Dict[str, Any]]:
    rng = _find_range(text) or _find_range_from_natural(text)
    if rng:
        return {"range": rng}
    # Default: "очисти все" / "видали все" → whole sheet
    t = text.lower()
    if any(w in t for w in ['все', 'усе', 'всю', 'таблиц', 'all', 'everything']):
        return {"range": "A1:Z10000"}
    return None


def _extract_format_range(text: str) -> Optional[Dict[str, Any]]:
    rng = _find_range(text) or _find_range_from_natural(text) or _find_cell(text)
    fmt = _find_format_type(text)

    # Smart defaults for common patterns
    if not rng:
        t = text.lower()
        if any(w in t for w in ['заголовк', 'шапк', 'header', 'першу строк', 'перший рядок']):
            rng = "1:1"
        elif any(w in t for w in ['все', 'всю', 'таблиц', 'all']):
            rng = "A1:Z10000"
        elif any(w in t for w in ['виділ', 'select']):
            rng = "SELECTION"

    if rng and fmt:
        params: Dict[str, Any] = {"range": rng, "format_type": fmt}
        if fmt == "fill":
            color = _find_color(text)
            if color:
                params["color"] = color
        return params
    return None


def _extract_sort_range(text: str) -> Optional[Dict[str, Any]]:
    rng = _find_range(text)
    column = _find_column_letter(text)
    if column:
        return {
            "range": rng or "A1:Z1000",  # default large range
            "column": column,
            "ascending": _find_sort_direction(text),
        }
    # Default: "відсортуй"/"посортуй" без колонки → sort by A
    t = text.lower()
    if any(w in t for w in ['сортуй', 'sort', 'посортуй', 'відсортуй']):
        return {
            "range": rng or "A1:Z1000",
            "column": "A",
            "ascending": _find_sort_direction(text),
        }
    return None


def _extract_create_chart(text: str) -> Optional[Dict[str, Any]]:
    """
    Extract params for create_chart.

    Якщо користувач НЕ вказав явний діапазон — ставимо sentinel "AUTO".
    Backend (ai_service._resolve_chart_params) розрезолвить це у реальні
    bounds таблиці перед валідацією. Раніше дефолт "A1:B10" був жорстким
    і не залежав від реальної таблиці — це ламало візуалізацію великих
    даних.
    """
    rng = _find_range(text) or _find_range_from_natural(text)
    chart_type = _find_chart_type(text)
    return {
        "data_range": rng or "AUTO",
        "chart_type": chart_type,
        "title": "Chart",
    }


def _extract_insert_row(text: str) -> Optional[Dict[str, Any]]:
    row = _find_row_index(text)
    if row:
        return {"row_index": row}
    return None


def _extract_insert_column(text: str) -> Optional[Dict[str, Any]]:
    """
    Extract column for insert_column: 'встав стовпчик перед E' → column E.

    ВАЖЛИВО: Повертаємо None коли в запиті немає insertion-семантики
    («перед/після/before/after/порожн/додай/встав»). Раніше функція мала
    bare-fallback на `_find_column_letter`, через що запити типу
    «заповни стовпчик H значенням 42» класифікувались як insert_column,
    бо extractor успішно витягав column='H'. Без insertion-cue це
    point до fill_range / write_cell, а не insert.
    """
    t = text.lower()

    # Жорсткий guard: insertion-семантика обов'язкова
    has_insertion_cue = any(cue in t for cue in [
        "перед", "після", "before", "after", "порожн",
        "додай стовп", "додай колон", "додати стовп", "додати колон",
        "встав стовп", "встав колон", "вставити стовп", "вставити колон",
        "insert column", "insert col",
    ])
    if not has_insertion_cue:
        return None

    # "перед стовпчиком/колонкою X" or "перед X"
    m = re.search(
        r'перед\s+(?:стовп(?:чик|ець|ця|ці|чиком|чику|цем|ців)?|колонк[оюіае]ю?|колонці)?\s*([A-Za-z]{1,3})\b',
        text, re.IGNORECASE
    )
    if m:
        return {"column": m.group(1).upper()}

    # "після стовпчика/колонки X" → next column
    m = re.search(
        r'після\s+(?:стовп(?:чик|ець|ця|ці|чиком|чику|цем|ців)?а?|колонк[иіа]|колонці)?\s*([A-Za-z]{1,3})\b',
        text, re.IGNORECASE
    )
    if m:
        col = m.group(1).upper()
        # Next column: A→B, B→C, etc.
        next_col = chr(ord(col[0]) + 1) if col[0] < 'Z' else col
        return {"column": next_col}

    # Bare "стовпчик X" / "колонку X" — лише якщо є insertion-cue (перевірено вище)
    col = _find_column_letter(text)
    if col:
        return {"column": col}

    return None


def _extract_filter_data(text: str) -> Optional[Dict[str, Any]]:
    rng = _find_range(text)
    column = _find_column_letter(text)
    condition = _find_condition(text)
    if column and condition:
        return {
            "range": rng or "A1:Z1000",
            "column": column,
            "condition": condition,
        }
    return None


# ── clear_matching_cells ───────────────────────────────────────
# Евристичний парсер операторів з природної мови. Дозволяє обходити Tier 2 (LLM)
# на простих запитах на кшталт «видали менше 10 у A» — Ollama не встигає, модель
# таймаутить на неструктурованих даних. Regex тут швидкий і надійний.

_OP_PATTERNS = [
    # Текстові «менше/більше/рівн/кратн/порожн…»
    (re.compile(r'\b(менше|менших|менш як|less than|<=)\s*(\d+(?:[.,]\d+)?)', re.IGNORECASE), "lt"),
    (re.compile(r'\b(більше|більших|більш як|greater than|>=)\s*(\d+(?:[.,]\d+)?)', re.IGNORECASE), "gt"),
    (re.compile(r'\b(не\s+дорівн\w*|не\s+рівн\w*|not equal to|<>|!=)\s*(-?\d+(?:[.,]\d+)?|"[^"]+"|\'[^\']+\'|\S+)', re.IGNORECASE), "ne"),
    (re.compile(r'\b(дорівн\w*|рівн\w*|equal to|=)\s*(-?\d+(?:[.,]\d+)?|"[^"]+"|\'[^\']+\'|\S+)', re.IGNORECASE), "eq"),
    (re.compile(r'\b(кратн[еоі]|кратн[ає]|divisible by|multiple of|mod)\s*(\d+)', re.IGNORECASE), "mod0"),
    (re.compile(r'\b(містять|містить|містит|contains|which contain)\s*["«]?([^"»]+?)["»]?(?:\s|$|[,\.])', re.IGNORECASE), "contains"),
    (re.compile(r'\b(починаєтьс\w*|starts with)\s*["«]?([^"»]+?)["»]?(?:\s|$|[,\.])', re.IGNORECASE), "startswith"),
    (re.compile(r'\b(закінчуєтьс\w*|ends with)\s*["«]?([^"»]+?)["»]?(?:\s|$|[,\.])', re.IGNORECASE), "endswith"),
]

# ── Word numerals → digits ────────────────────────────────────
# Тестер показав, що "кратні трьом" не матчиться regex-ом _OP_PATTERNS,
# який вимагає `\d+`. Робимо препроцесор, який замінює українські/англійські
# числівники у словесній формі (усі відмінки 2-10) на цифри ПЕРЕД тим, як
# regex-и _OP_PATTERNS починають пошук.
#
# Перелік форм: називний/родовий/давальний/знахідний/орудний/місцевий
# для 2-10. Знак апострофа підтримуємо у трьох варіантах: U+0027, U+02BC, U+2032.
_NUMERAL_ALIASES = [
    (r"\b(двом|двох|двома|дв[іае]|двоє)\b",                                   "2"),
    (r"\b(трьом|трьох|трьома|три|троє|трох)\b",                              "3"),
    (r"\b(чотирьом|чотирьох|чотирма|чотири|четверо)\b",                      "4"),
    (r"\b(п['ʼ\u2032]ятьом|п['ʼ\u2032]яти|п['ʼ\u2032]ять|п['ʼ\u2032]ятьма)\b", "5"),
    (r"\b(шістьом|шести|шістьма|шість)\b",                                   "6"),
    (r"\b(сімом|семи|сім['ʼ\u2032]ма|сім)\b",                                "7"),
    (r"\b(вісьмом|восьми|вісьма|вісім)\b",                                   "8"),
    (r"\b(дев['ʼ\u2032]ятьом|дев['ʼ\u2032]яти|дев['ʼ\u2032]ять)\b",          "9"),
    (r"\b(десятьом|десяти|десять)\b",                                         "10"),
    # Англійські бонусом
    (r"\btwo\b",   "2"),
    (r"\bthree\b", "3"),
    (r"\bfour\b",  "4"),
    (r"\bfive\b",  "5"),
    (r"\bsix\b",   "6"),
    (r"\bseven\b", "7"),
    (r"\beight\b", "8"),
    (r"\bnine\b",  "9"),
    (r"\bten\b",   "10"),
]
_NUMERAL_ALIASES_COMPILED = [(re.compile(p, re.IGNORECASE), repl) for p, repl in _NUMERAL_ALIASES]


def _apply_word_numerals(text: str) -> str:
    """Замінює українські/англійські числівники (2-10, різні відмінки) на цифри.
    Застосовується перед regex-match у _extract_operator_value, щоб конструкції
    типу «кратні трьом», «менше п'яти», «less than two» ловилися без LLM."""
    out = text
    for pat, repl in _NUMERAL_ALIASES_COMPILED:
        out = pat.sub(repl, out)
    return out

_LETTER_RE = re.compile(r'буквою?\s+["«]?([а-яa-zіїєґ])["»]?|літер[ою]\s+["«]?([а-яa-zіїєґ])["»]?|символом\s+["«]?(\S)["»]?', re.IGNORECASE)


def _extract_operator_value(text: str):
    """Return (operator, value) from natural language, or (None, None)."""
    # Препроцес: «кратні трьом» → «кратні 3», «менше п'яти» → «менше 5»,
    # щоб regex-и _OP_PATTERNS (які шукають \d+) ловили словесні числівники.
    text = _apply_word_numerals(text)
    tl = text.lower()
    # Спец-випадки «нулі», «порожні», «негативні»
    if re.search(r'\bнул[іьия]\b|\bзер[ао]\b|\bzero(s)?\b', tl):
        return "eq", 0
    if 'порожн' in tl or 'empty' in tl:
        return "empty", None
    if "не порожн" in tl or "not empty" in tl:
        return "not_empty", None
    if re.search(r"негативн|від'ємн|відємн|negative", tl):
        return "lt", 0
    if re.search(r"додатн|positive", tl):
        return "gt", 0
    if re.search(r"парн", tl) and "непарн" not in tl:
        return "mod0", 2
    if "непарн" in tl:
        # «непарне» ≠ mod0, але ми мапимо як "не кратне 2" — спрощено: ne + (парне)
        # Для простоти залишимо як no-match → Tier 2 спробує (але клас рідкісний)
        pass

    # «буква / літера / символ "о"» → contains
    m = _LETTER_RE.search(text)
    if m:
        letter = m.group(1) or m.group(2) or m.group(3)
        if letter:
            return "contains", letter

    for pat, op in _OP_PATTERNS:
        m = pat.search(text)
        if m:
            raw = m.group(2).strip().strip('"«»\'')
            return op, _parse_value(raw)

    return None, None


def _extract_clear_matching_cells(text: str) -> Optional[Dict[str, Any]]:
    rng = _find_range(text)
    if not rng:
        col = _find_column_letter(text)
        if col:
            rng = f"{col}:{col}"
        else:
            rng = "A1:Z10000"  # fallback — handler звузить до used-range
    op, val = _extract_operator_value(text)
    if not op:
        return None
    params = {"range": rng, "operator": op}
    if val is not None:
        params["value"] = val
    return params


def _extract_delete_rows_matching(text: str) -> Optional[Dict[str, Any]]:
    col = _find_column_letter(text)
    op, val = _extract_operator_value(text)
    if not op:
        return None
    # Якщо не знайшли колонку, залишимо за замовчуванням A (handler скаже)
    # Краще fail, щоб Tier 2 спробувало визначити з контексту таблиці.
    if not col:
        return None
    params = {"column": col, "operator": op}
    if val is not None:
        params["value"] = val
    rng = _find_range(text)
    if rng:
        params["range"] = rng
    return params


def _find_row_for_column_scan(text: str) -> Optional[int]:
    """Номер рядка для delete_columns_matching.
    Шукаємо «у першому рядку», «у рядку 2», «в першій строці», «in row 1».
    За замовчуванням — 1 (найчастіший сценарій: сканування заголовків)."""
    t = text.lower()

    # «першому/першій» → 1; «другому/другій» → 2; «третьому/третій» → 3
    word_to_num = [
        (r"\bперш[иойуі][мй]?\b", 1),
        (r"\bдруг[иойуі][мй]?\b", 2),
        (r"\bтрет[иьйоеі][мй]?\b", 3),
        (r"\bчетверт[иойуі][мй]?\b", 4),
        (r"\bп['ʼ\u2032]ят[иойуі][мй]?\b", 5),
    ]
    for pat, n in word_to_num:
        if re.search(pat, t, re.IGNORECASE):
            return n

    # «у рядку 2», «в рядку 3», «in row 2»
    m = re.search(r'(?:у|в|in)\s+(?:рядку|рядок|row)\s+(\d+)', t, re.IGNORECASE)
    if m:
        return int(m.group(1))

    # «рядок 2» без прийменника
    m = re.search(r'\b(?:рядку|рядок|row)\s+(\d+)\b', t, re.IGNORECASE)
    if m:
        return int(m.group(1))

    # «заголовок/заголовку/header» → 1
    if re.search(r'заголовк|header', t, re.IGNORECASE):
        return 1

    return None


def _extract_delete_columns_matching(text: str) -> Optional[Dict[str, Any]]:
    """Extractor для delete_columns_matching.
    Шукає оператор + значення (те саме, що й delete_rows_matching), плюс row.
    Якщо користувач не вказав рядок явно — за замовчуванням 1 (заголовки).
    """
    op, val = _extract_operator_value(text)
    if not op:
        return None
    row = _find_row_for_column_scan(text)
    if row is None:
        # Якщо нема явної згадки рядка/заголовка — спираємось на найчастіший сценарій
        # (користувачі зазвичай видаляють колонки за заголовком у першому рядку).
        row = 1
    params = {"row": row, "operator": op}
    if val is not None:
        params["value"] = val
    rng = _find_range(text)
    if rng:
        params["range"] = rng
    return params


def _extract_swap_cells(text: str) -> Optional[Dict[str, Any]]:
    # Шукаємо 2 одиночні клітинки (A1, G14, Z100)
    cells = re.findall(r'\b\$?[A-Za-z]{1,3}\$?\d+\b', text)
    if len(cells) < 2:
        return None
    return {"cell_a": cells[0].upper(), "cell_b": cells[1].upper()}


def _extract_swap_ranges(text: str) -> Optional[Dict[str, Any]]:
    # 1) Пряме «X:Y» чи «N:M» — знайти 2 діапазони
    ranges = re.findall(r'\b[A-Za-z]{1,3}:[A-Za-z]{1,3}\b|\b\d+:\d+\b', text)
    if len(ranges) >= 2:
        return {"range_a": ranges[0].upper(), "range_b": ranges[1].upper()}
    # 2) «стовпчики C і D» / «колонки A та B»
    m = re.search(r'(?:стовпц|стовпчик|колон)\w*\s+([A-Za-z])\s*(?:і|та|and|,)\s*([A-Za-z])', text, re.IGNORECASE)
    if m:
        a, b = m.group(1).upper(), m.group(2).upper()
        return {"range_a": f"{a}:{a}", "range_b": f"{b}:{b}"}
    # 3) «рядки 3 і 5»
    m = re.search(r'(?:рядк|рядок|row)\w*\s+(\d+)\s*(?:і|та|and|,)\s*(\d+)', text, re.IGNORECASE)
    if m:
        return {"range_a": f"{m.group(1)}:{m.group(1)}", "range_b": f"{m.group(2)}:{m.group(2)}"}
    return None


def _extract_merge_cells(text: str) -> Optional[Dict[str, Any]]:
    """
    Витягує діапазон для merge_cells.

    Підтримує:
      - явний діапазон «A1:B2»
      - кутові точки «A1 і B2», «A1 та B2», «A1 and B2», «A1, B2» → A1:B2
        (будуємо прямокутник, що охоплює обидві комірки)
    """
    rng = _find_range(text)
    if rng:
        return {"range": rng}

    # Дві окремі cell-refs, з'єднані «і / та / and / , / -» — кутові точки
    m = re.search(
        r'\b([A-Za-z]{1,3})(\d{1,7})\b\s*(?:і|та|и|and|,|-|та з)\s*\b([A-Za-z]{1,3})(\d{1,7})\b',
        text, re.IGNORECASE
    )
    if m:
        c1, r1 = m.group(1).upper(), int(m.group(2))
        c2, r2 = m.group(3).upper(), int(m.group(4))
        # Нормалізуємо порядок: ліво-верх → право-низ
        col_a, col_b = sorted([c1, c2], key=lambda c: (len(c), c))
        row_a, row_b = sorted([r1, r2])
        # Якщо одна точка — нема сенсу merge
        if col_a == col_b and row_a == row_b:
            return None
        return {"range": f"{col_a}{row_a}:{col_b}{row_b}"}

    return None


def _extract_unmerge_cells(text: str) -> Optional[Dict[str, Any]]:
    rng = _find_range(text)
    if rng:
        return {"range": rng}
    return None


def _extract_highlight_matching_cells(text: str) -> Optional[Dict[str, Any]]:
    rng = _find_range(text)
    if not rng:
        col = _find_column_letter(text)
        if col:
            rng = f"{col}:{col}"
        else:
            rng = "A1:Z10000"
    op, val = _extract_operator_value(text)
    color = _find_color(text)
    if not op or not color:
        return None
    params = {"range": rng, "operator": op, "color": color}
    if val is not None:
        params["value"] = val
    return params


def _extract_copy_range(text: str) -> Optional[Dict[str, Any]]:
    # «скопіюй A1:A10 у B1», «продублюй стовпчик C у E»
    # Шукаємо source (діапазон чи колонка/рядок) і destination (початкова клітинка)
    # Source: повний діапазон типу A1:A10 АБО A:A / 1:1
    src_m = re.search(r'\b([A-Za-z]{1,3}\d+:[A-Za-z]{1,3}\d+|[A-Za-z]{1,3}:[A-Za-z]{1,3}|\d+:\d+)\b', text)
    # Destination: одиночна клітинка ПІСЛЯ «в/у/to/into»
    dst_m = re.search(r'(?:\bв\b|\bу\b|\bto\b|\binto\b)\s+(\$?[A-Za-z]{1,3}\$?\d+)\b', text, re.IGNORECASE)

    src = src_m.group(1) if src_m else None
    dst = dst_m.group(1) if dst_m else None

    # Якщо source — просто «стовпчик C»/«колонку D»
    if not src:
        col_m = re.search(r'(?:стовпчик|стовпц|колон|column)\w*\s+([A-Za-z])\b', text, re.IGNORECASE)
        if col_m:
            src = f"{col_m.group(1).upper()}:{col_m.group(1).upper()}"

    if src and dst:
        return {"source": src.upper(), "destination": dst.upper()}
    return None


# Registry: action_name → extractor function
EXTRACTORS: Dict[str, callable] = {
    "write_cell": _extract_write_cell,
    "fill_range": _extract_fill_range,
    "read_cell": _extract_read_cell,
    "read_range": _extract_read_range,
    "apply_formula": _extract_apply_formula,
    "clear_range": _extract_clear_range,
    "format_range": _extract_format_range,
    "sort_range": _extract_sort_range,
    "create_chart": _extract_create_chart,
    "insert_row": _extract_insert_row,
    "insert_column": _extract_insert_column,
    "filter_data": _extract_filter_data,
    "clear_matching_cells": _extract_clear_matching_cells,
    "delete_rows_matching": _extract_delete_rows_matching,
    "delete_columns_matching": _extract_delete_columns_matching,
    "swap_cells": _extract_swap_cells,
    "swap_ranges": _extract_swap_ranges,
    "merge_cells": _extract_merge_cells,
    "unmerge_cells": _extract_unmerge_cells,
    "copy_range": _extract_copy_range,
    "highlight_matching_cells": _extract_highlight_matching_cells,
}


def extract_parameters(action: str, query: str) -> Optional[Dict[str, Any]]:
    """
    Extract parameters for the given action from the query text.
    Returns dict of params, or None if extraction failed.
    """
    extractor = EXTRACTORS.get(action)
    if not extractor:
        logger.warning(f"[ParamExtractor] No extractor for action: {action}")
        return None

    # Fix Cyrillic look-alike letters in column references
    query = _fix_cyrillic_columns(query)

    try:
        params = extractor(query)
        if params:
            logger.info(f"[ParamExtractor] {action}: {params}")
        else:
            logger.warning(f"[ParamExtractor] Failed to extract params for {action} from: '{query}'")
        return params
    except Exception as e:
        logger.error(f"[ParamExtractor] Error extracting {action}: {e}")
        return None
