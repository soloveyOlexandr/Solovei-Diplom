# app/services/table_context.py
"""
Smart Table Context Builder.
Builds compact, informative table summaries for LLM prompts
instead of dumping raw rows.
"""
import logging
import re
from typing import List, Any, Optional, Dict
from collections import Counter
from app.models.schemas import TableData, SelectionData

logger = logging.getLogger(__name__)

# ── Thresholds ────────────────────────────────────────────
SMALL_TABLE_MAX_ROWS = 15
MEDIUM_TABLE_MAX_ROWS = 50

# How many top values to show for categorical columns
TOP_VALUES_COUNT = 4


class TableContextBuilder:
    """Builds a compact context string from TableData for the LLM."""

    @staticmethod
    def bounds_hint(table_data: Optional[TableData]) -> str:
        """Один короткий рядок для вставки у SYSTEM PROMPT, щоб модель
        не вигадувала посилання поза межами таблиці.

        Формат:
          "Current sheet bounds: 25 rows × 5 columns (A..E). Headers: Name, Category, ….
           NEVER reference columns beyond E or rows beyond 26."

        Якщо таблиця порожня — повертаємо порожній рядок (нічого не інʼєктуємо).
        """
        if not table_data or not table_data.headers:
            return ""
        headers = table_data.headers
        n_cols = len(headers)
        n_rows_data = len(table_data.rows or [])
        end_col = _col_letter(n_cols)
        last_data_row = n_rows_data + 1  # +1 за header-рядок

        # Перші 6 заголовків, решту — хвостиком "…". Не >60 символів сумарно.
        names = []
        total = 0
        for h in headers[:6]:
            s = str(h).strip() or "?"
            if total + len(s) > 55:
                break
            names.append(s)
            total += len(s) + 2  # кома + пробіл
        if len(headers) > len(names):
            names.append("…")
        headers_line = ", ".join(names) if names else "(без заголовків)"

        return (
            f"Current sheet bounds: {n_rows_data} data rows × {n_cols} columns "
            f"(A..{end_col}), including header row 1. Headers: {headers_line}. "
            f"NEVER reference columns beyond {end_col} or rows beyond {last_data_row} "
            f"unless the user explicitly asks for a larger range."
        )

    @staticmethod
    def build(table_data: Optional[TableData], selection: Optional[SelectionData] = None) -> str:
        """
        Main entry point.  Returns a ready-to-use context string,
        or empty string if no data.
        """
        if not table_data or not table_data.headers:
            return ""

        headers = table_data.headers
        rows = table_data.rows or []
        n_rows = len(rows)
        n_cols = len(headers)
        sheet = table_data.sheet_name or "Sheet1"

        # Calculate end column letter
        end_col = _col_letter(n_cols)
        end_row = n_rows + 1  # +1 for header row
        table_range = f"A1:{end_col}{end_row}"

        parts: List[str] = []

        # ── 1. Header line ──────────────────────────────
        parts.append(f'Таблиця "{sheet}" | {table_range} | {n_rows} рядків × {n_cols} колонок')
        parts.append(f'Заголовки: рядок 1 (A1:{end_col}1). Дані: рядки 2–{end_row} (A2:{end_col}{end_row}).')

        # ── 2. Column metadata ──────────────────────────
        col_meta = _analyze_columns(headers, rows)
        parts.append("")
        parts.append("Колонки (використовуй САМЕ ці діапазони, не вигадуй інші):")
        for cm in col_meta:
            # Format:  A "Категорія" | header A1, дані A2:A4 | текст, 3 значень …
            header_cell = f"{cm['letter']}1"
            data_range = cm['data_range'] or "—"
            parts.append(
                f"  {cm['letter']} \"{cm['name']}\" | header {header_cell}, data {data_range} | {cm['summary']}"
            )

        # ── 3. Selection context ────────────────────────
        if selection:
            sel_ctx = _build_selection_context(selection, headers)
            if sel_ctx:
                parts.append("")
                parts.append(sel_ctx)

        # ── 4. Sample rows ──────────────────────────────
        sample = _select_sample_rows(headers, rows, n_rows)
        if sample:
            parts.append("")
            parts.append(sample)

        return "\n".join(parts)


# ═══════════════════════════════════════════════════════════
# Internal helpers
# ═══════════════════════════════════════════════════════════

def _col_letter(n: int) -> str:
    """1 → A, 26 → Z, 27 → AA, etc."""
    result = ""
    while n > 0:
        n -= 1
        result = chr(65 + n % 26) + result
        n //= 26
    return result or "A"


def _col_to_index(col: str) -> int:
    """A→0, B→1, Z→25, AA→26, etc."""
    result = 0
    for c in col.upper():
        result = result * 26 + (ord(c) - ord('A') + 1)
    return result - 1  # 0-based


_RANGE_RE = re.compile(r'^([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?$')


def _parse_range(address: str):
    """Parse 'B2:D8' → (col_start, row_start, col_end, row_end) all 0-based.
    Returns None on failure."""
    addr = address.split('!')[-1].strip()
    m = _RANGE_RE.match(addr)
    if not m:
        return None
    c1 = _col_to_index(m.group(1))
    r1 = int(m.group(2)) - 1  # 0-based
    if m.group(3) and m.group(4):
        c2 = _col_to_index(m.group(3))
        r2 = int(m.group(4)) - 1
    else:
        c2, r2 = c1, r1
    return c1, r1, c2, r2


def _build_selection_context(
    selection: SelectionData,
    table_headers: Optional[List[str]] = None,
) -> str:
    """Build rich selection context for the LLM."""
    address = selection.address
    cell_count = selection.cell_count or 0
    values = selection.values

    # Single cell selected — minimal context
    if cell_count <= 1 and not values:
        return f"[Виділено: {address}]"

    parts: List[str] = []
    parts.append(f"[Виділено: {address} — {cell_count} комірок]")

    parsed = _parse_range(address)
    if not parsed:
        return parts[0]

    c1, r1, c2, r2 = parsed
    n_cols_sel = c2 - c1 + 1

    # Map selected columns to table headers
    sel_headers: List[str] = []
    if table_headers:
        for ci in range(c1, min(c2 + 1, len(table_headers))):
            letter = _col_letter(ci + 1)
            sel_headers.append(f'{letter} "{table_headers[ci]}"')
        if sel_headers:
            parts.append(f"Стовпці: {', '.join(sel_headers)}")

    # Display names for the table header row
    col_names = []
    if table_headers:
        for ci in range(c1, min(c2 + 1, len(table_headers))):
            col_names.append(table_headers[ci])
    if len(col_names) < n_cols_sel:
        col_names += [_col_letter(c1 + j + 1) for j in range(len(col_names), n_cols_sel)]

    if not values or len(values) == 0:
        return "\n".join(parts)

    # Determine data rows (skip header row if selection starts at row 1)
    data_rows = values
    if r1 == 0 and table_headers:
        # Row 1 is header — skip it
        data_rows = values[1:] if len(values) > 1 else []

    if not data_rows:
        return "\n".join(parts)

    # Build compact value table (max 10 rows shown)
    MAX_SHOW = 10
    parts.append("Значення виділення:")
    header_line = "| " + " | ".join(str(h) for h in col_names) + " |"
    sep_line = "|" + "|".join("---" for _ in col_names) + "|"
    parts.append(header_line)
    parts.append(sep_line)

    show_rows = data_rows[:MAX_SHOW]
    for row in show_rows:
        cells = []
        for j in range(n_cols_sel):
            v = row[j] if j < len(row) else ""
            cells.append(_truncate(str(v) if v is not None else "", 20))
        parts.append("| " + " | ".join(cells) + " |")

    if len(data_rows) > MAX_SHOW:
        parts.append(f"… ще {len(data_rows) - MAX_SHOW} рядків")

    # Stats for numeric columns
    stats = []
    for j in range(n_cols_sel):
        col_vals = [row[j] if j < len(row) else None for row in data_rows]
        numbers = [n for n in (_to_number(v) for v in col_vals) if n is not None]
        if len(numbers) >= 2:
            mn, mx = min(numbers), max(numbers)
            avg = sum(numbers) / len(numbers)
            total = sum(numbers)
            fmt = lambda x: f"{x:.0f}" if x == int(x) else f"{x:.1f}"
            name = col_names[j] if j < len(col_names) else f"Col{j+1}"
            stats.append(f"{name}: мін {fmt(mn)}, макс {fmt(mx)}, сер {fmt(avg)}, сума {fmt(total)}")

    if stats:
        parts.append("Статистика: " + "; ".join(stats))

    return "\n".join(parts)


def _guess_type(values: List[Any]) -> str:
    """Guess column type: число / текст / дата / пусто / змішаний."""
    non_empty = [v for v in values if v is not None and str(v).strip() != ""]
    if not non_empty:
        return "пусто"

    nums = 0
    dates = 0
    texts = 0

    for v in non_empty:
        if isinstance(v, (int, float)):
            nums += 1
            continue
        s = str(v).strip()
        # Try number
        try:
            float(s.replace(",", ".").replace(" ", ""))
            nums += 1
            continue
        except ValueError:
            pass
        # Simple date heuristic: contains - or / and has digits
        if (("-" in s or "/" in s) and any(c.isdigit() for c in s)
                and len(s) <= 25 and sum(c.isdigit() for c in s) >= 4):
            dates += 1
        else:
            texts += 1

    total = len(non_empty)
    # Dominant type (>70%)
    if nums / total > 0.7:
        return "число"
    if dates / total > 0.7:
        return "дата"
    if texts / total > 0.7:
        return "текст"
    return "змішаний"


def _to_number(v: Any) -> Optional[float]:
    """Try to convert value to float."""
    if isinstance(v, (int, float)):
        return float(v)
    if v is None:
        return None
    s = str(v).strip().replace(",", ".").replace(" ", "")
    try:
        return float(s)
    except ValueError:
        return None


def _analyze_columns(headers: List[str], rows: List[List[Any]]) -> List[Dict]:
    """Analyze each column and return metadata list."""
    result = []
    n_rows = len(rows)
    for i, header in enumerate(headers):
        values = [row[i] if i < len(row) else None for row in rows]
        non_empty = [v for v in values if v is not None and str(v).strip() != ""]
        col_type = _guess_type(values)
        letter = _col_letter(i + 1)

        # Data range for this column: rows 2 (first data row) through n_rows+1
        if n_rows == 0:
            data_range = ""
        elif n_rows == 1:
            data_range = f"{letter}2"
        else:
            data_range = f"{letter}2:{letter}{n_rows + 1}"

        summary_parts = [col_type, f"{len(non_empty)} значень"]

        if col_type == "число":
            numbers = [n for n in (_to_number(v) for v in non_empty) if n is not None]
            if numbers:
                mn, mx = min(numbers), max(numbers)
                avg = sum(numbers) / len(numbers)
                total = sum(numbers)
                # Format nicely: integers without decimals
                fmt = lambda x: f"{x:.0f}" if x == int(x) else f"{x:.1f}"
                summary_parts.append(f"мін: {fmt(mn)}, макс: {fmt(mx)}, сер: {fmt(avg)}, сума: {fmt(total)}")

        elif col_type == "текст":
            unique = set(str(v).strip() for v in non_empty)
            summary_parts.append(f"{len(unique)} унікальних")
            if len(unique) <= 20:
                # Show top values
                counter = Counter(str(v).strip() for v in non_empty)
                top = counter.most_common(TOP_VALUES_COUNT)
                top_str = ", ".join(f"{val}: {cnt}" for val, cnt in top)
                if len(unique) > TOP_VALUES_COUNT:
                    top_str += "…"
                summary_parts.append(f"({top_str})")

        elif col_type == "дата":
            str_vals = sorted(str(v).strip() for v in non_empty)
            if str_vals:
                summary_parts.append(f"від {str_vals[0]} до {str_vals[-1]}")

        elif col_type == "пусто":
            summary_parts = ["пусто"]

        result.append({
            "letter": letter,
            "name": header,
            "type": col_type,
            "data_range": data_range,
            "summary": ", ".join(summary_parts),
        })

    return result


def _select_sample_rows(
    headers: List[str], rows: List[List[Any]], n_rows: int
) -> str:
    """Build a markdown table with sample rows, adaptive to table size."""
    if n_rows == 0:
        return ""

    selected_indices: List[int] = []
    label = ""

    if n_rows <= SMALL_TABLE_MAX_ROWS:
        # Small table — show all
        selected_indices = list(range(n_rows))
        label = f"Всі {n_rows} рядків:"
    elif n_rows <= MEDIUM_TABLE_MAX_ROWS:
        # Medium — first 5 + last 2
        selected_indices = list(range(5))
        if n_rows > 7:
            selected_indices += list(range(n_rows - 2, n_rows))
        else:
            selected_indices = list(range(n_rows))
        label = f"Рядки (вибірка з {n_rows}):"
    else:
        # Large — first 3 + last 2
        selected_indices = list(range(3)) + list(range(n_rows - 2, n_rows))
        label = f"Рядки (вибірка з {n_rows}):"

    # Deduplicate and sort
    selected_indices = sorted(set(selected_indices))

    # Build markdown table
    lines = [label]
    lines.append("(колонка «рядок» = номер рядка в Excel; напр., рядок 3 → клітинки A3, B3, C3 …)")

    # Header
    header_line = "| рядок | " + " | ".join(str(h) for h in headers) + " |"
    sep_line = "|---|" + "|".join("---" for _ in headers) + "|"
    lines.append(header_line)
    lines.append(sep_line)

    prev_idx = -1
    for idx in selected_indices:
        if idx > prev_idx + 1 and prev_idx >= 0:
            # Gap indicator
            lines.append("| … | " + " | ".join("…" for _ in headers) + " |")
        row = rows[idx] if idx < len(rows) else []
        # Pad row to match headers
        padded = list(row) + [""] * (len(headers) - len(row))
        # Truncate long values
        cells = [_truncate(str(v), 25) for v in padded[:len(headers)]]
        row_num = idx + 2  # +2: 1-based + header row
        lines.append(f"| {row_num} | " + " | ".join(cells) + " |")
        prev_idx = idx

    return "\n".join(lines)


def _truncate(s: str, max_len: int) -> str:
    """Truncate string with ellipsis if too long."""
    s = s.replace("\n", " ").replace("\r", "")
    if len(s) <= max_len:
        return s
    return s[:max_len - 1] + "…"
