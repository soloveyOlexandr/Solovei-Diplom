# app/services/react_tools.py
"""
Read-only "thinking" tools for the ReACT loop.

These are NOT Excel actions — they are server-side helpers that let the LLM
inspect the user's table_data without touching the spreadsheet. They produce
compact textual observations (capped to a few hundred chars) that go back
into the LLM's context for the next thought.

Design notes:
- All tools take `table_data: TableData` as the first arg (data is already
  in the request — no round-trip to Excel needed).
- Each tool returns a SHORT string. Long results are truncated with "…(N more)".
- Errors don't raise; they return a string starting with "ERROR:" so the LLM
  can react.
- Excel-row 1 in our model = headers, Excel-row N (N≥2) = rows[N-2].
"""

from __future__ import annotations
import re
from typing import Any, Dict, List, Optional, Tuple

from app.models.schemas import TableData


# ────────────────────────────────────────────────────────────────────────
# Address utilities
# ────────────────────────────────────────────────────────────────────────

def _col_letter_to_idx(letter: str) -> int:
    s = (letter or "").upper().strip()
    if not s or not s.isalpha():
        return -1
    n = 0
    for ch in s:
        n = n * 26 + (ord(ch) - ord('A') + 1)
    return n - 1


def _idx_to_col_letter(n: int) -> str:
    if n < 0:
        return ""
    s = ""
    n = n + 1
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(ord('A') + r) + s
    return s


def _parse_cell(addr: str) -> Optional[Tuple[int, int]]:
    """A1 → (col_idx, row_excel_1based). Returns None if invalid."""
    if not addr:
        return None
    m = re.match(r'^\s*([A-Za-z]+)(\d+)\s*$', addr)
    if not m:
        return None
    c = _col_letter_to_idx(m.group(1))
    r = int(m.group(2))
    if c < 0 or r < 1:
        return None
    return (c, r)


def _parse_range(addr: str) -> Optional[Tuple[int, int, int, int]]:
    """A1:C10 → (c1, r1, c2, r2) all 0-based for cols, 1-based for rows."""
    if not addr:
        return None
    s = addr.replace(' ', '')
    if ':' not in s:
        cell = _parse_cell(s)
        if not cell:
            return None
        return (cell[0], cell[1], cell[0], cell[1])
    a, b = s.split(':', 1)
    p1 = _parse_cell(a)
    p2 = _parse_cell(b)
    if not p1 or not p2:
        # column-only "A:A"
        m1 = re.match(r'^([A-Za-z]+)$', a)
        m2 = re.match(r'^([A-Za-z]+)$', b)
        if m1 and m2:
            c1 = _col_letter_to_idx(m1.group(1))
            c2 = _col_letter_to_idx(m2.group(1))
            return (c1, 1, c2, 999999)
        return None
    return (p1[0], p1[1], p2[0], p2[1])


def _value_at(table_data: TableData, col_idx: int, excel_row: int) -> Any:
    """Returns value at (col_idx, excel_row). excel_row=1 is headers."""
    headers = list(table_data.headers or [])
    rows = list(table_data.rows or [])
    if col_idx < 0:
        return None
    if excel_row == 1:
        return headers[col_idx] if col_idx < len(headers) else None
    data_idx = excel_row - 2
    if data_idx < 0 or data_idx >= len(rows):
        return None
    row = rows[data_idx]
    return row[col_idx] if col_idx < len(row) else None


def _format_value(v: Any, max_len: int = 40) -> str:
    """Compact display of a value."""
    if v is None or v == "":
        return "(empty)"
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        return str(v)
    s = str(v)
    if len(s) > max_len:
        s = s[:max_len - 1] + "…"
    return s


def _truncate(text: str, cap: int) -> str:
    if len(text) <= cap:
        return text
    return text[:cap - 3] + "…"


# ────────────────────────────────────────────────────────────────────────
# Operator evaluation (shared by count/find tools)
# ────────────────────────────────────────────────────────────────────────

VALID_OPERATORS = {
    "eq", "ne", "lt", "gt", "le", "ge",
    "contains", "startswith", "endswith",
    "mod0",     # divisible by value
    "empty", "not_empty",
}


def _to_number(v: Any) -> Optional[float]:
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(',', '.').replace(' ', ''))
    except (ValueError, TypeError):
        return None


def _matches(cell_value: Any, operator: str, target: Any) -> bool:
    """Returns True if cell_value matches operator+target."""
    op = operator.lower().strip()
    if op == "empty":
        return cell_value is None or cell_value == ""
    if op == "not_empty":
        return not (cell_value is None or cell_value == "")
    if op in ("eq", "ne", "lt", "gt", "le", "ge", "mod0"):
        cv = _to_number(cell_value)
        tv = _to_number(target)
        if cv is None or tv is None:
            # eq/ne also support text comparison
            if op == "eq":
                return str(cell_value) == str(target)
            if op == "ne":
                return str(cell_value) != str(target)
            return False
        if op == "eq":  return cv == tv
        if op == "ne":  return cv != tv
        if op == "lt":  return cv < tv
        if op == "gt":  return cv > tv
        if op == "le":  return cv <= tv
        if op == "ge":  return cv >= tv
        if op == "mod0":
            if tv == 0:
                return False
            return cv % tv == 0
    if op in ("contains", "startswith", "endswith"):
        cs = str(cell_value or "").lower()
        ts = str(target or "").lower()
        if op == "contains":   return ts in cs
        if op == "startswith": return cs.startswith(ts)
        if op == "endswith":   return cs.endswith(ts)
    return False


# ────────────────────────────────────────────────────────────────────────
# THINKING TOOLS — return short observation strings
# ────────────────────────────────────────────────────────────────────────

def read_cell(table_data: TableData, cell: str) -> str:
    """read_cell("D3") → 'D3 = "12312313123"'"""
    p = _parse_cell(cell)
    if not p:
        return f"ERROR: cannot parse cell {cell!r}"
    col_idx, excel_row = p
    if col_idx >= len(table_data.headers or []):
        return f"{cell} = (out of bounds — no such column)"
    v = _value_at(table_data, col_idx, excel_row)
    return f'{cell.upper()} = {_format_value(v, 100)}'


def read_range(table_data: TableData, range_str: str, max_cells: int = 30) -> str:
    """read_range("A1:C10") → compact tabular preview, capped."""
    parsed = _parse_range(range_str)
    if not parsed:
        return f"ERROR: cannot parse range {range_str!r}"
    c1, r1, c2, r2 = parsed
    if c1 > c2:
        c1, c2 = c2, c1
    if r1 > r2:
        r1, r2 = r2, r1

    headers = list(table_data.headers or [])
    rows_data = list(table_data.rows or [])
    n_cols_total = len(headers)
    last_excel_row = len(rows_data) + 1

    # Clamp to actual data
    c1 = max(0, min(c1, n_cols_total - 1))
    c2 = max(0, min(c2, n_cols_total - 1))
    r1 = max(1, r1)
    r2 = min(last_excel_row, r2) if r2 < 999999 else last_excel_row

    n_rows = r2 - r1 + 1
    n_cols = c2 - c1 + 1
    if n_rows <= 0 or n_cols <= 0:
        return f"{range_str}: (empty range)"

    out_lines = [f"{range_str.upper()} — {n_rows} rows × {n_cols} cols:"]
    cell_count = 0
    for excel_row in range(r1, r2 + 1):
        row_label = "hdr" if excel_row == 1 else f"r{excel_row}"
        cells = []
        for ci in range(c1, c2 + 1):
            if cell_count >= max_cells:
                break
            v = _value_at(table_data, ci, excel_row)
            cells.append(_format_value(v, 25))
            cell_count += 1
        out_lines.append(f"  {row_label}: " + " | ".join(cells))
        if cell_count >= max_cells:
            remaining = (n_rows - (excel_row - r1 + 1)) * n_cols
            if remaining > 0:
                out_lines.append(f"  …({remaining} more cells truncated)")
            break
    return "\n".join(out_lines)


def count_in_column(
    table_data: TableData,
    column: str,
    operator: str,
    value: Any = None,
) -> str:
    """count_in_column('A', 'eq', 0) → 'Column A: 5 values match eq=0 (out of 12 non-empty)'"""
    col_idx = _col_letter_to_idx(column)
    if col_idx < 0 or col_idx >= len(table_data.headers or []):
        return f"ERROR: column {column!r} out of bounds"
    if operator not in VALID_OPERATORS:
        return f"ERROR: unknown operator {operator!r}, must be one of {sorted(VALID_OPERATORS)}"

    rows = list(table_data.rows or [])
    n_total = 0
    n_match = 0
    for row in rows:
        v = row[col_idx] if col_idx < len(row) else None
        is_empty = v is None or v == ""
        if not is_empty:
            n_total += 1
        if _matches(v, operator, value):
            n_match += 1

    val_str = "" if value is None else f"={value}"
    return (
        f"Column {column.upper()}: {n_match} cells match {operator}{val_str} "
        f"(out of {n_total} non-empty / {len(rows)} total rows)"
    )


def find_matching_rows(
    table_data: TableData,
    column: str,
    operator: str,
    value: Any = None,
    max_results: int = 15,
) -> str:
    """Returns Excel row numbers + values for rows where col matches."""
    col_idx = _col_letter_to_idx(column)
    if col_idx < 0 or col_idx >= len(table_data.headers or []):
        return f"ERROR: column {column!r} out of bounds"
    if operator not in VALID_OPERATORS:
        return f"ERROR: unknown operator {operator!r}"

    rows = list(table_data.rows or [])
    matches: List[Tuple[int, Any]] = []
    for i, row in enumerate(rows):
        v = row[col_idx] if col_idx < len(row) else None
        if _matches(v, operator, value):
            excel_row = i + 2  # row 1 = headers
            matches.append((excel_row, v))

    if not matches:
        val_str = "" if value is None else f"={value}"
        return f"No rows in column {column.upper()} match {operator}{val_str}."

    head = matches[:max_results]
    pairs = ", ".join(f"row {r}={_format_value(v, 20)}" for r, v in head)
    suffix = ""
    if len(matches) > max_results:
        suffix = f"; …({len(matches) - max_results} more)"
    return (
        f"Column {column.upper()} {operator}{'' if value is None else f'={value}'}: "
        f"{len(matches)} matching rows. Excel rows: {pairs}{suffix}"
    )


def find_unique_values(
    table_data: TableData,
    column: str,
    max_unique: int = 20,
) -> str:
    """Returns up to N unique values + their counts."""
    col_idx = _col_letter_to_idx(column)
    if col_idx < 0 or col_idx >= len(table_data.headers or []):
        return f"ERROR: column {column!r} out of bounds"

    rows = list(table_data.rows or [])
    counts: Dict[str, int] = {}
    for row in rows:
        v = row[col_idx] if col_idx < len(row) else None
        if v is None or v == "":
            continue
        key = str(v)
        counts[key] = counts.get(key, 0) + 1

    if not counts:
        return f"Column {column.upper()}: no non-empty values"

    sorted_pairs = sorted(counts.items(), key=lambda kv: -kv[1])
    head = sorted_pairs[:max_unique]
    pairs = ", ".join(f"{_format_value(k, 25)}×{c}" for k, c in head)
    suffix = ""
    if len(sorted_pairs) > max_unique:
        suffix = f"; …({len(sorted_pairs) - max_unique} more unique)"
    header_name = (table_data.headers or [None])[col_idx]
    return (
        f"Column {column.upper()} «{header_name}»: "
        f"{len(sorted_pairs)} unique values out of {sum(counts.values())} non-empty. "
        f"Top: {pairs}{suffix}"
    )


def scan_table_summary(table_data: TableData) -> str:
    """One-paragraph overview: dims, headers, types, empties, key counts."""
    headers = list(table_data.headers or [])
    rows = list(table_data.rows or [])
    n_rows = len(rows)
    n_cols = len(headers)
    if n_cols == 0:
        return "Table: empty"

    last_col = _idx_to_col_letter(n_cols - 1)

    # Per-column quick stats
    col_stats = []
    for ci, h in enumerate(headers):
        n_num = n_text = n_empty = 0
        for row in rows:
            v = row[ci] if ci < len(row) else None
            if v is None or v == "":
                n_empty += 1
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                n_num += 1
            else:
                n_text += 1
        if n_num >= n_text and n_num > 0:
            t = "num"
        elif n_text > 0:
            t = "text"
        else:
            t = "empty"
        empty_marker = f", {n_empty} empty" if n_empty else ""
        col_stats.append(f"{_idx_to_col_letter(ci)}«{h}»({t}{empty_marker})")

    return (
        f"Table {n_rows} rows × {n_cols} cols (A1:{last_col}{n_rows + 1}). "
        f"Columns: " + "; ".join(col_stats)
    )


def compute_sequence(name: str, count: int, start: Any = None) -> str:
    """
    Generate a numeric/text sequence the LLM can then write to cells.

    Supported names:
      Сlassics:
        - "fibonacci"        → 1,1,2,3,5,8,...
        - "fibonacci_from_0" → 0,1,1,2,3,5,8,...
        - "natural"          → 1,2,3,...
        - "natural_from"     → start, start+1, ... (use start=N)
      Arithmetic / geometric:
        - "arithmetic"       → start, start+step, ... (use start=[s, step])
        - "geometric"        → start, start*ratio, ... (use start=[s, ratio])
      Number theory:
        - "primes"           → 2,3,5,7,11,13,...
        - "squares"          → 1,4,9,16,25,...
        - "cubes"            → 1,8,27,64,125,...
        - "factorials"       → 1,2,6,24,120,...
        - "multiples"        → start*1, start*2, ... (use start=N, default 2)
        - "powers_of_2"      → 1,2,4,8,16,32,...
        - "powers_of"        → start^0, start^1, ... (use start=N)
        - "triangular"       → 1,3,6,10,15,21,...
      Letters:
        - "alphabet"         → A,B,C,...
        - "alphabet_lower"   → a,b,c,...
        - "ukrainian_alphabet"      → А,Б,В,...
        - "ukrainian_alphabet_lower" → а,б,в,...
    """
    name_l = (name or "").lower().strip()
    n = max(0, min(int(count or 0), 1000))
    if n == 0:
        return f"sequence({name}, 0) = []"

    seq: List[Any] = []
    if name_l == "fibonacci":
        a, b = 1, 1
        for _ in range(n):
            seq.append(a)
            a, b = b, a + b
    elif name_l in ("fibonacci_from_0", "fibonacci0"):
        a, b = 0, 1
        for _ in range(n):
            seq.append(a)
            a, b = b, a + b
    elif name_l == "arithmetic":
        if isinstance(start, (list, tuple)) and len(start) >= 2:
            s, step = float(start[0]), float(start[1])
        elif isinstance(start, (int, float)):
            s, step = float(start), 1.0
        else:
            s, step = 1.0, 1.0
        for i in range(n):
            v = s + i * step
            seq.append(int(v) if v == int(v) else v)
    elif name_l == "geometric":
        if isinstance(start, (list, tuple)) and len(start) >= 2:
            s, ratio = float(start[0]), float(start[1])
        else:
            s, ratio = 1.0, 2.0
        v = s
        for _ in range(n):
            seq.append(int(v) if v == int(v) else round(v, 6))
            v *= ratio
    elif name_l in ("alphabet", "abc"):
        for i in range(min(n, 26)):
            seq.append(chr(ord('A') + i))
    elif name_l in ("alphabet_lower", "abc_lower"):
        for i in range(min(n, 26)):
            seq.append(chr(ord('a') + i))
    elif name_l == "ukrainian_alphabet":
        ua = "АБВГҐДЕЄЖЗИІЇЙКЛМНОПРСТУФХЦЧШЩЬЮЯ"
        for i in range(min(n, len(ua))):
            seq.append(ua[i])
    elif name_l == "ukrainian_alphabet_lower":
        ua = "абвгґдеєжзиіїйклмнопрстуфхцчшщьюя"
        for i in range(min(n, len(ua))):
            seq.append(ua[i])
    elif name_l == "natural":
        for i in range(1, n + 1):
            seq.append(i)
    elif name_l == "natural_from":
        s = int(start) if isinstance(start, (int, float)) else 1
        for i in range(n):
            seq.append(s + i)
    elif name_l == "primes":
        # Sieve up to a generous bound and take first n
        seq = _first_n_primes(n)
    elif name_l == "squares":
        for i in range(1, n + 1):
            seq.append(i * i)
    elif name_l == "cubes":
        for i in range(1, n + 1):
            seq.append(i * i * i)
    elif name_l == "factorials":
        f = 1
        for i in range(1, n + 1):
            f *= i
            seq.append(f)
    elif name_l == "multiples":
        m = int(start) if isinstance(start, (int, float)) else 2
        for i in range(1, n + 1):
            seq.append(m * i)
    elif name_l == "powers_of_2":
        for i in range(n):
            seq.append(2 ** i)
    elif name_l == "powers_of":
        base = int(start) if isinstance(start, (int, float)) else 10
        for i in range(n):
            seq.append(base ** i)
    elif name_l == "triangular":
        # 1, 3, 6, 10, 15, ... (sums of 1..k)
        s = 0
        for i in range(1, n + 1):
            s += i
            seq.append(s)
    else:
        return f"ERROR: unknown sequence {name!r}"

    preview_n = min(15, len(seq))
    preview = ",".join(str(v) for v in seq[:preview_n])
    suffix = f",…({len(seq) - preview_n} more)" if len(seq) > preview_n else ""
    return f"sequence({name},{n}) = [{preview}{suffix}] (full list returned to plan)"


def _first_n_primes(n: int) -> List[int]:
    """Sieve-of-Eratosthenes-based generator of first N primes."""
    if n <= 0:
        return []
    if n < 6:
        upper = 15
    else:
        # Rosser's theorem upper bound for n-th prime
        import math
        upper = int(n * (math.log(n) + math.log(math.log(n))) + 10)
    sieve = [True] * (upper + 1)
    sieve[0] = sieve[1] = False
    for i in range(2, int(upper ** 0.5) + 1):
        if sieve[i]:
            for j in range(i * i, upper + 1, i):
                sieve[j] = False
    primes = [i for i, ok in enumerate(sieve) if ok]
    return primes[:n]


# ────────────────────────────────────────────────────────────────────────
# Registry
# ────────────────────────────────────────────────────────────────────────

# tool_name → (callable, schema_for_LLM_prompt)
THINKING_TOOLS: Dict[str, Dict[str, Any]] = {
    "read_cell": {
        "func": read_cell,
        "params": ["cell"],
        "description": "Read value at one cell. read_cell(cell='D3').",
    },
    "read_range": {
        "func": read_range,
        "params": ["range"],
        "description": "Read values in a range (capped at 30 cells). read_range(range='A1:C10').",
    },
    "count_in_column": {
        "func": count_in_column,
        "params": ["column", "operator", "value"],
        "description": (
            "Count cells in a column matching a condition. "
            "count_in_column(column='A', operator='eq', value=0). "
            "operators: eq, ne, lt, gt, le, ge, contains, startswith, endswith, mod0, empty, not_empty."
        ),
    },
    "find_matching_rows": {
        "func": find_matching_rows,
        "params": ["column", "operator", "value"],
        "description": (
            "Return Excel row numbers where a column matches. Same operators as count_in_column. "
            "find_matching_rows(column='A', operator='mod0', value=3)."
        ),
    },
    "find_unique_values": {
        "func": find_unique_values,
        "params": ["column"],
        "description": "Return unique values + counts in a column. find_unique_values(column='C').",
    },
    "scan_table_summary": {
        "func": scan_table_summary,
        "params": [],
        "description": "Quick overview of the whole table — dims, headers, types. scan_table_summary().",
    },
    "compute_sequence": {
        "func": compute_sequence,
        "params": ["name", "count", "start"],
        "description": (
            "Generate a sequence of values for later writing. "
            "compute_sequence(name='fibonacci', count=10). "
            "Names: fibonacci, fibonacci_from_0, natural, natural_from(start=N), "
            "arithmetic(start=[s,step]), geometric(start=[s,ratio]), "
            "primes, squares, cubes, factorials, multiples(start=N), "
            "powers_of_2, powers_of(start=base), triangular, "
            "alphabet, alphabet_lower, ukrainian_alphabet, ukrainian_alphabet_lower."
        ),
    },
}


def call_thinking_tool(
    name: str,
    table_data: Optional[TableData],
    params: Dict[str, Any],
) -> str:
    """Dispatch to a thinking tool. Returns observation string."""
    tool = THINKING_TOOLS.get(name)
    if not tool:
        return f"ERROR: unknown thinking tool {name!r}"
    func = tool["func"]
    if name == "compute_sequence":
        # No table_data needed
        return func(
            params.get("name"),
            params.get("count", 0),
            params.get("start"),
        )
    if table_data is None:
        return "ERROR: no table_data available — cannot inspect spreadsheet"
    try:
        if name == "scan_table_summary":
            return func(table_data)
        if name == "read_cell":
            return func(table_data, params.get("cell", ""))
        if name == "read_range":
            return func(table_data, params.get("range", ""))
        if name == "count_in_column":
            return func(
                table_data,
                params.get("column", ""),
                params.get("operator", ""),
                params.get("value"),
            )
        if name == "find_matching_rows":
            return func(
                table_data,
                params.get("column", ""),
                params.get("operator", ""),
                params.get("value"),
            )
        if name == "find_unique_values":
            return func(table_data, params.get("column", ""))
    except Exception as e:
        return f"ERROR: tool {name} crashed: {e}"
    return f"ERROR: tool {name} not dispatched"


def cap_observation(text: str, cap: int) -> str:
    """Hard truncate observation to cap chars."""
    if not text:
        return ""
    return _truncate(text, cap)
