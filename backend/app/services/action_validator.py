# app/services/action_validator.py
"""
Dry-run валідатор для Excel-дій.

Перед тим як фронтенд виконає дію, ми перевіряємо params проти актуального
table_data: чи діапазон не виходить поза межі таблиці, чи write_table не
перезапише існуючі дані, чи формула посилається на реальні клітинки.

Повертається список попереджень (list[str]) — порожній = все ок. Фронтенд
показує їх у картці preview. Мета — зупинити «галюцинаторні» дії типу
format_range(J:J) на таблиці A:D ще ДО того, як вони долетять до Excel.
"""
from __future__ import annotations

import re
from typing import List, Optional, Tuple

from app.models.schemas import ExcelActionSchema, TableData, SelectionData

# ── Regex для A1-посилань ────────────────────────────────────
# A1, $A$1, B10, AB100
_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")
# A:A (whole column)
_COL_RE = re.compile(r"^\$?([A-Za-z]{1,3})(?::\$?([A-Za-z]{1,3}))?$")
# 1:1 (whole row)
_ROW_RE = re.compile(r"^([1-9][0-9]*)(?::([1-9][0-9]*))?$")
# A1:B10 (rectangular range)
_RANGE_RE = re.compile(
    r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*):\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$"
)
# Extract any cell/range references from a formula
_FORMULA_REF_RE = re.compile(
    r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)"
    r"(?::\$?([A-Za-z]{1,3})\$?([1-9][0-9]*))?"
)


def _col_to_num(letters: str) -> int:
    """'A' → 1, 'Z' → 26, 'AA' → 27, 'AB' → 28."""
    n = 0
    for c in letters.upper():
        n = n * 26 + (ord(c) - ord("A") + 1)
    return n


def _num_to_col(n: int) -> str:
    """1 → 'A', 27 → 'AA'."""
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(ord("A") + r) + s
    return s


def _strip_sheet_prefix(ref: str) -> str:
    """'Sheet1!A1' → 'A1', "'My Sheet'!A1:B2" → 'A1:B2'."""
    if "!" in ref:
        return ref.split("!", 1)[1]
    return ref


def _parse_range(ref: str) -> Optional[Tuple[int, Optional[int], int, Optional[int]]]:
    """
    Parse A1-style reference into (start_col, start_row, end_col, end_row).
    row may be None for full-column refs, col may be None for full-row refs.

    Supports:
      A1       → (1, 1, 1, 1)
      A1:B10   → (1, 1, 2, 10)
      A:A      → (1, None, 1, None)     whole column
      A:C      → (1, None, 3, None)
      1:1      → (None, 1, None, 1)     whole row
      3:5      → (None, 3, None, 5)
      Sheet1!A1:B2 → strips sheet prefix
    """
    if not ref:
        return None
    r = _strip_sheet_prefix(ref.strip())

    # Rectangular: A1:B10
    m = _RANGE_RE.match(r)
    if m:
        c1, r1, c2, r2 = m.groups()
        return (_col_to_num(c1), int(r1), _col_to_num(c2), int(r2))

    # Single cell: A1
    m = _CELL_RE.match(r)
    if m:
        c, rn = m.groups()
        col = _col_to_num(c)
        row = int(rn)
        return (col, row, col, row)

    # Whole column(s): A:A, A:C
    m = _COL_RE.match(r)
    if m:
        c1, c2 = m.groups()
        col1 = _col_to_num(c1)
        col2 = _col_to_num(c2) if c2 else col1
        return (col1, None, col2, None)

    # Whole row(s): 1:1, 3:5
    m = _ROW_RE.match(r)
    if m:
        r1, r2 = m.groups()
        row1 = int(r1)
        row2 = int(r2) if r2 else row1
        return (None, row1, None, row2)

    return None


def _table_bounds(table_data: Optional[TableData]) -> Optional[Tuple[int, int]]:
    """Повертає (max_col, max_row) — реальні межі даних таблиці. None якщо таблиця порожня."""
    if not table_data:
        return None
    cols = len(table_data.headers or [])
    rows_data = len(table_data.rows or [])
    if cols == 0 and rows_data == 0:
        return None
    # +1 бо перший рядок це headers
    return (max(cols, 1), rows_data + 1)


def _range_covers_entire_column(parsed: Tuple) -> bool:
    """Чи діапазон = повний стовпець/и (типу J:J, A:C)?"""
    _c1, r1, _c2, r2 = parsed
    return r1 is None and r2 is None


def _range_covers_entire_row(parsed: Tuple) -> bool:
    """Чи діапазон = повний рядок/и (типу 3:3)?"""
    c1, _r1, c2, _r2 = parsed
    return c1 is None and c2 is None


def _is_outside_bounds(
    parsed: Tuple, bounds: Tuple[int, int]
) -> Optional[str]:
    """
    Перевіряє, чи `parsed` вказує на область ПОВНІСТЮ поза даними.
    Повертає текст попередження або None.
    """
    c1, r1, c2, r2 = parsed
    max_col, max_row = bounds

    # Full column reference (J:J) — перевіряємо лише колонку
    if _range_covers_entire_column(parsed):
        if c1 is not None and c1 > max_col:
            return (
                f"Стовпець {_num_to_col(c1)} знаходиться поза межами таблиці "
                f"(дані лише до {_num_to_col(max_col)})."
            )
        return None

    # Full row reference (3:3)
    if _range_covers_entire_row(parsed):
        if r1 is not None and r1 > max_row:
            return (
                f"Рядок {r1} знаходиться поза межами таблиці "
                f"(дані лише до рядка {max_row})."
            )
        return None

    # Rectangular range
    if c1 is not None and c2 is not None and r1 is not None and r2 is not None:
        # Діапазон ПОВНІСТЮ лівіше/правіше/вище/нижче за дані → warning
        if c1 > max_col:
            return (
                f"Діапазон виходить за правий край таблиці: стовпці "
                f"{_num_to_col(c1)}–{_num_to_col(c2)} поза даними "
                f"(останній стовпець з даними — {_num_to_col(max_col)})."
            )
        if r1 > max_row:
            return (
                f"Діапазон виходить за нижній край таблиці: рядки "
                f"{r1}–{r2} поза даними (останній рядок з даними — {max_row})."
            )
        # Діапазон сильно більший за дані
        if c2 > max_col * 2 and c2 - max_col > 5:
            return (
                f"Діапазон {_num_to_col(c1)}:{_num_to_col(c2)} значно ширший за дані "
                f"(таблиця має лише {max_col} стовпців)."
            )
        if r2 > max_row * 3 and r2 - max_row > 10:
            return (
                f"Діапазон до рядка {r2} значно нижчий за дані "
                f"(таблиця має лише {max_row} рядків)."
            )

    return None


def _normalize_formula(formula: str) -> Tuple[str, Optional[str]]:
    """Авто-виправлення типових LLM-артефактів у згенерованих формулах.
    Повертає (fixed, note), де note — користувацький коментар, що саме виправлено,
    або None, якщо формула вже ок.

    Типові помилки, які ми знімаємо:
      1. Завершальні/початкові пробіли:         "  =SUM(A1)  "  → "=SUM(A1)"
      2. Обгортка в бек-лапки чи лапки:         "`=SUM(A1)`"    → "=SUM(A1)"
      3. Лідируючий апостроф (Excel text-force): "'=SUM(A1)"    → "=SUM(A1)"
      4. Відсутній знак «=»:                     "SUM(A1)"       → "=SUM(A1)"
    Без виправлення Excel запише ці формули як текст, що виглядає як «формула не працює».
    """
    if not formula:
        return formula, None
    original = formula
    f = formula.strip()
    notes: List[str] = []

    # 1) Обгортка в ` ` / ' ' / " "
    while len(f) >= 2 and f[0] == f[-1] and f[0] in ("`", '"', "'"):
        # Не знімаємо одинарну лапку, якщо це лідируючий text-force apostrophe
        # (він обробляється кроком 2). Знімаємо лише ПАРНІ обгортки.
        if f[0] == "'" and not f.endswith("'"):
            break
        inner = f[1:-1].strip()
        if not inner:
            break
        f = inner
        if "обгортк" not in " ".join(notes):
            notes.append("прибрано обгортку з лапок")

    # 2) Лідируючий апостроф (Excel'івський text-force)
    if f.startswith("'="):
        f = f[1:]
        notes.append("прибрано апостроф перед «=»")

    # 3) Відсутній «=»
    if f and not f.startswith("="):
        f = "=" + f
        notes.append("автододано «=»")

    if f == original:
        return original, None
    note = "; ".join(notes) if notes else "нормалізовано"
    return f, note


def _cell_is_inside_data(cell_ref: str, bounds: Optional[Tuple[int, int]]) -> bool:
    """True, якщо клітинка лежить у межах даних таблиці."""
    if bounds is None:
        return False
    parsed = _parse_range(cell_ref)
    if parsed is None:
        return False
    c1, r1, _c2, _r2 = parsed
    if c1 is None or r1 is None:
        return False
    max_col, max_row = bounds
    return c1 <= max_col and r1 <= max_row


# ── Головна функція ──────────────────────────────────────────

def validate_action(
    action: ExcelActionSchema,
    table_data: Optional[TableData] = None,
    selection: Optional[SelectionData] = None,
) -> List[str]:
    """
    Dry-run перевірка параметрів дії проти табличного контексту.

    Повертає list попереджень (порожній = все ок). Фронтенд показує їх у preview-картці
    перед виконанням. Ми НЕ блокуємо дію — лише сигналізуємо ризики.
    """
    warnings: List[str] = []
    params = action.params or {}
    bounds = _table_bounds(table_data)

    try:
        if action.action == "format_range":
            rng = str(params.get("range", "") or "")
            parsed = _parse_range(rng)
            if parsed is None and rng and rng != "SELECTION":
                warnings.append(f"Не вдалося розпарсити діапазон «{rng}».")
            elif parsed and bounds:
                w = _is_outside_bounds(parsed, bounds)
                if w:
                    warnings.append(w)

        elif action.action == "fill_range":
            rng = str(params.get("range", "") or "")
            parsed = _parse_range(rng)
            if parsed is None and rng and rng != "SELECTION":
                warnings.append(f"Не вдалося розпарсити діапазон «{rng}».")
            elif parsed and bounds:
                w = _is_outside_bounds(parsed, bounds)
                if w:
                    warnings.append(w)

        elif action.action == "clear_range":
            rng = str(params.get("range", "") or "")
            parsed = _parse_range(rng)
            if parsed is None and rng and rng != "SELECTION":
                warnings.append(f"Не вдалося розпарсити діапазон «{rng}».")
            elif parsed and bounds:
                w = _is_outside_bounds(parsed, bounds)
                if w:
                    warnings.append(w)

        elif action.action == "write_cell":
            cell = str(params.get("cell", "") or "")
            parsed = _parse_range(cell)
            if parsed is None and cell:
                warnings.append(f"Не вдалося розпарсити клітинку «{cell}».")
            elif bounds and _cell_is_inside_data(cell, bounds):
                warnings.append(
                    f"Клітинка {cell} знаходиться всередині існуючих даних — "
                    f"попереднє значення буде перезаписано."
                )

        elif action.action == "write_table":
            start = str(params.get("start_cell", "") or "")
            data = params.get("data") or []
            parsed = _parse_range(start)
            if parsed is None and start:
                warnings.append(f"Не вдалося розпарсити start_cell «{start}».")

            # Порахувати розмір нової таблиці
            try:
                new_rows = len(data)
                new_cols = max((len(r) for r in data), default=0)
            except TypeError:
                new_rows = new_cols = 0

            # Якщо start_cell всередині існуючих даних АБО новий блок їх накриває
            if parsed and bounds:
                c1, r1, _, _ = parsed
                if c1 is not None and r1 is not None:
                    max_col, max_row = bounds
                    end_col = c1 + max(new_cols - 1, 0)
                    end_row = r1 + max(new_rows - 1, 0)
                    overlaps = (
                        c1 <= max_col and r1 <= max_row
                        and end_col >= 1 and end_row >= 1
                    )
                    if overlaps:
                        warnings.append(
                            f"Таблицю {new_rows}×{new_cols} буде записано у {start} — "
                            f"частина або всі існуючі дані (до "
                            f"{_num_to_col(max_col)}{max_row}) будуть ПЕРЕЗАПИСАНІ."
                        )
                    else:
                        # Запис у порожню зону далеко від існуючих даних — сильний
                        # сигнал галюцинації (модель «вигадала» нові рядки і поклала їх
                        # на випадкове місце). Попередження допомагає юзеру помітити.
                        col_gap = c1 - max_col
                        row_gap = r1 - max_row
                        if col_gap > 2 or row_gap > 3:
                            warnings.append(
                                f"Нова таблиця {new_rows}×{new_cols} записується у {start} — "
                                f"далеко від існуючих даних (A1:{_num_to_col(max_col)}{max_row}). "
                                f"Перевірте, що це дійсно потрібно — модель іноді генерує "
                                f"нові таблиці замість аналізу існуючих."
                            )

            # Sanity: порожня data або 0 колонок
            if new_rows == 0 or new_cols == 0:
                warnings.append("Таблиця для запису порожня (нема жодного рядка/стовпця).")

        elif action.action == "apply_formula":
            cell = str(params.get("cell", "") or "")
            formula = str(params.get("formula", "") or "")

            # Auto-fix типових LLM-артефактів у формулі (відсутній «=», обгортка
            # в лапки, text-force apostrophe). Мутуємо params on-place, щоб
            # downstream executor отримав уже чисту формулу.
            if formula:
                fixed, note = _normalize_formula(formula)
                if fixed != formula:
                    action.params["formula"] = fixed
                    formula = fixed
                    warnings.append(f"Формулу автоматично виправлено ({note}).")

            # Target cell
            parsed = _parse_range(cell)
            if parsed is None and cell:
                warnings.append(f"Не вдалося розпарсити цільову клітинку «{cell}».")
            elif bounds and _cell_is_inside_data(cell, bounds):
                warnings.append(
                    f"Формулу буде записано у {cell} — там зараз є значення, яке буде перезаписано."
                )

            # Перевірити посилання у формулі (дуже базово): чи всі згадані клітинки в межах даних?
            if formula and bounds:
                refs_outside: List[str] = []
                body = formula[1:] if formula.startswith("=") else formula
                for m in _FORMULA_REF_RE.finditer(body):
                    c1, r1, c2, r2 = m.groups()
                    col_a = _col_to_num(c1)
                    row_a = int(r1)
                    col_b = _col_to_num(c2) if c2 else col_a
                    row_b = int(r2) if r2 else row_a
                    max_col, max_row = bounds
                    if col_a > max_col or col_b > max_col or row_a > max_row + 1 or row_b > max_row * 2:
                        ref_text = f"{_num_to_col(col_a)}{row_a}"
                        if c2 or r2:
                            ref_text += f":{_num_to_col(col_b)}{row_b}"
                        refs_outside.append(ref_text)
                if refs_outside:
                    # Unique, max 3
                    seen = list(dict.fromkeys(refs_outside))[:3]
                    warnings.append(
                        f"Формула посилається на клітинки поза даними таблиці: "
                        f"{', '.join(seen)}."
                    )

        elif action.action == "sort_range":
            rng = str(params.get("range", "") or "")
            parsed = _parse_range(rng)
            if parsed is None and rng and rng != "SELECTION":
                warnings.append(f"Не вдалося розпарсити діапазон сортування «{rng}».")

        elif action.action == "filter_data":
            rng = str(params.get("range", "") or "")
            parsed = _parse_range(rng)
            if parsed is None and rng:
                warnings.append(f"Не вдалося розпарсити діапазон «{rng}».")
            elif parsed and bounds:
                w = _is_outside_bounds(parsed, bounds)
                if w:
                    warnings.append(w)

        elif action.action == "insert_column":
            col = str(params.get("column", "") or "")
            if col and not re.match(r"^[A-Za-z]{1,3}$", col):
                warnings.append(f"«{col}» не виглядає як стовпець (має бути A, B, AA тощо).")

        elif action.action == "delete_column":
            col = str(params.get("column", "") or "")
            if col and not re.match(r"^[A-Za-z]{1,3}$", col):
                warnings.append(f"«{col}» не виглядає як стовпець.")
            if bounds:
                col_num = _col_to_num(col) if re.match(r"^[A-Za-z]+$", col or "") else None
                if col_num and col_num > bounds[0]:
                    warnings.append(
                        f"Стовпець {col} знаходиться поза межами таблиці "
                        f"(є лише до {_num_to_col(bounds[0])})."
                    )

        elif action.action == "create_chart":
            rng = str(params.get("data_range", "") or "")
            # "AUTO" — sentinel: AI/heuristic resolve в ai_service ще не відбувся
            # (наприклад, AUTO_CHART_ENABLED=False, або validator викликається
            # на сирих params). Не warning'уємо — це валідний проміжний стан.
            if rng.upper() == "AUTO":
                pass
            else:
                parsed = _parse_range(rng)
                if parsed is None and rng:
                    warnings.append(f"Не вдалося розпарсити data_range «{rng}».")
                elif parsed and bounds:
                    w = _is_outside_bounds(parsed, bounds)
                    if w:
                        warnings.append(w)
            # chart_type="auto" — sentinel перед AI/heuristic resolve. Не помилка.

        elif action.action == "merge_cells":
            rng = str(params.get("range", "") or "")
            parsed = _parse_range(rng)
            if parsed is None and rng and rng != "SELECTION":
                warnings.append(f"Не вдалося розпарсити діапазон для обʼєднання «{rng}».")
            elif parsed:
                c1, r1, c2, r2 = parsed
                # Одна клітинка — merge безглуздий
                if (c1 is not None and c2 is not None and r1 is not None and r2 is not None
                        and c1 == c2 and r1 == r2):
                    warnings.append(
                        f"Діапазон {rng} — одна клітинка; обʼєднувати нема що."
                    )
                if bounds:
                    w = _is_outside_bounds(parsed, bounds)
                    if w:
                        warnings.append(w)
                    # Обʼєднання зі значеннями → Excel залишить тільки верхнє-ліве
                    if (c1 is not None and r1 is not None and c2 is not None and r2 is not None
                            and bounds and (c2 - c1 > 0 or r2 - r1 > 0)):
                        max_col, max_row = bounds
                        inside = (c1 <= max_col and r1 <= max_row)
                        if inside:
                            warnings.append(
                                "Після обʼєднання Excel залишить лише значення з верхньої-лівої "
                                "клітинки — інші значення в діапазоні будуть втрачені (Undo їх поверне)."
                            )

        elif action.action == "unmerge_cells":
            rng = str(params.get("range", "") or "")
            parsed = _parse_range(rng)
            if parsed is None and rng and rng != "SELECTION":
                warnings.append(f"Не вдалося розпарсити діапазон для розʼєднання «{rng}».")

        elif action.action == "copy_range":
            src = str(params.get("source", "") or "")
            dst = str(params.get("destination", "") or "")
            src_parsed = _parse_range(src)
            dst_parsed = _parse_range(dst)
            if src_parsed is None and src:
                warnings.append(f"Не вдалося розпарсити source «{src}».")
            if dst_parsed is None and dst:
                warnings.append(f"Не вдалося розпарсити destination «{dst}».")
            if src_parsed and bounds:
                w = _is_outside_bounds(src_parsed, bounds)
                if w:
                    warnings.append(f"Source: {w}")
            # Destination перетинається з source → може бути несподівано
            if src_parsed and dst_parsed:
                sc1, sr1, sc2, sr2 = src_parsed
                dc1, dr1, _, _ = dst_parsed
                if (sc1 is not None and sr1 is not None and sc2 is not None and sr2 is not None
                        and dc1 is not None and dr1 is not None):
                    width = sc2 - sc1
                    height = sr2 - sr1
                    dc2 = dc1 + width
                    dr2 = dr1 + height
                    overlap = not (dc2 < sc1 or dc1 > sc2 or dr2 < sr1 or dr1 > sr2)
                    if overlap:
                        warnings.append(
                            f"Destination {dst} перетинається з source {src} — "
                            f"частина значень буде перезаписана під час копіювання."
                        )
                    # Destination всередині даних → перезапис
                    if bounds:
                        max_col, max_row = bounds
                        if dc1 <= max_col and dr1 <= max_row:
                            warnings.append(
                                f"Копіюємо у {dst}, де вже є дані — попередні значення будуть перезаписані."
                            )

        elif action.action == "fill_formula":
            start = str(params.get("start_cell", "") or "")
            formula = str(params.get("formula", "") or "")
            count = params.get("count", 0)
            direction = str(params.get("direction", "down") or "down").lower()

            # Auto-fix типових LLM-артефактів (див. apply_formula вище).
            if formula:
                fixed, note = _normalize_formula(formula)
                if fixed != formula:
                    action.params["formula"] = fixed
                    formula = fixed
                    warnings.append(f"Формулу автоматично виправлено ({note}).")

            parsed = _parse_range(start)
            if parsed is None and start:
                warnings.append(f"Не вдалося розпарсити start_cell «{start}».")

            # count > 0
            try:
                count_int = int(count)
            except (TypeError, ValueError):
                count_int = 0
            if count_int <= 0:
                warnings.append("count має бути додатнім числом (скільки клітинок заповнити).")
            elif count_int > 10000:
                warnings.append(
                    f"count={count_int} — дуже великий діапазон, може зависнути Excel."
                )

            # direction валідний
            if direction not in ("down", "right", "up", "left"):
                warnings.append(
                    f"direction «{direction}» невідомий — має бути one of: down, right, up, left."
                )

            # Перезапис існуючих даних
            if parsed and bounds and count_int > 0:
                c1, r1, _, _ = parsed
                if c1 is not None and r1 is not None:
                    max_col, max_row = bounds
                    if direction == "down":
                        end_c, end_r = c1, r1 + count_int - 1
                    elif direction == "up":
                        end_c, end_r = c1, max(1, r1 - count_int + 1)
                    elif direction == "right":
                        end_c, end_r = c1 + count_int - 1, r1
                    else:  # left
                        end_c, end_r = max(1, c1 - count_int + 1), r1
                    # Чи частина зони вже має дані?
                    lo_c, hi_c = min(c1, end_c), max(c1, end_c)
                    lo_r, hi_r = min(r1, end_r), max(r1, end_r)
                    if lo_c <= max_col and lo_r <= max_row:
                        warnings.append(
                            f"Заповнення {start}→{_num_to_col(end_c)}{end_r} накриє існуючі дані — "
                            f"вони будуть перезаписані (Undo поверне)."
                        )

        elif action.action == "swap_cells":
            ca = str(params.get("cell_a", "") or "")
            cb = str(params.get("cell_b", "") or "")
            pa = _parse_range(ca)
            pb = _parse_range(cb)
            if pa is None and ca:
                warnings.append(f"Не вдалося розпарсити cell_a «{ca}».")
            if pb is None and cb:
                warnings.append(f"Не вдалося розпарсити cell_b «{cb}».")
            if ca and cb and ca.strip().upper() == cb.strip().upper():
                warnings.append("cell_a та cell_b — одна й та сама комірка; міняти нема що.")
            # Має бути одна клітинка
            for label, parsed, addr in [("cell_a", pa, ca), ("cell_b", pb, cb)]:
                if parsed:
                    c1, r1, c2, r2 = parsed
                    if c1 is None or r1 is None or c1 != c2 or r1 != r2:
                        warnings.append(
                            f"{label} «{addr}» виглядає як діапазон, а не одна клітинка — "
                            f"для swap_cells потрібна саме одна клітинка."
                        )

        elif action.action == "swap_ranges":
            ra = str(params.get("range_a", "") or "")
            rb = str(params.get("range_b", "") or "")
            pa = _parse_range(ra)
            pb = _parse_range(rb)
            if pa is None and ra:
                warnings.append(f"Не вдалося розпарсити range_a «{ra}».")
            if pb is None and rb:
                warnings.append(f"Не вдалося розпарсити range_b «{rb}».")
            # Якщо обидва — прямокутники з відомими розмірами, порівнюємо shape
            if pa and pb:
                def shape(p):
                    c1, r1, c2, r2 = p
                    if None in (c1, c2, r1, r2):
                        return None
                    return (abs(c2 - c1) + 1, abs(r2 - r1) + 1)
                sa, sb = shape(pa), shape(pb)
                if sa and sb and sa != sb:
                    warnings.append(
                        f"range_a {sa[0]}×{sa[1]} і range_b {sb[0]}×{sb[1]} різного розміру — "
                        f"swap можливий тільки однакових форм."
                    )
                # Перетин
                def overlap(p1, p2):
                    c1, r1, c2, r2 = p1
                    C1, R1, C2, R2 = p2
                    if None in (c1, c2, C1, C2):
                        return False
                    horiz = not (max(c1, c2) < min(C1, C2) or min(c1, c2) > max(C1, C2))
                    if None in (r1, r2, R1, R2):
                        return horiz
                    vert = not (max(r1, r2) < min(R1, R2) or min(r1, r2) > max(R1, R2))
                    return horiz and vert
                if overlap(pa, pb):
                    warnings.append(f"range_a {ra} і range_b {rb} перетинаються — swap небезпечний.")

        elif action.action == "delete_rows_matching":
            col = str(params.get("column", "") or "")
            op = str(params.get("operator", "") or "").lower()
            _val = params.get("value")
            if col and not re.match(r"^[A-Za-z]{1,3}$", col):
                warnings.append(f"column «{col}» має бути буквою (A, B, AA...).")
            valid_ops = {
                "eq", "ne", "lt", "gt", "le", "ge",
                "contains", "startswith", "endswith",
                "mod0", "empty", "not_empty",
            }
            if op and op not in valid_ops:
                warnings.append(
                    f"operator «{op}» невідомий. Доступні: {', '.join(sorted(valid_ops))}."
                )
            needs_value = op in {
                "eq", "ne", "lt", "gt", "le", "ge",
                "contains", "startswith", "endswith", "mod0",
            }
            if needs_value and (_val is None or _val == ""):
                warnings.append(
                    f"operator «{op}» потребує value — передай значення для порівняння."
                )
            # column має бути в межах таблиці
            if bounds and col and re.match(r"^[A-Za-z]+$", col):
                col_num = _col_to_num(col)
                if col_num > bounds[0]:
                    warnings.append(
                        f"column {col} поза межами таблиці "
                        f"(є лише до {_num_to_col(bounds[0])})."
                    )
            # Попередження: delete_rows змінює індекси
            warnings.append(
                "Буде видалено цілі рядки — індекси нижче зсунуться вгору. "
                "Undo поверне рядки на місце."
            )

        elif action.action == "delete_columns_matching":
            raw_row = params.get("row")
            op = str(params.get("operator", "") or "").lower()
            _val = params.get("value")
            # row має бути додатнім цілим
            try:
                row_num = int(raw_row) if raw_row is not None else None
            except (TypeError, ValueError):
                row_num = None
            if row_num is None or row_num < 1:
                warnings.append(
                    f"row «{raw_row}» має бути додатнім цілим (1, 2, 3...)."
                )
            valid_ops = {
                "eq", "ne", "lt", "gt", "le", "ge",
                "contains", "startswith", "endswith",
                "mod0", "empty", "not_empty",
            }
            if op and op not in valid_ops:
                warnings.append(
                    f"operator «{op}» невідомий. Доступні: {', '.join(sorted(valid_ops))}."
                )
            needs_value = op in {
                "eq", "ne", "lt", "gt", "le", "ge",
                "contains", "startswith", "endswith", "mod0",
            }
            if needs_value and (_val is None or _val == ""):
                warnings.append(
                    f"operator «{op}» потребує value — передай значення для порівняння."
                )
            # row має бути в межах таблиці
            if bounds and row_num is not None and row_num >= 1:
                max_col, max_row = bounds
                if row_num > max_row:
                    warnings.append(
                        f"row {row_num} поза межами таблиці "
                        f"(є лише до рядка {max_row})."
                    )
            # Попередження: delete_columns змінює літери стовпців
            warnings.append(
                "Буде видалено цілі стовпці — колонки праворуч зсунуться вліво. "
                "Undo поверне стовпці на місце."
            )

        elif action.action == "highlight_matching_cells":
            rng = str(params.get("range", "") or "")
            op = str(params.get("operator", "") or "").lower()
            color = str(params.get("color", "") or "")
            _val = params.get("value")
            parsed = _parse_range(rng)
            if parsed is None and rng and rng != "SELECTION":
                warnings.append(f"Не вдалося розпарсити діапазон «{rng}».")
            elif parsed and bounds:
                w = _is_outside_bounds(parsed, bounds)
                if w:
                    warnings.append(w)
            if color and not re.match(r"^#[0-9A-Fa-f]{6}$", color):
                warnings.append(f"color «{color}» не схожий на HEX (#RRGGBB).")
            valid_ops = {
                "eq", "ne", "lt", "gt", "le", "ge",
                "contains", "startswith", "endswith",
                "mod0", "empty", "not_empty",
            }
            if op and op not in valid_ops:
                warnings.append(
                    f"operator «{op}» невідомий. Доступні: {', '.join(sorted(valid_ops))}."
                )
            needs_value = op in {
                "eq", "ne", "lt", "gt", "le", "ge",
                "contains", "startswith", "endswith", "mod0",
            }
            if needs_value and (_val is None or _val == ""):
                warnings.append(
                    f"operator «{op}» потребує value — передай значення для порівняння."
                )

        elif action.action == "clear_matching_cells":
            rng = str(params.get("range", "") or "")
            op = str(params.get("operator", "") or "").lower()
            _val = params.get("value")
            parsed = _parse_range(rng)
            if parsed is None and rng and rng != "SELECTION":
                warnings.append(f"Не вдалося розпарсити діапазон «{rng}».")
            elif parsed and bounds:
                w = _is_outside_bounds(parsed, bounds)
                if w:
                    warnings.append(w)

            valid_ops = {
                "eq", "ne", "lt", "gt", "le", "ge",
                "contains", "startswith", "endswith",
                "mod0", "empty", "not_empty",
            }
            if op and op not in valid_ops:
                warnings.append(
                    f"operator «{op}» невідомий. Доступні: {', '.join(sorted(valid_ops))}."
                )
            # Для операторів, що потребують value
            needs_value = op in {
                "eq", "ne", "lt", "gt", "le", "ge",
                "contains", "startswith", "endswith", "mod0",
            }
            if needs_value and (_val is None or _val == ""):
                warnings.append(
                    f"operator «{op}» потребує value — передай значення для порівняння."
                )

    except Exception as e:
        # Валідатор НІКОЛИ не повинен фейлити пайплайн — лише логувати
        warnings.append(f"(Внутрішня помилка валідатора: {e})")

    return warnings
