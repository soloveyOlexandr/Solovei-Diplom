# app/services/file_parser.py
"""Парсер файлів: витягує текст з PDF, DOCX, XLSX, CSV, TXT."""

import csv
import io
import logging
from pathlib import Path

import openpyxl
import pdfplumber
from docx import Document as DocxDocument

logger = logging.getLogger(__name__)

# Підтримувані розширення → тип
SUPPORTED_EXTENSIONS: dict[str, str] = {
    ".pdf": "pdf",
    ".docx": "docx",
    ".xlsx": "xlsx",
    ".csv": "csv",
    ".txt": "txt",
}

MAX_SHEET_ROWS = 5000  # обмеження рядків при парсингу Excel


def get_file_type(filename: str) -> str | None:
    """Повертає тип файлу за розширенням або None якщо не підтримується."""
    ext = Path(filename).suffix.lower()
    return SUPPORTED_EXTENSIONS.get(ext)


def parse_file(file_bytes: bytes, filename: str) -> str:
    """Головна функція: приймає байти файлу і повертає витягнутий текст."""
    file_type = get_file_type(filename)
    if file_type is None:
        raise ValueError(f"Непідтримуваний формат файлу: {Path(filename).suffix}")

    parser = _PARSERS[file_type]
    text = parser(file_bytes)
    # Нормалізація пробілів
    lines = [line.rstrip() for line in text.splitlines()]
    text = "\n".join(lines).strip()
    logger.info("Parsed %s (%s): %d chars", filename, file_type, len(text))
    return text


# ── Парсери для кожного формату ──────────────────────────────


def _parse_pdf(data: bytes) -> str:
    pages = []
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                pages.append(text)
    return "\n\n".join(pages)


def _parse_docx(data: bytes) -> str:
    doc = DocxDocument(io.BytesIO(data))
    paragraphs = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if text:
            paragraphs.append(text)
    # Також витягуємо текст з таблиць
    for table in doc.tables:
        rows = []
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            rows.append(" | ".join(cells))
        if rows:
            paragraphs.append("\n".join(rows))
    return "\n\n".join(paragraphs)


def _parse_xlsx(data: bytes) -> str:
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    sheets_text = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i >= MAX_SHEET_ROWS:
                rows.append(f"... (обрізано після {MAX_SHEET_ROWS} рядків)")
                break
            cells = [str(c) if c is not None else "" for c in row]
            rows.append(" | ".join(cells))
        if rows:
            sheets_text.append(f"[Аркуш: {sheet_name}]\n" + "\n".join(rows))
    wb.close()
    return "\n\n".join(sheets_text)


def _parse_csv(data: bytes) -> str:
    text = data.decode("utf-8", errors="replace")
    reader = csv.reader(io.StringIO(text))
    rows = []
    for i, row in enumerate(reader):
        if i >= MAX_SHEET_ROWS:
            rows.append(f"... (обрізано після {MAX_SHEET_ROWS} рядків)")
            break
        rows.append(" | ".join(row))
    return "\n".join(rows)


def _parse_txt(data: bytes) -> str:
    return data.decode("utf-8", errors="replace")


_PARSERS = {
    "pdf": _parse_pdf,
    "docx": _parse_docx,
    "xlsx": _parse_xlsx,
    "csv": _parse_csv,
    "txt": _parse_txt,
}


# ── Програмне витягування таблиць (без LLM) ─────────────────


def parse_file_to_table(file_bytes: bytes, filename: str) -> list[list]:
    """Витягти табличні дані з файлу як 2D масив (перший рядок — заголовки).
    Повертає порожній список якщо таблицю не знайдено."""
    file_type = get_file_type(filename)
    if file_type is None:
        return []

    extractor = _TABLE_EXTRACTORS.get(file_type)
    if not extractor:
        return []

    table = extractor(file_bytes)
    # Відфільтрувати порожні рядки
    table = [row for row in table if any(cell != "" and cell is not None for cell in row)]
    logger.info("Extracted table from %s: %d rows", filename, len(table))
    return table


def _table_from_xlsx(data: bytes) -> list[list]:
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]  # перший аркуш
    rows = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i >= MAX_SHEET_ROWS:
            break
        cells = [c if c is not None else "" for c in row]
        rows.append(cells)
    wb.close()
    return rows


def _table_from_csv(data: bytes) -> list[list]:
    text = data.decode("utf-8", errors="replace")
    reader = csv.reader(io.StringIO(text))
    rows = []
    for i, row in enumerate(reader):
        if i >= MAX_SHEET_ROWS:
            break
        rows.append(row)
    return rows


def _table_from_pdf(data: bytes) -> list[list]:
    """Витягнути першу знайдену таблицю з PDF через pdfplumber."""
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()
            if tables:
                # Взяти найбільшу таблицю зі сторінки
                biggest = max(tables, key=len)
                return [[cell or "" for cell in row] for row in biggest]
    return []


def _table_from_docx(data: bytes) -> list[list]:
    """Витягнути першу таблицю з DOCX."""
    doc = DocxDocument(io.BytesIO(data))
    if not doc.tables:
        return []
    # Взяти першу (найчастіше основну) таблицю
    table = doc.tables[0]
    rows = []
    for row in table.rows:
        cells = [cell.text.strip() for cell in row.cells]
        rows.append(cells)
    return rows


def _table_from_txt(data: bytes) -> list[list]:
    """Спробувати розпарсити TXT як таблицю (tab/pipe/semicolon separated)."""
    text = data.decode("utf-8", errors="replace")
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    if not lines:
        return []

    # Визначити розділювач: tab > pipe > semicolon
    first_line = lines[0]
    if "\t" in first_line:
        sep = "\t"
    elif "|" in first_line:
        sep = "|"
    elif ";" in first_line:
        sep = ";"
    else:
        # Не табличний формат
        return []

    rows = []
    for line in lines[:MAX_SHEET_ROWS]:
        cells = [c.strip() for c in line.split(sep)]
        rows.append(cells)
    return rows


_TABLE_EXTRACTORS = {
    "xlsx": _table_from_xlsx,
    "csv": _table_from_csv,
    "pdf": _table_from_pdf,
    "docx": _table_from_docx,
    "txt": _table_from_txt,
}
