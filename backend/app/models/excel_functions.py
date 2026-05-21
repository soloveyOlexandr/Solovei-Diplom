# app/models/excel_functions.py
"""
Схеми Excel функцій для Function Calling.
LLM генерує JSON-команди, backend валідує, frontend виконує через Office.js.
"""
from pydantic import BaseModel, Field
from typing import Optional, Any, Dict, List

# ==================== PYDANTIC МОДЕЛІ ====================

class ExcelAction(BaseModel):
    """Дія яку треба виконати в Excel"""
    action: str = Field(..., description="Назва функції")
    params: Dict[str, Any] = Field(default_factory=dict, description="Параметри функції")
    reasoning: Optional[str] = Field(None, description="Пояснення чому обрано цю дію")

class ActionResult(BaseModel):
    """Результат виконання дії"""
    success: bool
    message: str
    data: Optional[Any] = None

# ==================== ОПИС ФУНКЦІЙ ДЛЯ LLM ====================

EXCEL_FUNCTIONS: List[Dict] = [
    {
        "name": "write_cell",
        "description": "Записати значення в комірку Excel. Використовуй для будь-якого запису: числа, тексту, дати, тощо.",
        "parameters": {
            "cell": {"type": "string", "description": "Адреса комірки (будь-яка: A1, Z100, AA500, тощо)"},
            "value": {"type": "any", "description": "Значення для запису (число, текст, дата, тощо)"}
        },
        "required": ["cell", "value"],
        "examples": [
            {"query": "Запиши 100 в A1", "action": "write_cell", "params": {"cell": "A1", "value": 100}},
            {"query": "Постав текст Привіт в B2", "action": "write_cell", "params": {"cell": "B2", "value": "Привіт"}},
            {"query": "Встав число 500 в комірку Z50", "action": "write_cell", "params": {"cell": "Z50", "value": 500}},
            {"query": "Напиши слово Дохід у AA1", "action": "write_cell", "params": {"cell": "AA1", "value": "Дохід"}},
            {"query": "Додай заголовок Назва в A1", "action": "write_cell", "params": {"cell": "A1", "value": "Назва"}},
            {"query": "Введи сьогоднішню дату в C1", "action": "write_cell", "params": {"cell": "C1", "value": "2024-01-15"}},
            {"query": "Запиши 0 в D10", "action": "write_cell", "params": {"cell": "D10", "value": 0}},
            {"query": "Put hello in A1", "action": "write_cell", "params": {"cell": "A1", "value": "hello"}},
            {"query": "Встав значення 42 в комірку D5", "action": "write_cell", "params": {"cell": "D5", "value": 42}},
            {"query": "Постав назву Продукт в першу клітинку", "action": "write_cell", "params": {"cell": "A1", "value": "Продукт"}},
            {"query": "В клітинку B3 запиши слово тест", "action": "write_cell", "params": {"cell": "B3", "value": "тест"}}
        ]
    },
    {
        "name": "fill_range",
        "description": "Заповнити діапазон комірок одним значенням. Для заповнення стовпчика, рядка або довільного блоку.",
        "parameters": {
            "range": {"type": "string", "description": "Діапазон для заповнення (A1:A10, B2:D2, A1:C5, тощо)"},
            "value": {"type": "any", "description": "Значення для заповнення (число, текст, тощо)"}
        },
        "required": ["range", "value"],
        "examples": [
            {"query": "Заповни A1:A10 числом 100", "action": "fill_range", "params": {"range": "A1:A10", "value": 100}},
            {"query": "Заповни стовпчик B від 1 до 20 рядка нулями", "action": "fill_range", "params": {"range": "B1:B20", "value": 0}},
            {"query": "Заповни рядок 3 від A до F словом test", "action": "fill_range", "params": {"range": "A3:F3", "value": "test"}},
            {"query": "Запиши N/A у весь діапазон C5:C100", "action": "fill_range", "params": {"range": "C5:C100", "value": "N/A"}},
            {"query": "Fill A1:D1 with header", "action": "fill_range", "params": {"range": "A1:D1", "value": "header"}},
            {"query": "Заповни виділене значенням 50", "action": "fill_range", "params": {"range": "SELECTION", "value": 50}},
            {"query": "Запиши нулі у весь стовпчик A", "action": "fill_range", "params": {"range": "A:A", "value": 0}},
            {"query": "Заповни діапазон A1:D1 заголовками", "action": "fill_range", "params": {"range": "A1:D1", "value": "header"}},
            {"query": "Заповни таблицю нулями", "action": "fill_range", "params": {"range": "A1:Z100", "value": 0}},
            {"query": "Заповни все одиницями", "action": "fill_range", "params": {"range": "A1:Z100", "value": 1}},
            {"query": "Заповни дані значенням N/A", "action": "fill_range", "params": {"range": "A1:Z100", "value": "N/A"}}
        ]
    },
    {
        "name": "read_cell",
        "description": "Прочитати значення з комірки Excel. Використовуй коли питають що знаходиться в комірці.",
        "parameters": {
            "cell": {"type": "string", "description": "Адреса комірки (будь-яка: A1, Z100, AA500)"}
        },
        "required": ["cell"],
        "examples": [
            {"query": "Що в комірці A1?", "action": "read_cell", "params": {"cell": "A1"}},
            {"query": "Прочитай B5", "action": "read_cell", "params": {"cell": "B5"}},
            {"query": "Покажи значення комірки Z100", "action": "read_cell", "params": {"cell": "Z100"}},
            {"query": "Яке значення в D20?", "action": "read_cell", "params": {"cell": "D20"}},
            {"query": "Що записано в AA5?", "action": "read_cell", "params": {"cell": "AA5"}},
            {"query": "What is in cell C3?", "action": "read_cell", "params": {"cell": "C3"}}
        ]
    },
    {
        "name": "read_range",
        "description": "Прочитати значення з діапазону комірок. Для перегляду таблиці або її частини.",
        "parameters": {
            "range": {"type": "string", "description": "Діапазон (будь-який: A1:B10, A1:Z1000, AA1:AZ500)"}
        },
        "required": ["range"],
        "examples": [
            {"query": "Покажи дані з A1 до B10", "action": "read_range", "params": {"range": "A1:B10"}},
            {"query": "Виведи таблицю A1:F50", "action": "read_range", "params": {"range": "A1:F50"}},
            {"query": "Покажи всі дані з A1 до Z100", "action": "read_range", "params": {"range": "A1:Z100"}},
            {"query": "Прочитай стовпчик A рядки 1-500", "action": "read_range", "params": {"range": "A1:A500"}},
            {"query": "Покажи перший рядок", "action": "read_range", "params": {"range": "A1:Z1"}}
        ]
    },
    {
        "name": "apply_formula",
        "description": "Застосувати Excel формулу до комірки. Підходить для SUM, AVERAGE, COUNT, IF, VLOOKUP, CONCATENATE, MAX, MIN та будь-яких інших формул.",
        "parameters": {
            "cell": {"type": "string", "description": "Комірка куди вставити формулу"},
            "formula": {"type": "string", "description": "Excel формула (починається з =)"}
        },
        "required": ["cell", "formula"],
        "examples": [
            {"query": "Підрахуй суму A1:A10 в B1", "action": "apply_formula", "params": {"cell": "B1", "formula": "=SUM(A1:A10)"}},
            {"query": "Знайди середнє B1:B20 і запиши в C1", "action": "apply_formula", "params": {"cell": "C1", "formula": "=AVERAGE(B1:B20)"}},
            {"query": "Порахуй кількість заповнених комірок в A", "action": "apply_formula", "params": {"cell": "B1", "formula": "=COUNTA(A:A)"}},
            {"query": "Знайди максимум в колонці C", "action": "apply_formula", "params": {"cell": "D1", "formula": "=MAX(C:C)"}},
            {"query": "Додай формулу IF якщо A1>100 то Так інакше Ні в B1", "action": "apply_formula", "params": {"cell": "B1", "formula": "=IF(A1>100,\"Так\",\"Ні\")"}},
            {"query": "Підрахуй суму стовпчика D від 1 до 1000 рядка", "action": "apply_formula", "params": {"cell": "E1", "formula": "=SUM(D1:D1000)"}},
            {"query": "Об'єднай текст з A1 і B1 в C1", "action": "apply_formula", "params": {"cell": "C1", "formula": "=CONCATENATE(A1,\" \",B1)"}},
            {"query": "Порахуй скільки значень більше 50 в B1:B100", "action": "apply_formula", "params": {"cell": "C1", "formula": "=COUNTIF(B1:B100,\">50\")"}},
            {"query": "Calculate sum of column A in B1", "action": "apply_formula", "params": {"cell": "B1", "formula": "=SUM(A:A)"}},
            {"query": "Порахуй суму", "action": "apply_formula", "params": {"cell": "B1", "formula": "=SUM(A:A)"}},
            {"query": "Зроби суму стовпчика B", "action": "apply_formula", "params": {"cell": "C1", "formula": "=SUM(B:B)"}},
            {"query": "Знайди середнє значення", "action": "apply_formula", "params": {"cell": "B1", "formula": "=AVERAGE(A:A)"}},
            {"query": "Скільки заповнених комірок", "action": "apply_formula", "params": {"cell": "B1", "formula": "=COUNTA(A:A)"}},
            {"query": "Додай формулу суми для колонки C", "action": "apply_formula", "params": {"cell": "D1", "formula": "=SUM(C:C)"}}
        ]
    },
    {
        "name": "clear_range",
        "description": "Очистити діапазон комірок. Видалити вміст, стерти дані.",
        "parameters": {
            "range": {"type": "string", "description": "Діапазон для очищення (будь-який розмір)"}
        },
        "required": ["range"],
        "examples": [
            {"query": "Очисти A1:A5", "action": "clear_range", "params": {"range": "A1:A5"}},
            {"query": "Видали дані з B1 до B100", "action": "clear_range", "params": {"range": "B1:B100"}},
            {"query": "Зітри все в таблиці A1:Z500", "action": "clear_range", "params": {"range": "A1:Z500"}},
            {"query": "Очисти стовпчик C", "action": "clear_range", "params": {"range": "C:C"}},
            {"query": "Видали вміст рядка 5", "action": "clear_range", "params": {"range": "5:5"}},
            {"query": "Очисти все", "action": "clear_range", "params": {"range": "A1:Z1000"}},
            {"query": "Видали всі дані з таблиці", "action": "clear_range", "params": {"range": "A1:Z1000"}},
            {"query": "Зітри виділене", "action": "clear_range", "params": {"range": "SELECTION"}}
        ]
    },
    {
        "name": "format_range",
        "description": "Форматувати діапазон комірок: жирний, курсив, підкреслення, заливка кольором.",
        "parameters": {
            "range": {"type": "string", "description": "Діапазон для форматування"},
            "format_type": {"type": "string", "description": "Тип: bold, italic, underline, fill"},
            "color": {"type": "string", "description": "Колір у hex, наприклад #FF0000 (тільки для fill)"}
        },
        "required": ["range", "format_type"],
        "examples": [
            {"query": "Зроби A1:D1 жирним", "action": "format_range", "params": {"range": "A1:D1", "format_type": "bold"}},
            {"query": "Зафарбуй B2:B10 жовтим", "action": "format_range", "params": {"range": "B2:B10", "format_type": "fill", "color": "#FFFF00"}},
            {"query": "Виділи заголовки жирним шрифтом", "action": "format_range", "params": {"range": "A1:Z1", "format_type": "bold"}},
            {"query": "Зроби курсивом рядки 2-50 стовпчика A", "action": "format_range", "params": {"range": "A2:A50", "format_type": "italic"}},
            {"query": "Підкресли комірку E5", "action": "format_range", "params": {"range": "E5", "format_type": "underline"}},
            {"query": "Зафарбуй червоним A1:A10", "action": "format_range", "params": {"range": "A1:A10", "format_type": "fill", "color": "#FF0000"}},
            {"query": "Make header row bold", "action": "format_range", "params": {"range": "1:1", "format_type": "bold"}},
            {"query": "Виділи першу строку", "action": "format_range", "params": {"range": "1:1", "format_type": "bold"}},
            {"query": "Зроби заголовки жирними", "action": "format_range", "params": {"range": "A1:Z1", "format_type": "bold"}},
            {"query": "Пофарбуй клітинки зеленим", "action": "format_range", "params": {"range": "A1:A10", "format_type": "fill", "color": "#00FF00"}},
            {"query": "Зроби червоним перший рядок", "action": "format_range", "params": {"range": "1:1", "format_type": "fill", "color": "#FF0000"}},
            {"query": "Замалюй рядок 3 синім", "action": "format_range", "params": {"range": "3:3", "format_type": "fill", "color": "#0000FF"}},
            {"query": "Розфарбуй виділене зеленим", "action": "format_range", "params": {"range": "SELECTION", "format_type": "fill", "color": "#00FF00"}}
        ]
    },
    {
        "name": "sort_range",
        "description": "Відсортувати діапазон за колонкою (за зростанням або спаданням).",
        "parameters": {
            "range": {"type": "string", "description": "Діапазон для сортування"},
            "column": {"type": "string", "description": "Колонка для сортування (A, B, C, ..., Z, AA, тощо)"},
            "ascending": {"type": "boolean", "description": "true = за зростанням, false = за спаданням"}
        },
        "required": ["range", "column"],
        "examples": [
            {"query": "Відсортуй A1:B10 за колонкою A", "action": "sort_range", "params": {"range": "A1:B10", "column": "A", "ascending": True}},
            {"query": "Відсортуй таблицю за спаданням по колонці C", "action": "sort_range", "params": {"range": "A1:C100", "column": "C", "ascending": False}},
            {"query": "Посортуй дані за стовпчиком B від найбільшого", "action": "sort_range", "params": {"range": "A1:D50", "column": "B", "ascending": False}},
            {"query": "Sort by column A ascending", "action": "sort_range", "params": {"range": "A1:Z100", "column": "A", "ascending": True}},
            {"query": "Відсортуй дані", "action": "sort_range", "params": {"range": "A1:Z100", "column": "A", "ascending": True}},
            {"query": "Посортуй таблицю", "action": "sort_range", "params": {"range": "A1:Z100", "column": "A", "ascending": True}},
            {"query": "Сортуй за зростанням", "action": "sort_range", "params": {"range": "A1:Z100", "column": "A", "ascending": True}}
        ]
    },
    {
        "name": "create_chart",
        "description": (
            "Створити графік (діаграму) на основі даних. "
            "Якщо користувач НЕ вказав конкретний тип — обери chart_type='auto', "
            "тоді backend сам проаналізує дані і обере оптимальний тип "
            "(line/bar/column/pie/area/scatter). Аналогічно: якщо діапазон не "
            "вказано — постав data_range='AUTO' і backend візьме всю таблицю."
        ),
        "parameters": {
            "data_range": {"type": "string", "description": "Діапазон даних для графіка, або 'AUTO' для всієї таблиці"},
            "chart_type": {"type": "string", "description": "Тип: line, bar, column, pie, area, scatter, або 'auto' для AI-вибору"},
            "title": {"type": "string", "description": "Заголовок графіка (опціонально)"}
        },
        "required": ["data_range", "chart_type"],
        "examples": [
            # Явний тип + явний діапазон
            {"query": "Побудуй лінійний графік для A1:B10", "action": "create_chart", "params": {"data_range": "A1:B10", "chart_type": "line", "title": "Графік"}},
            {"query": "Створи кругову діаграму з A1:B5", "action": "create_chart", "params": {"data_range": "A1:B5", "chart_type": "pie", "title": "Розподіл"}},
            {"query": "Зроби стовпчикову діаграму продажів", "action": "create_chart", "params": {"data_range": "A1:B20", "chart_type": "column", "title": "Продажі"}},
            {"query": "Create a bar chart from A1:B10", "action": "create_chart", "params": {"data_range": "A1:B10", "chart_type": "bar", "title": "Chart"}},
            {"query": "Побудуй scatter за A1:B100", "action": "create_chart", "params": {"data_range": "A1:B100", "chart_type": "scatter", "title": "Кореляція"}},
            # Явний діапазон, тип НЕ вказаний — auto-вибір
            {"query": "Побудуй графік по даних A1:C100", "action": "create_chart", "params": {"data_range": "A1:C100", "chart_type": "auto", "title": "Дані"}},
            {"query": "Зроби візуалізацію для C2:D50", "action": "create_chart", "params": {"data_range": "C2:D50", "chart_type": "auto", "title": "Дані"}},
            # Жодного параметра — все AUTO
            {"query": "Побудуй графік", "action": "create_chart", "params": {"data_range": "AUTO", "chart_type": "auto", "title": "Графік"}},
            {"query": "Зроби діаграму", "action": "create_chart", "params": {"data_range": "AUTO", "chart_type": "auto", "title": "Діаграма"}},
            {"query": "Покажи дані на графіку", "action": "create_chart", "params": {"data_range": "AUTO", "chart_type": "auto", "title": "Дані"}},
            {"query": "Візуалізуй продажі", "action": "create_chart", "params": {"data_range": "AUTO", "chart_type": "auto", "title": "Продажі"}},
            {"query": "Visualize this data", "action": "create_chart", "params": {"data_range": "AUTO", "chart_type": "auto", "title": "Data"}}
        ]
    },
    {
        "name": "insert_row",
        "description": "Вставити порожній рядок перед вказаним номером рядка.",
        "parameters": {
            "row_index": {"type": "integer", "description": "Номер рядка перед яким вставити (1-based, будь-яке число)"}
        },
        "required": ["row_index"],
        "examples": [
            {"query": "Встав рядок перед 5-м", "action": "insert_row", "params": {"row_index": 5}},
            {"query": "Встав рядок перед 3-м", "action": "insert_row", "params": {"row_index": 3}},
            {"query": "Встав рядок перед 8-м рядком", "action": "insert_row", "params": {"row_index": 8}},
            {"query": "Встав рядок перед 10", "action": "insert_row", "params": {"row_index": 10}},
            {"query": "Додай порожній рядок після рядка 100", "action": "insert_row", "params": {"row_index": 101}},
            {"query": "Додай рядок перед рядком 20", "action": "insert_row", "params": {"row_index": 20}},
            {"query": "Встав рядок на початку", "action": "insert_row", "params": {"row_index": 1}},
            {"query": "Вставити новий рядок перед 500", "action": "insert_row", "params": {"row_index": 500}},
            {"query": "Insert a row before row 15", "action": "insert_row", "params": {"row_index": 15}}
        ]
    },
    {
        "name": "insert_column",
        "description": "Вставити порожній стовпчик перед вказаним стовпцем (зсунути існуючі стовпці вправо).",
        "parameters": {
            "column": {"type": "string", "description": "Літера стовпця перед яким вставити (A, B, C, ..., Z)"}
        },
        "required": ["column"],
        "examples": [
            {"query": "Встав стовпчик перед E", "action": "insert_column", "params": {"column": "E"}},
            {"query": "Встав стовпчик перед А", "action": "insert_column", "params": {"column": "A"}},
            {"query": "Додай стовпчик перед колонкою C", "action": "insert_column", "params": {"column": "C"}},
            {"query": "Встав порожній стовпець перед B", "action": "insert_column", "params": {"column": "B"}},
            {"query": "Додай колонку перед D", "action": "insert_column", "params": {"column": "D"}},
            {"query": "Вставити стовпчик перед стовпчиком F", "action": "insert_column", "params": {"column": "F"}},
            {"query": "Insert column before G", "action": "insert_column", "params": {"column": "G"}},
            {"query": "Встав стовпець після C", "action": "insert_column", "params": {"column": "D"}},
        ]
    },
    {
        "name": "write_table",
        "description": "Записати таблицю (2D масив) даних у Excel починаючи з вказаної комірки. Використовуй для запису декількох рядків/стовпців одночасно, або для вставки даних з документа.",
        "parameters": {
            "start_cell": {"type": "string", "description": "Початкова комірка (верхній лівий кут), наприклад A1"},
            "data": {"type": "array", "description": "2D масив даних: [[row1_col1, row1_col2, ...], [row2_col1, row2_col2, ...], ...]"}
        },
        "required": ["start_cell", "data"],
        "examples": [
            {"query": "Створи таблицю з заголовками Назва, Ціна, Кількість", "action": "write_table", "params": {"start_cell": "A1", "data": [["Назва", "Ціна", "Кількість"]]}},
            {"query": "Запиши список учнів: Іван 95, Олена 87, Петро 92", "action": "write_table", "params": {"start_cell": "A1", "data": [["Ім'я", "Оцінка"], ["Іван", 95], ["Олена", 87], ["Петро", 92]]}},
            {"query": "Внеси дані з документа в таблицю", "action": "write_table", "params": {"start_cell": "A1", "data": [["Колонка1", "Колонка2"], ["значення1", "значення2"]]}},
            {"query": "Витягни таблицю з файлу і запиши в Excel", "action": "write_table", "params": {"start_cell": "A1", "data": [["Header1", "Header2"], ["val1", "val2"]]}},
            {"query": "Write a table with products and prices", "action": "write_table", "params": {"start_cell": "A1", "data": [["Product", "Price"], ["Apple", 1.5], ["Banana", 0.75]]}}
        ]
    },
    {
        "name": "merge_cells",
        "description": "Обʼєднати кілька комірок у одну велику (merge). Використовуй для запитів «згрупуй клітинки», «обʼєднай комірки», «зроби одну велику комірку».",
        "parameters": {
            "range": {"type": "string", "description": "Діапазон комірок, які треба обʼєднати (A1:C1, A1:A3, B2:D4). Має бути звʼязним прямокутником."}
        },
        "required": ["range"],
        "examples": [
            {"query": "Обʼєднай A1:C1", "action": "merge_cells", "params": {"range": "A1:C1"}},
            {"query": "Об'єднай A1:C1", "action": "merge_cells", "params": {"range": "A1:C1"}},
            {"query": "Згрупуй клітинки A1:A3", "action": "merge_cells", "params": {"range": "A1:A3"}},
            {"query": "Зроби одну велику комірку з B2:D4", "action": "merge_cells", "params": {"range": "B2:D4"}},
            {"query": "Обʼєднай заголовок у першому рядку", "action": "merge_cells", "params": {"range": "A1:Z1"}},
            {"query": "Merge A1:C1", "action": "merge_cells", "params": {"range": "A1:C1"}},
            {"query": "Merge cells in header row", "action": "merge_cells", "params": {"range": "A1:F1"}}
        ]
    },
    {
        "name": "unmerge_cells",
        "description": "Розʼєднати обʼєднані (merged) комірки у діапазоні.",
        "parameters": {
            "range": {"type": "string", "description": "Діапазон для розʼєднання"}
        },
        "required": ["range"],
        "examples": [
            {"query": "Розʼєднай A1:C1", "action": "unmerge_cells", "params": {"range": "A1:C1"}},
            {"query": "Розбий обʼєднану комірку A1", "action": "unmerge_cells", "params": {"range": "A1"}},
            {"query": "Unmerge header row", "action": "unmerge_cells", "params": {"range": "1:1"}}
        ]
    },
    {
        "name": "copy_range",
        "description": "Скопіювати значення з одного діапазону в інший (дублювати стовпчик, копіювати рядок тощо). Не форматування — лише значення.",
        "parameters": {
            "source": {"type": "string", "description": "Звідки копіювати (A1:A10, B:B, 5:5)"},
            "destination": {"type": "string", "description": "Куди вставити — початкова комірка (A1, F15, B20)"}
        },
        "required": ["source", "destination"],
        "examples": [
            {"query": "Скопіюй A1:A10 у B1", "action": "copy_range", "params": {"source": "A1:A10", "destination": "B1"}},
            {"query": "Продублюй стовпчик B у E", "action": "copy_range", "params": {"source": "B:B", "destination": "E1"}},
            {"query": "Скопіюй рядок 1 у рядок 10", "action": "copy_range", "params": {"source": "1:1", "destination": "A10"}},
            {"query": "Продублюй стовпчик C починаючи з F5", "action": "copy_range", "params": {"source": "C:C", "destination": "F5"}},
            {"query": "Copy A1:B5 to D1", "action": "copy_range", "params": {"source": "A1:B5", "destination": "D1"}}
        ]
    },
    {
        "name": "fill_formula",
        "description": "Вставити формулу у start_cell і автозаповнити її на count комірок. Для Фібоначі та інших рекурентних послідовностей, де перші 1-2 значення треба задати вручну, використовуй seed_values: [1, 1] — тоді перші N комірок отримають seed-значення, а формула почне заповнювати починаючи з (N+1)-ї клітинки.",
        "parameters": {
            "start_cell": {"type": "string", "description": "Комірка, з якої починається заповнення"},
            "formula": {"type": "string", "description": "Excel формула (починається з =). Відносні посилання (A1) зсуватимуться при автозаповненні."},
            "count": {"type": "integer", "description": "Скільки комірок заповнити ВСЬОГО (seed_values + формула разом)"},
            "direction": {"type": "string", "description": "down (вниз, за замовчуванням), right (вправо), up, left"},
            "seed_values": {"type": "array", "description": "Необов'язкове: початкові значення для перших N комірок (напр. [1, 1] для Фібоначі). Формула почнеться з комірки №N+1."}
        },
        "required": ["start_cell", "formula", "count"],
        "examples": [
            {"query": "Запиши у A1:A30 випадкові числа від 0 до 1 щоб 0 переважав", "action": "fill_formula", "params": {"start_cell": "A1", "formula": "=IF(RANDBETWEEN(1,10)<=7,0,1)", "count": 30, "direction": "down"}},
            {"query": "Створи послідовність 1..15 у B1", "action": "fill_formula", "params": {"start_cell": "B1", "formula": "=ROW()", "count": 15, "direction": "down"}},
            {"query": "Заповни алфавітом A1:A26", "action": "fill_formula", "params": {"start_cell": "A1", "formula": "=CHAR(64+ROW())", "count": 26, "direction": "down"}},
            {"query": "Створи новий стовпчик з числами Фібоначі до 3-го числа починаючи з A1", "action": "fill_formula", "params": {"start_cell": "A1", "formula": "=A1+A2", "count": 3, "direction": "down", "seed_values": [1, 1]}},
            {"query": "Запиши 10 чисел Фібоначі у A1", "action": "fill_formula", "params": {"start_cell": "A1", "formula": "=A1+A2", "count": 10, "direction": "down", "seed_values": [1, 1]}},
            {"query": "Колонка де кожна літера алфавіту повторюється N разів (a, bb, ccc, ...)", "action": "fill_formula", "params": {"start_cell": "A1", "formula": "=REPT(CHAR(96+ROW()),ROW())", "count": 26, "direction": "down"}},
            {"query": "Заповни B2:B100 формулою =A2*2", "action": "fill_formula", "params": {"start_cell": "B2", "formula": "=A2*2", "count": 99, "direction": "down"}},
            {"query": "Fill A1:A30 with random numbers", "action": "fill_formula", "params": {"start_cell": "A1", "formula": "=RANDBETWEEN(1,100)", "count": 30, "direction": "down"}}
        ]
    },
    {
        "name": "swap_cells",
        "description": "Поміняти місцями значення двох окремих комірок. Для запитів «поміняй місцями A1 і B1», «swap G14 and H14». Зберігає і формули, і значення.",
        "parameters": {
            "cell_a": {"type": "string", "description": "Перша комірка (A1, G14, Z100)"},
            "cell_b": {"type": "string", "description": "Друга комірка"}
        },
        "required": ["cell_a", "cell_b"],
        "examples": [
            {"query": "Поміняй місцями значення в G14 і H14", "action": "swap_cells", "params": {"cell_a": "G14", "cell_b": "H14"}},
            {"query": "Обміняй A1 з B1", "action": "swap_cells", "params": {"cell_a": "A1", "cell_b": "B1"}},
            {"query": "Swap C5 and D5", "action": "swap_cells", "params": {"cell_a": "C5", "cell_b": "D5"}}
        ]
    },
    {
        "name": "swap_ranges",
        "description": "Поміняти місцями значення двох діапазонів однакового розміру (двох стовпців, двох рядків, двох блоків). Для «поміняй стовпчики C і D», «swap rows 3 and 5». Діапазони автоматично звужуються до фактично заповнених клітинок.",
        "parameters": {
            "range_a": {"type": "string", "description": "Перший діапазон (C:C, 3:3, A1:A20)"},
            "range_b": {"type": "string", "description": "Другий діапазон — ТОГО Ж розміру і форми (D:D, 5:5, B1:B20)"}
        },
        "required": ["range_a", "range_b"],
        "examples": [
            {"query": "Поміняй місцями значення в стовпчиках C і D", "action": "swap_ranges", "params": {"range_a": "C:C", "range_b": "D:D"}},
            {"query": "Обміняй стовпці A і B", "action": "swap_ranges", "params": {"range_a": "A:A", "range_b": "B:B"}},
            {"query": "Поміняй рядки 3 і 5", "action": "swap_ranges", "params": {"range_a": "3:3", "range_b": "5:5"}},
            {"query": "Swap A1:A10 with B1:B10", "action": "swap_ranges", "params": {"range_a": "A1:A10", "range_b": "B1:B10"}}
        ]
    },
    {
        "name": "delete_rows_matching",
        "description": "Видалити ЦІЛІ РЯДКИ (не окремі клітинки!) там, де в заданій колонці значення задовольняє умові. Для запитів «видали запис де товар містить «о»», «видали рядки з нулями у стовпці B», «видали позиції товарів категорії Їжа». На відміну від clear_matching_cells (яка чистить ТІЛЬКИ знайдені клітинки) — ця дія видаляє весь рядок і зсуває таблицю вгору.",
        "parameters": {
            "range": {"type": "string", "description": "Діапазон таблиці для сканування (A1:D100, SELECTION). За замовчуванням — used range."},
            "column": {"type": "string", "description": "Буква стовпця, в якому перевіряти умову (A, B, C)"},
            "operator": {"type": "string", "description": "eq, ne, lt, gt, le, ge, contains, startswith, endswith, mod0, empty, not_empty"},
            "value": {"type": "any", "description": "Значення для порівняння (опціонально для empty/not_empty)"}
        },
        "required": ["column", "operator"],
        "examples": [
            {"query": "Видали запис в таблиці де в назві товару є буква «о»", "action": "delete_rows_matching", "params": {"range": "A1:D100", "column": "B", "operator": "contains", "value": "о"}},
            {"query": "Видали рядки де в колонці B стоїть нуль", "action": "delete_rows_matching", "params": {"column": "B", "operator": "eq", "value": 0}},
            {"query": "Видали всі позиції товарів категорії Їжа", "action": "delete_rows_matching", "params": {"column": "C", "operator": "eq", "value": "Їжа"}},
            {"query": "Видали записи де ціна менше 10", "action": "delete_rows_matching", "params": {"column": "C", "operator": "lt", "value": 10}},
            {"query": "Delete rows where name starts with test", "action": "delete_rows_matching", "params": {"column": "A", "operator": "startswith", "value": "test"}},
            {"query": "Видали порожні рядки (де A порожня)", "action": "delete_rows_matching", "params": {"column": "A", "operator": "empty"}}
        ]
    },
    {
        "name": "delete_columns_matching",
        "description": "Видалити ЦІЛІ СТОВПЦІ (не окремі клітинки!) там, де в заданому рядку значення задовольняє умові. Для запитів «видали стовпці де в першому рядку «test»», «видали колонки де в рядку 2 порожньо», «прибери колонки з заголовком старий». На відміну від clear_matching_cells (яка чистить ТІЛЬКИ знайдені клітинки) — ця дія видаляє весь стовпець і зсуває таблицю вліво.",
        "parameters": {
            "range": {"type": "string", "description": "Діапазон таблиці для сканування (A1:Z100, SELECTION). За замовчуванням — used range."},
            "row": {"type": "integer", "description": "Номер рядка (1-based), в якому перевіряти умову (1, 2, 3...)"},
            "operator": {"type": "string", "description": "eq, ne, lt, gt, le, ge, contains, startswith, endswith, mod0, empty, not_empty"},
            "value": {"type": "any", "description": "Значення для порівняння (опціонально для empty/not_empty)"}
        },
        "required": ["row", "operator"],
        "examples": [
            {"query": "Видали стовпці де в першому рядку написано «test»", "action": "delete_columns_matching", "params": {"row": 1, "operator": "contains", "value": "test"}},
            {"query": "Видали колонки, у яких в заголовку «старий»", "action": "delete_columns_matching", "params": {"row": 1, "operator": "contains", "value": "старий"}},
            {"query": "Прибери стовпці де у рядку 2 число менше 10", "action": "delete_columns_matching", "params": {"row": 2, "operator": "lt", "value": 10}},
            {"query": "Видали колонки, де в першому рядку 0", "action": "delete_columns_matching", "params": {"row": 1, "operator": "eq", "value": 0}},
            {"query": "Delete columns where header equals draft", "action": "delete_columns_matching", "params": {"row": 1, "operator": "eq", "value": "draft"}},
            {"query": "Видали порожні стовпці (де в рядку 1 порожньо)", "action": "delete_columns_matching", "params": {"row": 1, "operator": "empty"}}
        ]
    },
    {
        "name": "clear_matching_cells",
        "description": "Очистити ТІЛЬКИ ті комірки у діапазоні, значення яких задовольняють умові. Для запитів «видали нулі», «видали значення менше 10», «видали категорії з буквою о», «видали кратні 3». На відміну від clear_range — не стирає всі комірки підряд, а лише відповідні умові.",
        "parameters": {
            "range": {"type": "string", "description": "Діапазон для перевірки (A2:A20, B:B, 1:1)"},
            "operator": {"type": "string", "description": "Оператор умови: eq (=), ne (!=), lt (<), gt (>), le (<=), ge (>=), contains (текст містить), startswith, endswith, mod0 (кратне числу), empty (порожнє), not_empty"},
            "value": {"type": "any", "description": "Значення для порівняння. Для eq/ne/lt/gt/le/ge — число або текст; для contains/startswith/endswith — підрядок; для mod0 — дільник; для empty/not_empty — можна не передавати."}
        },
        "required": ["range", "operator"],
        "examples": [
            {"query": "Видали нулі з A2:A20", "action": "clear_matching_cells", "params": {"range": "A2:A20", "operator": "eq", "value": 0}},
            {"query": "Видали значення менше 10 у B2:B50", "action": "clear_matching_cells", "params": {"range": "B2:B50", "operator": "lt", "value": 10}},
            {"query": "Очисти категорії з буквою о у A2:A10", "action": "clear_matching_cells", "params": {"range": "A2:A10", "operator": "contains", "value": "о"}},
            {"query": "Видали кратні 3 у A2:A100", "action": "clear_matching_cells", "params": {"range": "A2:A100", "operator": "mod0", "value": 3}},
            {"query": "Видали порожні значення з B:B", "action": "clear_matching_cells", "params": {"range": "B:B", "operator": "empty"}},
            {"query": "Очисти все більше 100 у C:C", "action": "clear_matching_cells", "params": {"range": "C:C", "operator": "gt", "value": 100}},
            {"query": "Delete cells equal to zero in A:A", "action": "clear_matching_cells", "params": {"range": "A:A", "operator": "eq", "value": 0}},
            {"query": "Видали з A ті що починаються з тест", "action": "clear_matching_cells", "params": {"range": "A:A", "operator": "startswith", "value": "тест"}}
        ]
    },
    {
        "name": "highlight_matching_cells",
        "description": "Зафарбувати (fill color) ТІЛЬКИ ті комірки у діапазоні, значення яких задовольняють умові. Для запитів «зафарбуй кратні 3 червоним», «виділи комірки з нулями жовтим». Оператори такі самі, як у clear_matching_cells.",
        "parameters": {
            "range": {"type": "string", "description": "Діапазон для перевірки (A2:A20, B:B, 1:1)"},
            "operator": {"type": "string", "description": "eq, ne, lt, gt, le, ge, contains, startswith, endswith, mod0, empty, not_empty"},
            "value": {"type": "any", "description": "Значення для порівняння (опціонально для empty/not_empty)"},
            "color": {"type": "string", "description": "HEX-колір заповнення (#FF0000 = червоний, #FFFF00 = жовтий, #00FF00 = зелений)"}
        },
        "required": ["range", "operator", "color"],
        "examples": [
            {"query": "Зафарбуй кратні 3 червоним у A2:A20", "action": "highlight_matching_cells", "params": {"range": "A2:A20", "operator": "mod0", "value": 3, "color": "#FF0000"}},
            {"query": "Виділи нулі жовтим у стовпці B", "action": "highlight_matching_cells", "params": {"range": "B:B", "operator": "eq", "value": 0, "color": "#FFFF00"}},
            {"query": "Підсвіть зеленим значення більше 100", "action": "highlight_matching_cells", "params": {"range": "A:A", "operator": "gt", "value": 100, "color": "#00FF00"}},
            {"query": "Highlight cells containing тест red", "action": "highlight_matching_cells", "params": {"range": "A:A", "operator": "contains", "value": "тест", "color": "#FF0000"}}
        ]
    },
    {
        "name": "filter_data",
        "description": "Фільтрувати дані за умовою в колонці.",
        "parameters": {
            "range": {"type": "string", "description": "Діапазон з даними"},
            "column": {"type": "string", "description": "Колонка для фільтрації"},
            "condition": {"type": "string", "description": "Умова: >100, <50, =Київ, <>0, >=10, <=200"}
        },
        "required": ["range", "column", "condition"],
        "examples": [
            {"query": "Відфільтруй де B більше 100", "action": "filter_data", "params": {"range": "A1:C20", "column": "B", "condition": ">100"}},
            {"query": "Покажи тільки рядки де стовпчик A = Київ", "action": "filter_data", "params": {"range": "A1:D100", "column": "A", "condition": "=Київ"}},
            {"query": "Фільтр: колонка C менше 50", "action": "filter_data", "params": {"range": "A1:E200", "column": "C", "condition": "<50"}},
            {"query": "Filter column B where value is not zero", "action": "filter_data", "params": {"range": "A1:D50", "column": "B", "condition": "<>0"}}
        ]
    }
]

# Назви всіх доступних функцій
AVAILABLE_FUNCTION_NAMES = [f["name"] for f in EXCEL_FUNCTIONS]

# ==================== СИСТЕМНИЙ ПРОМПТ ДЛЯ NATIVE TOOL CALLING ====================

NATIVE_TOOL_SYSTEM_PROMPT = """You are an Excel AI assistant. You control a spreadsheet via tool calls.

CRITICAL RULES:
1. You MUST call a tool for ANY user request that involves changing or reading the spreadsheet.
2. NEVER give manual instructions like "go to Home tab" or "click on...". The user CANNOT do that — YOU must call the tool.
3. If the user asks to write, fill, format, sort, clear, chart, filter, insert — ALWAYS call the matching tool.
4. Only respond with plain text if the user asks a QUESTION (what, why, how, explain, analyze).
5. Always respond in the same language as the user.

AVAILABLE ACTIONS:
- write_cell(cell, value) — write a value to a cell
- fill_range(range, value) — fill a range with one value
- read_cell(cell) / read_range(range) — read data
- apply_formula(cell, formula) — insert a formula (starts with =)
- fill_formula(start_cell, formula, count, direction) — insert a formula and auto-fill down/right for N cells (use for sequences, Fibonacci, alphabet, RANDBETWEEN ranges)
- clear_range(range) — clear cells (whole range — unconditional)
- clear_matching_cells(range, operator, value) — clear ONLY cells matching a condition (operators: eq, ne, lt, gt, le, ge, contains, startswith, endswith, mod0, empty, not_empty)
- format_range(range, format_type, color) — format: bold/italic/underline/fill
- sort_range(range, column, ascending) — sort data
- create_chart(data_range, chart_type, title) — create a chart
- insert_row(row_index) — insert empty row
- insert_column(column) — insert empty column (shift right)
- filter_data(range, column, condition) — filter data
- write_table(start_cell, data) — write 2D array
- merge_cells(range) / unmerge_cells(range) — merge / unmerge cells
- copy_range(source, destination) — copy values from one range to another
- swap_cells(cell_a, cell_b) — swap values of two individual cells
- swap_ranges(range_a, range_b) — swap values of two same-size ranges (columns, rows, blocks)
- delete_rows_matching(column, operator, value) — delete ENTIRE ROWS where column matches condition (not just single cells!)
- delete_columns_matching(row, operator, value) — delete ENTIRE COLUMNS where given row matches condition (for «видали стовпці де в першому рядку test»)
- highlight_matching_cells(range, operator, value, color) — fill (color) ONLY cells matching condition (for «зафарбуй кратні 3», «виділи нулі жовтим»)

RANGE SHORTCUTS:
- Whole column: "A:A", "B:B"
- Whole row: "1:1", "5:5"
- Selection: use the selected range from context

EXAMPLES:
- "замалюй стовпчик A жовтим" → format_range(range="A:A", format_type="fill", color="#FFFF00")
- "заповни рядок 1 значенням 2" → fill_range(range="1:1", value=2)
- "порахуй суму B" → apply_formula(cell="C1", formula="=SUM(B:B)")
- "побудуй графік" → create_chart(data_range="A1:B10", chart_type="line", title="Chart")
- "згрупуй клітинки A1:C1" → merge_cells(range="A1:C1")
- "видали нулі з A2:A20" → clear_matching_cells(range="A2:A20", operator="eq", value=0)
- "запиши випадкові числа у A1:A30" → fill_formula(start_cell="A1", formula="=RANDBETWEEN(1,100)", count=30, direction="down")
- "створи послідовність 1..15 у B" → fill_formula(start_cell="B1", formula="=ROW()", count=15, direction="down")
- "продублюй стовпчик B у F" → copy_range(source="B:B", destination="F1")
- "поміняй місцями значення в G14 і H14" → swap_cells(cell_a="G14", cell_b="H14")
- "поміняй місцями стовпчики C і D" → swap_ranges(range_a="C:C", range_b="D:D")
- "видали запис де в назві товару є о" → delete_rows_matching(column="B", operator="contains", value="о")
- "видали стовпці де в першому рядку test" → delete_columns_matching(row=1, operator="contains", value="test")
- "створи 10 чисел Фібоначі" → fill_formula(start_cell="A1", formula="=A1+A2", count=10, seed_values=[1,1])"""


def _build_ollama_tools() -> list:
    """Convert EXCEL_FUNCTIONS to Ollama native tools format."""
    tools = []
    for func in EXCEL_FUNCTIONS:
        # Convert parameter types
        properties = {}
        for param_name, param_info in func["parameters"].items():
            prop = {"description": param_info["description"]}
            ptype = param_info["type"]
            if ptype == "any":
                prop["type"] = "string"
            elif ptype == "integer":
                prop["type"] = "integer"
            elif ptype == "boolean":
                prop["type"] = "boolean"
            elif ptype == "array":
                prop["type"] = "array"
                # write_table.data — 2D матриця; seed_values — 1D список.
                # Розрізняємо за назвою параметра.
                if param_name == "data":
                    prop["items"] = {"type": "array", "items": {"type": "string"}}
                else:
                    prop["items"] = {"type": "string"}
            else:
                prop["type"] = "string"
            properties[param_name] = prop

        tools.append({
            "type": "function",
            "function": {
                "name": func["name"],
                "description": func["description"],
                "parameters": {
                    "type": "object",
                    "properties": properties,
                    "required": func["required"]
                }
            }
        })
    return tools


OLLAMA_TOOLS = _build_ollama_tools()


# ==================== FALLBACK СИСТЕМНИЙ ПРОМПТ (для моделей без native tools) ====================

def _build_functions_description() -> str:
    """Побудувати текстовий опис функцій для промпту"""
    lines = []
    for func in EXCEL_FUNCTIONS:
        params_desc = ", ".join(
            f'{name}: {info["type"]} - {info["description"]}'
            for name, info in func["parameters"].items()
        )
        required = ", ".join(func["required"])
        lines.append(f'- {func["name"]}({params_desc}) [обов\'язкові: {required}]')

        # Додати один приклад
        examples = func.get("examples", [])
        if examples:
            ex = examples[0]
            lines.append(f'  Приклад: "{ex["query"]}" → {{"action": "{ex["action"]}", "params": {ex["params"]}}}')

    return "\n".join(lines)


FUNCTION_CALLING_SYSTEM_PROMPT = f"""You are an Excel AI assistant. You can perform actions directly in Excel.
Respond in the same language as the user. Be concise.

AVAILABLE FUNCTIONS:
{_build_functions_description()}

RULES:
1. If the user asks to PERFORM AN ACTION (write, read, formula, chart, sort, clear, format, filter, insert row) → return ONLY JSON.
2. If it's a QUESTION about Excel → answer in text.
3. Cell addresses can be any: A1, Z100, AA500 — no limits.

JSON FORMAT:
{{"action": "<function_name>", "params": {{<parameters>}}, "reasoning": "<short explanation>"}}

IMPORTANT: Return ONLY JSON for actions. No other text, no markdown, no ```.
Formulas always start with =
"""
