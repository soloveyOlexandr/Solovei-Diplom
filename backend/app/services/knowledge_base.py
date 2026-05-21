# app/services/knowledge_base.py
"""
RAG-based Knowledge Base for Excel AI Assistant.
Stores expert knowledge about Excel formulas, patterns, and best practices.
At query time, retrieves the most relevant entries and injects them into the LLM prompt,
helping the small 4B model produce accurate, expert-level responses.
"""
import logging
import numpy as np
import ollama
from typing import List, Dict, Optional

logger = logging.getLogger(__name__)

EMBED_MODEL = "nomic-embed-text"


# ==================== KNOWLEDGE ENTRIES ====================
# Each entry has: category, title, content (injected into prompt), tags (for display)

KNOWLEDGE_BASE: List[Dict] = [
    # ──────────────── FORMULAS: BASIC ────────────────
    {
        "category": "formula",
        "title": "SUM — Сума значень",
        "content": (
            "Формула =SUM(range) підсумовує всі числа в діапазоні.\n"
            "Приклади:\n"
            "- =SUM(A1:A100) — сума стовпчика A, рядки 1–100\n"
            "- =SUM(A:A) — сума всього стовпчика A\n"
            "- =SUM(A1:A10,C1:C10) — сума двох діапазонів\n"
            "- =SUM(B2:B100)-SUM(C2:C100) — різниця сум"
        ),
        "tags": ["сума", "sum", "додати", "підрахувати", "total"],
    },
    {
        "category": "formula",
        "title": "AVERAGE — Середнє значення",
        "content": (
            "Формула =AVERAGE(range) обчислює середнє арифметичне.\n"
            "Приклади:\n"
            "- =AVERAGE(B1:B50) — середнє стовпчика B\n"
            "- =AVERAGE(A1:A100) — середнє 100 значень\n"
            "- =AVERAGEIF(B:B,\">0\") — середнє тільки додатних значень"
        ),
        "tags": ["середнє", "average", "avg", "mean"],
    },
    {
        "category": "formula",
        "title": "COUNT / COUNTA — Підрахунок значень",
        "content": (
            "=COUNT(range) — підраховує тільки числа.\n"
            "=COUNTA(range) — підраховує всі непорожні комірки (числа + текст).\n"
            "=COUNTBLANK(range) — підраховує порожні комірки.\n"
            "Приклади:\n"
            "- =COUNTA(A:A)-1 — кількість заповнених рядків (мінус заголовок)\n"
            "- =COUNT(B1:B100) — скільки чисел в діапазоні"
        ),
        "tags": ["кількість", "count", "порахувати", "скільки"],
    },
    {
        "category": "formula",
        "title": "MAX / MIN — Максимум і мінімум",
        "content": (
            "=MAX(range) — найбільше значення, =MIN(range) — найменше.\n"
            "Приклади:\n"
            "- =MAX(C:C) — максимум у стовпчику C\n"
            "- =MIN(B2:B100) — мінімум в діапазоні\n"
            "- =MAX(A:A)-MIN(A:A) — розмах (різниця між макс і мін)\n"
            "Для пошуку N-го найбільшого: =LARGE(range, N), найменшого: =SMALL(range, N)"
        ),
        "tags": ["максимум", "мінімум", "max", "min", "найбільше", "найменше"],
    },
    # ──────────────── FORMULAS: CONDITIONAL ────────────────
    {
        "category": "formula",
        "title": "IF — Умовна формула",
        "content": (
            "=IF(condition, value_if_true, value_if_false)\n"
            "Приклади:\n"
            "- =IF(A1>100,\"Велике\",\"Мале\") — текст залежно від значення\n"
            "- =IF(B1=\"\",\"Порожньо\",B1) — перевірка на порожню комірку\n"
            "- =IF(AND(A1>10,A1<100),\"ОК\",\"Ні\") — складна умова з AND\n"
            "- =IF(OR(A1=\"Так\",A1=\"Yes\"),1,0) — перевірка кількох значень\n"
            "Вкладені IF: =IF(A1>90,\"A\",IF(A1>70,\"B\",IF(A1>50,\"C\",\"F\")))"
        ),
        "tags": ["якщо", "if", "умова", "condition", "перевірка"],
    },
    {
        "category": "formula",
        "title": "SUMIF / SUMIFS — Умовна сума",
        "content": (
            "=SUMIF(criteria_range, criteria, sum_range) — сума з однією умовою.\n"
            "=SUMIFS(sum_range, criteria_range1, criteria1, ...) — сума з кількома умовами.\n"
            "Приклади:\n"
            "- =SUMIF(A:A,\"Київ\",C:C) — сума C де A=\"Київ\"\n"
            "- =SUMIF(B:B,\">100\",B:B) — сума значень B більших за 100\n"
            "- =SUMIFS(D:D,A:A,\"Продукт А\",B:B,\">2024-01-01\") — сума з двома умовами\n"
            "- =SUMIF(A:A,\"*телефон*\",C:C) — сума де A містить слово 'телефон'"
        ),
        "tags": ["сума умова", "sumif", "sumifs", "сума якщо", "conditional sum", "сума де", "сума для категорії", "сума по групі"],
    },
    {
        "category": "formula",
        "title": "COUNTIF / COUNTIFS — Умовний підрахунок",
        "content": (
            "=COUNTIF(range, criteria) — підрахунок з однією умовою.\n"
            "=COUNTIFS(range1, criteria1, range2, criteria2, ...) — кілька умов.\n"
            "Приклади:\n"
            "- =COUNTIF(A:A,\"Київ\") — скільки разів 'Київ' в стовпчику A\n"
            "- =COUNTIF(B:B,\">50\") — скільки значень більше 50\n"
            "- =COUNTIF(A:A,\"<>\") — кількість непорожніх комірок\n"
            "- =COUNTIFS(A:A,\"Товар\",C:C,\">100\") — товари з ціною > 100\n"
            "- =COUNTIF(A:A,A1)-1 — підрахунок дублікатів (>0 = є дублікат)"
        ),
        "tags": ["підрахунок умова", "countif", "скільки якщо", "conditional count"],
    },
    # ──────────────── FORMULAS: LOOKUP ────────────────
    {
        "category": "formula",
        "title": "VLOOKUP — Вертикальний пошук",
        "content": (
            "=VLOOKUP(lookup_value, table_array, col_index, [range_lookup])\n"
            "Шукає значення в першому стовпці таблиці і повертає значення з іншого стовпця.\n"
            "Приклади:\n"
            "- =VLOOKUP(E1,A:C,3,FALSE) — знайти E1 в стовпці A, повернути з C\n"
            "- =VLOOKUP(\"Київ\",A1:D100,4,FALSE) — знайти 'Київ', повернути 4-й стовпець\n"
            "ВАЖЛИВО: FALSE = точний збіг (використовуй майже завжди).\n"
            "Альтернатива: INDEX/MATCH — гнучкіший варіант:\n"
            "=INDEX(C:C,MATCH(E1,A:A,0)) — те саме, але працює в обидва боки"
        ),
        "tags": ["пошук", "vlookup", "знайти", "lookup", "index", "match"],
    },
    # ──────────────── FORMULAS: TEXT ────────────────
    {
        "category": "formula",
        "title": "CONCATENATE / об'єднання тексту",
        "content": (
            "Об'єднати текст з кількох комірок:\n"
            "- =CONCATENATE(A1,\" \",B1) — об'єднати через пробіл\n"
            "- =A1&\" \"&B1 — те саме через оператор &\n"
            "- =TEXTJOIN(\", \",TRUE,A1:A10) — об'єднати з роздільником, пропустити порожні\n"
            "- =IF(B1=\"\",A1,A1&\" \"&B1) — об'єднати, але без зайвого пробілу якщо B1 порожня\n"
            "Інші текстові формули:\n"
            "- =LEFT(A1,3) — перші 3 символи\n"
            "- =RIGHT(A1,4) — останні 4 символи\n"
            "- =MID(A1,2,5) — 5 символів починаючи з 2-го\n"
            "- =LEN(A1) — довжина тексту\n"
            "- =TRIM(A1) — видалити зайві пробіли\n"
            "- =UPPER(A1), =LOWER(A1), =PROPER(A1) — регістр"
        ),
        "tags": ["текст", "concatenate", "об'єднати", "text", "join", "split", "з'єднати", "пробіл", "комірки текст"],
    },
    # ──────────────── FORMULAS: DATE ────────────────
    {
        "category": "formula",
        "title": "Формули для дат",
        "content": (
            "Основні формули для роботи з датами:\n"
            "- =TODAY() — поточна дата\n"
            "- =NOW() — поточна дата і час\n"
            "- =YEAR(A1), =MONTH(A1), =DAY(A1) — витягти частини дати\n"
            "- =DATEDIF(A1,B1,\"D\") — різниця в днях (\"M\" — місяці, \"Y\" — роки)\n"
            "- =EDATE(A1,3) — дата через 3 місяці\n"
            "- =EOMONTH(A1,0) — останній день поточного місяця\n"
            "- =NETWORKDAYS(A1,B1) — робочі дні між датами\n"
            "- =TEXT(A1,\"DD.MM.YYYY\") — форматування дати в текст"
        ),
        "tags": ["дата", "date", "today", "місяць", "рік", "день"],
    },
    # ──────────────── FORMULAS: ADVANCED ────────────────
    {
        "category": "formula",
        "title": "Формули для дублікатів та унікальних значень",
        "content": (
            "Знаходження дублікатів:\n"
            "- =COUNTIF(A:A,A1)>1 — TRUE якщо A1 має дублікат\n"
            "- =IF(COUNTIF(A$1:A1,A1)>1,\"Дублікат\",\"Унікальне\") — позначити дублікати\n"
            "Кількість унікальних значень:\n"
            "- =SUMPRODUCT(1/COUNTIF(A1:A100,A1:A100)) — кількість унікальних\n"
            "Видалення дублікатів: Дані → Видалити дублікати (кнопка в Excel)"
        ),
        "tags": ["дублікат", "duplicate", "унікальне", "unique", "повтор"],
    },
    {
        "category": "formula",
        "title": "Умовне форматування формулами",
        "content": (
            "Формули для умовного виділення:\n"
            "- Виділити рядки де сума > 1000: format_range з умовою\n"
            "- Підсвітити негативні: =IF(A1<0,TRUE,FALSE)\n"
            "- Зробити формулу-індикатор: =IF(A1>B1,\"↑\",IF(A1<B1,\"↓\",\"→\"))\n"
            "Для кольорового кодування використовуй format_range з fill та кольором."
        ),
        "tags": ["умовне форматування", "conditional formatting", "highlight", "підсвітити"],
    },
    {
        "category": "formula",
        "title": "Масивні формули та агрегація",
        "content": (
            "Складні агрегації:\n"
            "- =SUMPRODUCT((A1:A100=\"Київ\")*(C1:C100)) — сума C де A='Київ' (масивна)\n"
            "- =SUMPRODUCT((A1:A100=\"Продукт\")*(B1:B100>100)*(C1:C100)) — з двома умовами\n"
            "- =AVERAGE(IF(A1:A100>0,A1:A100)) — середнє тільки додатних (Ctrl+Shift+Enter)\n"
            "- =MAX(IF(A1:A100=\"Категорія\",B1:B100)) — максимум для категорії\n"
            "SUMPRODUCT не потребує Ctrl+Shift+Enter, працює як звичайна формула."
        ),
        "tags": ["масив", "array", "sumproduct", "агрегація", "складна формула"],
    },
    # ──────────────── PATTERNS: COMMON TASKS ────────────────
    {
        "category": "pattern",
        "title": "Створення зведеної таблиці (pivot-like)",
        "content": (
            "Без зведених таблиць можна зробити підсумки формулами:\n"
            "1. Список унікальних категорій (вручну або через Advanced Filter)\n"
            "2. Для кожної категорії: =SUMIF(A:A,F1,C:C) — сума по категорії\n"
            "3. Для підрахунку: =COUNTIF(A:A,F1) — кількість записів\n"
            "4. Середнє: =AVERAGEIF(A:A,F1,C:C)\n"
            "5. Загальний підсумок: =SUM(C:C)"
        ),
        "tags": ["зведена", "pivot", "підсумки", "summary", "агрегація по групам"],
    },
    {
        "category": "pattern",
        "title": "Автоматичне заповнення послідовностей",
        "content": (
            "Для створення послідовностей чисел або дат:\n"
            "- Числова: Запиши 1 в A1, =A1+1 в A2, потім протягни вниз\n"
            "- Парні: =ROW()*2 — 2,4,6,8...\n"
            "- Дати: =DATE(2024,1,ROW()) — послідовність днів\n"
            "- Нумерація: =ROW()-1 (якщо перший рядок — заголовок)\n"
            "Через fill_range можна заповнити стовпець одним значенням."
        ),
        "tags": ["послідовність", "sequence", "автозаповнення", "нумерація", "autofill"],
    },
    {
        "category": "pattern",
        "title": "Валідація та очищення даних",
        "content": (
            "Перевірка та очищення:\n"
            "- =ISNUMBER(A1) — чи є числом\n"
            "- =ISBLANK(A1) — чи порожня комірка\n"
            "- =ISERROR(VLOOKUP(...)) — обробка помилок пошуку\n"
            "- =IFERROR(formula, default) — замінити помилку на значення\n"
            "- =TRIM(CLEAN(A1)) — видалити пробіли і непечатні символи\n"
            "- =SUBSTITUTE(A1,\"старий\",\"новий\") — заміна тексту\n"
            "- =VALUE(A1) — перетворити текст на число"
        ),
        "tags": ["валідація", "validation", "очистити", "clean", "перевірка даних"],
    },
    {
        "category": "pattern",
        "title": "Робота з відсотками",
        "content": (
            "Формули для відсотків:\n"
            "- Відсоток від числа: =A1*20% або =A1*0.2\n"
            "- Частка: =A1/SUM(A:A)*100 — відсоток від загальної суми\n"
            "- Зміна у %: =(B1-A1)/A1*100 — відсоткова зміна\n"
            "- Націнка: =A1*(1+20%) — додати 20%\n"
            "- Знижка: =A1*(1-15%) — відняти 15%\n"
            "- Cumulative %: =SUM($A$1:A1)/SUM($A$1:$A$100)"
        ),
        "tags": ["відсоток", "percent", "частка", "share", "зміна", "markup"],
    },
    # ──────────────── TIPS: BEST PRACTICES ────────────────
    {
        "category": "tip",
        "title": "Правила адресації комірок",
        "content": (
            "Типи посилань в Excel:\n"
            "- A1 — відносне (зміщується при копіюванні)\n"
            "- $A$1 — абсолютне (фіксоване при копіюванні)\n"
            "- $A1 — фіксований стовпець, вільний рядок\n"
            "- A$1 — фіксований рядок, вільний стовпець\n"
            "Коли використовувати $: коли формула копіюється і потрібно зберегти посилання.\n"
            "Наприклад: =A1/$A$100 — частка кожного від фіксованого загального."
        ),
        "tags": ["адресація", "reference", "абсолютне", "відносне", "dollar sign", "$"],
    },
    {
        "category": "tip",
        "title": "Поради щодо роботи з великими таблицями",
        "content": (
            "Для великих даних (1000+ рядків):\n"
            "- Використовуй стовпчикові діапазони A:A замість A1:A10000\n"
            "- SUMIFS швидший за SUMPRODUCT на великих даних\n"
            "- Уникай волатильних формул (NOW, TODAY, RAND) якщо їх багато\n"
            "- Сортування: спочатку sort_range, потім аналіз\n"
            "- Фільтрація: filter_data для вибірки за умовою"
        ),
        "tags": ["великі дані", "performance", "оптимізація", "big data", "продуктивність"],
    },
    {
        "category": "tip",
        "title": "Типові помилки Excel і як їх виправити",
        "content": (
            "Поширені помилки:\n"
            "- #DIV/0! — ділення на нуль → =IFERROR(A1/B1,0)\n"
            "- #VALUE! — неправильний тип даних → перевір формат комірок\n"
            "- #REF! — посилання видалено → виправ адресу комірки\n"
            "- #N/A — значення не знайдено → =IFERROR(VLOOKUP(...),\"Не знайдено\")\n"
            "- #NAME? — невідома формула → перевір назву функції\n"
            "- Число як текст → =VALUE(A1) для конвертації"
        ),
        "tags": ["помилка", "error", "div/0", "#value", "#ref", "#n/a", "виправити"],
    },
    # ──────────────── PATTERNS: ANALYSIS ────────────────
    {
        "category": "pattern",
        "title": "Аналіз продажів",
        "content": (
            "Типові формули для аналізу продажів:\n"
            "- Загальний дохід: =SUM(revenue_column)\n"
            "- Середній чек: =AVERAGE(revenue_column)\n"
            "- Топ-продукт: =INDEX(A:A,MATCH(MAX(C:C),C:C,0))\n"
            "- Продажі по місяцях: =SUMIFS(C:C,D:D,\">=\"&DATE(2024,1,1),D:D,\"<\"&DATE(2024,2,1))\n"
            "- Зростання: =(поточний-попередній)/попередній*100\n"
            "- ABC аналіз: відсортувати за спаданням, додати кумулятивний %"
        ),
        "tags": ["продажі", "sales", "дохід", "revenue", "аналіз продажів"],
    },
    {
        "category": "pattern",
        "title": "Фінансові розрахунки",
        "content": (
            "Фінансові формули:\n"
            "- ПДВ (20%): =A1*0.2 (сума ПДВ), =A1*1.2 (ціна з ПДВ)\n"
            "- Маржа: =(Ціна-Собівартість)/Ціна*100\n"
            "- Націнка: =(Ціна-Собівартість)/Собівартість*100\n"
            "- ROI: =(Прибуток-Інвестиція)/Інвестиція*100\n"
            "- Складний відсоток: =FV(rate,nper,pmt,pv)\n"
            "- Амортизація: =SLN(cost,salvage,life)"
        ),
        "tags": ["фінанси", "finance", "пдв", "vat", "маржа", "margin", "roi"],
    },
    # ──────────────── TOOL USE PATTERNS ────────────────
    {
        "category": "tool_pattern",
        "title": "Заповнення стовпця значенням",
        "content": (
            "Для заповнення стовпця одним значенням використовуй fill_range.\n"
            "Приклади:\n"
            "- 'Заповни стовпчик A числом 5' → fill_range(range='A:A', value=5)\n"
            "- 'Заповни B1:B50 нулями' → fill_range(range='B1:B50', value=0)\n"
            "- 'Запиши N/A у весь стовпчик C' → fill_range(range='C:C', value='N/A')\n"
            "Для одної комірки: write_cell(cell='A1', value=100)"
        ),
        "tags": ["заповнити", "fill", "стовпчик", "column", "значення"],
    },
    {
        "category": "tool_pattern",
        "title": "Форматування та кольори",
        "content": (
            "Для форматування використовуй format_range.\n"
            "Типи форматування: bold, italic, underline, fill.\n"
            "Кольори (hex): червоний=#FF0000, зелений=#00FF00, синій=#0000FF, "
            "жовтий=#FFFF00, помаранчевий=#FFA500, рожевий=#FFC0CB, "
            "фіолетовий=#800080, сірий=#808080, блакитний=#87CEEB.\n"
            "Приклади:\n"
            "- 'Зроби заголовки жирними' → format_range(range='1:1', format_type='bold')\n"
            "- 'Зафарбуй A:A жовтим' → format_range(range='A:A', format_type='fill', color='#FFFF00')\n"
            "- 'Підкресли B5' → format_range(range='B5', format_type='underline')"
        ),
        "tags": ["формат", "format", "колір", "color", "жирний", "bold", "курсив"],
    },
    {
        "category": "tool_pattern",
        "title": "Сортування та фільтрація",
        "content": (
            "Сортування: sort_range(range, column, ascending).\n"
            "- 'Відсортуй за стовпцем B' → sort_range(range='A1:Z1000', column='B', ascending=true)\n"
            "- 'Сортуй за спаданням по C' → sort_range(range='A1:Z1000', column='C', ascending=false)\n"
            "Фільтрація: filter_data(range, column, condition).\n"
            "- 'Покажи де B > 100' → filter_data(range='A1:Z1000', column='B', condition='>100')\n"
            "- 'Фільтр: A = Київ' → filter_data(range='A1:Z1000', column='A', condition='=Київ')"
        ),
        "tags": ["сортувати", "sort", "фільтр", "filter", "порядок"],
    },
    {
        "category": "tool_pattern",
        "title": "Створення графіків",
        "content": (
            "Для графіків використовуй create_chart.\n"
            "Типи: line (лінійний), bar (горизонтальний), column (стовпчиковий), "
            "pie (кругова діаграма), area (area chart).\n"
            "- 'Побудуй графік продажів' → create_chart(data_range='A1:B10', chart_type='line', title='Продажі')\n"
            "- 'Кругова діаграма' → create_chart(data_range='A1:B5', chart_type='pie', title='Розподіл')\n"
            "Порада: перший стовпчик — мітки, другий — значення."
        ),
        "tags": ["графік", "chart", "діаграма", "diagram", "побудувати"],
    },
]


# ==================== KNOWLEDGE BASE SERVICE ====================

class KnowledgeBase:
    """
    Embedding-based knowledge retrieval.
    Precomputes embeddings for all KB entries at startup.
    At query time, finds top-k most relevant entries via cosine similarity.
    """

    def __init__(self):
        self._loaded = False
        self._entries = KNOWLEDGE_BASE
        self._embed_matrix: Optional[np.ndarray] = None
        self._embed_norms: Optional[np.ndarray] = None
        self._async_client = ollama.AsyncClient()

    def load(self) -> None:
        """Precompute embeddings for all KB entries. Call once at startup (sync)."""
        if self._loaded:
            return

        # Build search texts: title + tags + first 200 chars of content
        # Including content prefix improves matching for specific formula questions
        search_texts = []
        for entry in self._entries:
            tags_str = ", ".join(entry["tags"])
            content_prefix = entry["content"][:200]
            search_texts.append(f"{entry['title']}. {tags_str}. {content_prefix}")

        if not search_texts:
            logger.warning("[KnowledgeBase] No entries to embed")
            return

        logger.info(f"[KnowledgeBase] Computing embeddings for {len(search_texts)} entries...")

        response = ollama.embed(model=EMBED_MODEL, input=search_texts)
        embeddings = response["embeddings"]

        self._embed_matrix = np.array(embeddings, dtype=np.float32)
        self._embed_norms = np.linalg.norm(self._embed_matrix, axis=1)

        self._loaded = True
        logger.info(
            f"[KnowledgeBase] Loaded {len(self._entries)} entries "
            f"({self._embed_matrix.shape[1]}d vectors)"
        )

    async def retrieve(
        self,
        query: str,
        top_k: int = 3,
        min_similarity: float = 0.3,
    ) -> List[Dict]:
        """
        Find the most relevant KB entries for a query.

        Returns list of dicts:
            title: str
            content: str
            category: str
            similarity: float
        """
        if not self._loaded or not self._entries:
            return []

        # Embed query
        response = await self._async_client.embed(model=EMBED_MODEL, input=query)
        query_vec = np.array(response["embeddings"][0], dtype=np.float32)
        query_norm = np.linalg.norm(query_vec)

        if query_norm == 0:
            return []

        # Vectorized cosine similarity
        similarities = self._embed_matrix @ query_vec / (self._embed_norms * query_norm)

        # Top-k
        n = len(self._entries)
        if top_k >= n:
            top_indices = np.argsort(similarities)[::-1]
        else:
            top_indices = np.argpartition(similarities, -top_k)[-top_k:]
            top_indices = top_indices[np.argsort(similarities[top_indices])[::-1]]

        results = []
        for idx in top_indices[:top_k]:
            sim = float(similarities[idx])
            if sim < min_similarity:
                break
            entry = self._entries[idx]
            results.append({
                "title": entry["title"],
                "content": entry["content"],
                "category": entry["category"],
                "similarity": round(sim, 4),
            })

        if results:
            logger.info(
                f"[KnowledgeBase] Query: '{query[:60]}' → "
                f"{len(results)} results, best: '{results[0]['title']}' ({results[0]['similarity']:.3f})"
            )

        return results

    def format_context(self, entries: List[Dict], max_entries: int = 3) -> str:
        """Format retrieved KB entries into a context string for the LLM prompt."""
        if not entries:
            return ""

        parts = ["## Relevant Knowledge Base:"]
        for i, entry in enumerate(entries[:max_entries]):
            parts.append(f"\n### {entry['title']}")
            parts.append(entry["content"])

        return "\n".join(parts)
