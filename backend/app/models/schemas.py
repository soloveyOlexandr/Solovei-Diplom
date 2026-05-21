# app/models/schemas.py
from pydantic import BaseModel, Field
from typing import List, Optional, Dict, Any

class TableData(BaseModel):
    headers: List[str]
    rows: List[List[Any]]
    sheet_name: Optional[str] = None

class ChatMessage(BaseModel):
    role: str = Field(..., pattern="^(user|assistant|system)$")
    content: str

class ChatRequest(BaseModel):
    query: str = Field(..., min_length=1)
    table_data: Optional[TableData] = None
    history: Optional[List[ChatMessage]] = []
    platform: Optional[str] = "desktop"

class ChatResponse(BaseModel):
    answer: str
    status: str = "success"
    tokens_used: Optional[int] = 0
    model_used: Optional[str] = None
    # ── Telemetry (self-learning logging; ігнорується старим фронтом) ──
    event_id: Optional[str] = None

class HealthResponse(BaseModel):
    status: str
    ollama_status: str
    available_models: List[str]
    version: str = "1.0.0"

class AnalysisRequest(BaseModel):
    table_data: TableData

class AnalysisResponse(BaseModel):
    summary: str
    insights: List[str]
    recommendations: List[str]
    statistics: Dict[str, Any]

class FormulaRequest(BaseModel):
    description: str
    table_data: Optional[TableData] = None

class FormulaResponse(BaseModel):
    formula: str
    explanation: str
    example: Optional[str] = None

#FUNCTION CALLING

class ExcelActionSchema(BaseModel):
    """Дія для виконання в Excel (від LLM)"""
    action: str
    params: Dict[str, Any]
    reasoning: Optional[str] = None

class SelectionData(BaseModel):
    """Інформація про поточне виділення в Excel"""
    address: str
    cell_count: Optional[int] = 1
    values: Optional[List[List[Any]]] = None

class ExecuteRequest(BaseModel):
    """Запит на виконання дії в Excel"""
    query: str = Field(..., min_length=1)
    table_data: Optional[TableData] = None
    selection: Optional[SelectionData] = None
    history: Optional[List[ChatMessage]] = []
    platform: Optional[str] = "desktop"
    # workbook_id — стабільний ідентифікатор відкритої книги; фронтенд
    # передає той самий ID, що використав для /api/workbook/index. Дозволяє
    # ReACT-агенту шукати по інших листах через search_workbook.
    workbook_id: Optional[str] = None

class ExecuteResponse(BaseModel):
    """Відповідь з дією або текстом"""
    answer: str
    status: str = "success"  # "success", "action_required", "error"
    tokens_used: Optional[int] = 0
    model_used: Optional[str] = None
    # ── Single action (backward-compat) ───────────────────────
    # Для простих запитів — одна дія. Старий фронт обробляє response.action.
    action: Optional[ExcelActionSchema] = None
    # ── Multi-action (composite) ─────────────────────────────
    # Для запитів типу «видали X і зафарбуй», «скопіюй і переформатуй» —
    # декілька дій у одному preview. Якщо actions заданий, frontend показує
    # список у preview-картці, виконує послідовно, збирає одну merged-undo.
    # actions[0] має збігатися з action (коли заданий action).
    actions: Optional[List[ExcelActionSchema]] = None
    # ── Preview + dry-run validation ─────────────────────────
    # requires_preview=True → фронтенд показує картку «пропоную виконати …»
    # і чекає кліку користувача; False → автовиконання (Tier-1 regex без warnings).
    requires_preview: bool = False
    # Попередження від dry-run валідатора: «діапазон поза межами таблиці»,
    # «запис у start_cell перезапише існуючі дані» і т.д.
    # У multi-action — префіксуються «(крок N) …».
    validation_warnings: List[str] = Field(default_factory=list)
    # ── Telemetry (self-learning logging; фронт передає назад у /api/log/feedback) ──
    event_id: Optional[str] = None
    # Хто прийняв рішення: "regex" (Tier-1) | "llm_tools" (Tier-2) | "llm_chat" (Tier-3)
    # | "composite" (multi-action). Null — не розмічено.
    tier: Optional[str] = None
    # Класифікатор naміру: "data_manipulation" | "formula" | "explanation" | "chat" | ...
    intent: Optional[str] = None
    # ── ReACT trace ──────────────────────────────────────────
    # Список кроків агентського циклу: думка → інструмент → спостереження.
    # Заповнюється тільки коли tier="react". Фронтенд показує це у
    # розкривному блоці «ReACT trace» в preview-картці — для прозорості
    # роботи агента та як ілюстрація для скріншотів/демонстрацій.
    # Кожен елемент: {iteration, kind, thought, tool, params, observation,
    #                  is_final, final_message, parse_error}
    # де kind ∈ {"thinking","action","final","error"}.
    react_trace: Optional[List[Dict[str, Any]]] = None


# Multi-sheet workbook RAG

class WorkbookSheet(BaseModel):
    """Compact representation of one sheet in the workbook for indexing.

    Frontend collects this for every sheet (active + inactive) via
    Excel.workbook.worksheets, посилає одним POST у /api/workbook/index.
    Backend будує embedding по `name + headers + sample_rows` і зберігає
    у WorkbookIndex для подальшого пошуку через ReACT-тулу `search_workbook`.
    """
    name: str
    headers: List[str] = Field(default_factory=list)
    # 3-5 рядків достатньо для семантичного контексту; більше — токени-вибух
    sample_rows: List[List[Any]] = Field(default_factory=list)
    bounds: str = ""
    row_count: int = 0
    col_count: int = 0


class WorkbookIndexRequest(BaseModel):
    """Frontend → backend: «проіндексуй усі мої листи»."""
    # workbook_id — UUID або hash, що видається фронтендом для одного
    # відкритого файлу. На rebuild — той самий ID; новий файл — новий ID.
    workbook_id: str = Field(..., min_length=1)
    sheets: List[WorkbookSheet] = Field(default_factory=list)


class WorkbookIndexResponse(BaseModel):
    workbook_id: str
    sheets_indexed: int
    skipped: int = 0
    status: str = "success"
    message: str = ""


class WorkbookSearchHit(BaseModel):
    """One search result returned by /api/workbook/search."""
    sheet_name: str
    score: float                # cosine similarity, 0..1
    headers: List[str] = Field(default_factory=list)
    row_count: int = 0
    bounds: str = ""
    snippet: str = ""


class WorkbookSearchRequest(BaseModel):
    workbook_id: str = Field(..., min_length=1)
    query: str = Field(..., min_length=1)
    top_k: int = 3


class WorkbookSearchResponse(BaseModel):
    workbook_id: str
    query: str
    hits: List[WorkbookSearchHit] = Field(default_factory=list)
    status: str = "success"

class FormulaApplyRequest(BaseModel):
    """Опис природною мовою → формула → автоматична вставка в комірку.

    Логіка: модель дивиться на контекст таблиці + активну клітинку, обирає
    правильну формулу (напр. AVERAGEIFS, SUMIFS), обирає target_cell, і
    повертається ExecuteResponse з дією apply_formula — фронтенд вже вміє її
    виконати через існуючий ACTION_HANDLERS['apply_formula'].
    """
    description: str = Field(..., min_length=1)
    table_data: Optional[TableData] = None
    selection: Optional[SelectionData] = None
    history: Optional[List[ChatMessage]] = []
    platform: Optional[str] = "desktop"

#DOCUMENT PROCESSING

class DocumentInfo(BaseModel):
    """Інформація про завантажений документ"""
    doc_id: str
    filename: str
    file_type: str
    size_bytes: int
    total_chars: int
    total_chunks: int
    is_small: bool  # True = full text fits in context, False = RAG mode
    uploaded_at: str

class UploadResponse(BaseModel):
    """Відповідь після завантаження документа"""
    status: str = "success"
    document: DocumentInfo
    message: str

class DocumentStatusResponse(BaseModel):
    """Поточний стан завантаженого документа"""
    has_document: bool
    document: Optional[DocumentInfo] = None

#TEACHER MODE

class AskRequest(BaseModel):
    """Запит у режимі 'Вчитель' — питання по Excel до RAG-документації."""
    query: str = Field(..., min_length=1)
    history: Optional[List[ChatMessage]] = []
    lang: Optional[str] = "uk"  # Пріоритетна мова відповіді ('uk' або 'en')
    think: Optional[bool] = False  # Увімкнути chain-of-thought моделі (повільніше, але глибше)

class TeacherSource(BaseModel):
    """Джерело з документації, на яке посилається відповідь."""
    title: str
    section: Optional[str] = ""
    url: Optional[str] = ""
    lang: Optional[str] = ""
    similarity: Optional[float] = 0.0

class AskResponse(BaseModel):
    """Відповідь у режимі 'Вчитель' з цитованими джерелами."""
    answer: str
    status: str = "success"
    tokens_used: Optional[int] = 0
    model_used: Optional[str] = None
    sources: List[TeacherSource] = []
    # ── Telemetry (self-learning logging) ──
    event_id: Optional[str] = None


# ==================== EVENT LOG / FEEDBACK ====================

class LogFeedbackRequest(BaseModel):
    """Фронт надсилає результат виконання/скасування/undo дії."""
    event_id: str = Field(..., min_length=1)
    outcome: str = Field(..., pattern="^(executed_ok|executed_fail|cancelled|undone|partial)$")
    exec_message: Optional[str] = None
    step_results: Optional[List[Dict[str, Any]]] = None
    extra: Optional[Dict[str, Any]] = None


class LogSettingsRequest(BaseModel):
    """UI-тумблер вмикання/вимикання телеметрії."""
    enabled: bool


class LogSettingsResponse(BaseModel):
    enabled: bool
    table_data_mode: str  # "redacted" | "full" (керується env, read-only з UI)
    retention_days: int