# app/main.py
from fastapi import FastAPI, HTTPException, Request, UploadFile, File
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
import httpx
import json
import ollama
import logging
from contextlib import asynccontextmanager

from app.config import settings
from app.models.schemas import (
    ChatRequest, ChatResponse,
    HealthResponse, AnalysisRequest, AnalysisResponse,
    FormulaRequest, FormulaResponse, FormulaApplyRequest,
    ExecuteRequest, ExecuteResponse,
    UploadResponse, DocumentStatusResponse,
    AskRequest, AskResponse,
    LogFeedbackRequest, LogSettingsRequest, LogSettingsResponse,
    WorkbookIndexRequest, WorkbookIndexResponse,
    WorkbookSearchRequest, WorkbookSearchResponse,
)
from app.models.excel_functions import EXCEL_FUNCTIONS
from app.services.ai_service import AIService
from app.services.document_store import DocumentStore
from app.services.docs_store import DocsStore
from app.services.file_parser import SUPPORTED_EXTENSIONS
from app.services.session_storage import SessionStorage
from app.services.snapshot_storage import SnapshotStorage
from app.services import event_logger
import time

# Налаштування логування
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# AI сервіс, сховища документів / документації, сесії
ai_service = AIService()
document_store = DocumentStore()
docs_store = DocsStore()
session_storage = SessionStorage()
snapshot_storage = SnapshotStorage()

# Прив'язуємо docs_store до ai_service, щоб /api/ask міг використати його
ai_service.docs_store = docs_store

@asynccontextmanager
async def lifespan(app: FastAPI):
    """Lifecycle events"""
    logger.info("Starting Excel AI Assistant API...")
    logger.info(f"Using model: {settings.OLLAMA_MODEL}")

    # Завантажуємо документацію Excel для teacher mode (повільно при першому старті)
    try:
        docs_store.load()
        stats = docs_store.stats()
        if stats["entries"]:
            logger.info(
                f"DocsStore ready: {stats['entries']} chunks, langs={stats['languages']}"
            )
        else:
            logger.warning(
                "DocsStore is empty — teacher mode will answer without RAG context. "
                "Run `python -m scripts.fetch_excel_docs` and `python -m scripts.build_docs_index` to populate."
            )
    except Exception as e:
        logger.error(f"DocsStore load failed: {e}")

    # Persistent HTTP client (reused across requests)
    app.state.http_client = httpx.AsyncClient(timeout=5.0)

    # Event logger (self-learning telemetry): одразу підрізаємо старі логи
    try:
        await event_logger.run_startup_cleanup()
        logger.info(
            f"EventLogger ready: enabled={event_logger.is_enabled()}, "
            f"retention={event_logger.RETENTION_DAYS}d"
        )
    except Exception as e:
        logger.warning(f"EventLogger startup cleanup failed: {e}")

    # Перевірка Ollama через HTTP
    try:
        response = await app.state.http_client.get(f"{settings.OLLAMA_HOST}/api/tags")
        if response.status_code == 200:
            models = response.json().get('models', [])
            logger.info(f"Ollama connection successful. Found {len(models)} models")
        else:
            logger.warning(f"Ollama responded with status {response.status_code}")
    except Exception as e:
        logger.warning(f"Ollama connection failed: {e}")

    yield

    await app.state.http_client.aclose()
    logger.info("Shutting down Excel AI Assistant API...")

# Створення FastAPI app
app = FastAPI(
    title="Excel AI Assistant API",
    description="Backend для інтелектуального асистента Excel",
    version="1.0.0",
    lifespan=lifespan
)

# CORS middleware
app.add_middleware(
    CORSMiddleware,
    allow_origins=settings.ALLOWED_ORIGINS,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Middleware для логування запитів
@app.middleware("http")
async def log_requests(request: Request, call_next):
    logger.info(f"{request.method} {request.url.path}")
    response = await call_next(request)
    logger.info(f"Status: {response.status_code}")
    return response

# ==================== ENDPOINTS ====================

@app.get("/")
async def root():
    """Root endpoint"""
    return {
        "message": "Excel AI Assistant API",
        "version": "1.0.0",
        "status": "running",
        "docs": "/docs"
    }

@app.get("/health", response_model=HealthResponse)
async def health_check():
    """Перевірка здоров'я сервісу"""
    try:
        client = app.state.http_client
        response = await client.get(f"{settings.OLLAMA_HOST}/api/tags")

        if response.status_code == 200:
            data = response.json()
            logger.info(f"Ollama response: {data}")

            # Витягуємо назви моделей
            models = [m['name'] for m in data.get('models', [])]

            if not models:
                return HealthResponse(
                    status="degraded",
                    ollama_status="connected but no models found",
                    available_models=[]
                )

            return HealthResponse(
                status="healthy",
                ollama_status="connected",
                available_models=models
            )
        else:
            raise Exception(f"HTTP {response.status_code}")
                
    except Exception as e:
        logger.error(f"Health check failed: {e}")
        import traceback
        logger.error(traceback.format_exc())
        
        return HealthResponse(
            status="degraded",
            ollama_status=f"error: {str(e)}",
            available_models=[]
        )

@app.post("/api/chat", response_model=ChatResponse)
async def chat(request: ChatRequest):
    """
    Основний endpoint для чату з AI
    
    - **query**: Питання користувача
    - **table_data**: Дані таблиці (опціонально)
    - **history**: Історія розмови (опціонально)
    - **platform**: Платформа (desktop/online)
    """
    try:
        logger.info(f"Chat request from {request.platform}: {request.query[:100]}")
        event_id = event_logger.new_event_id()
        t0 = time.perf_counter()
        response = await ai_service.chat(request)
        latency_ms = (time.perf_counter() - t0) * 1000.0
        response.event_id = event_id
        await event_logger.log_request(
            event_id=event_id,
            endpoint="/api/chat",
            query=request.query,
            table_data=request.table_data,
            platform=request.platform,
            history_len=len(request.history or []),
            tier="llm_chat",
            intent="chat",
            model=response.model_used,
            latency_ms=latency_ms,
            tokens_used=response.tokens_used,
            status=response.status,
            answer_preview=response.answer,
        )
        return response
    except Exception as e:
        logger.error(f"Chat error: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/api/chat/stream")
async def chat_stream(request: ChatRequest):
    """
    Streaming chat endpoint
    Повертає відповідь по частинах
    """
    try:
        async def generate():
            async for chunk in ai_service.chat_stream(request):
                yield f"data: {chunk}\n\n"
        
        return StreamingResponse(
            generate(),
            media_type="text/event-stream"
        )
    except Exception as e:
        logger.error(f"Stream error: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/api/analyze", response_model=AnalysisResponse)
async def analyze_table(request: AnalysisRequest):
    """
    Автоматичний аналіз таблиці
    
    Повертає:
    - Короткий опис даних
    - Ключові інсайти
    - Рекомендації
    - Статистику
    """
    try:
        logger.info(f"Analysis request for table: {request.table_data.sheet_name}")
        response = await ai_service.analyze_table(request.table_data)
        return response
    except Exception as e:
        logger.error(f"Analysis error: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/api/formula", response_model=FormulaResponse)
async def generate_formula(request: FormulaRequest):
    """
    Генерація Excel формули

    - **description**: Опис що має робити формула
    - **table_data**: Контекст таблиці (опціонально)
    """
    try:
        logger.info(f"Formula request: {request.description}")
        response = await ai_service.generate_formula(request)
        return response
    except Exception as e:
        logger.error(f"Formula generation error: {e}")
        raise HTTPException(status_code=500, detail=str(e))


@app.post("/api/formula/apply", response_model=ExecuteResponse)
async def apply_formula_nl(request: FormulaApplyRequest):
    """
    Природна мова → формула Excel → готова дія `apply_formula` для вставки.

    Відрізняється від `/api/formula` тим, що враховує активне виділення
    та повертає ExecuteResponse з action, яку фронтенд може виконати
    через існуючий ACTION_HANDLERS['apply_formula'] без додаткових кроків.

    - **description**: Що має робити формула (наприклад: «Порахуй середнє
      продажів за кожен місяць»)
    - **table_data**: Headers + rows поточної таблиці
    - **selection**: Активна клітинка/діапазон (куди за замовчуванням
      вставляти формулу)
    """
    try:
        logger.info(f"[FormulaApply] request: {request.description[:80]}")
        event_id = event_logger.new_event_id()
        t0 = time.perf_counter()
        response = await ai_service.apply_formula_from_nl(request)
        latency_ms = (time.perf_counter() - t0) * 1000.0
        response.event_id = event_id
        await event_logger.log_request(
            event_id=event_id,
            endpoint="/api/formula/apply",
            query=f"[Формула] {request.description}",
            table_data=request.table_data,
            selection=request.selection,
            platform=request.platform,
            history_len=len(request.history or []),
            tier=getattr(response, "tier", None) or "llm_tools",
            intent="formula",
            model=response.model_used,
            latency_ms=latency_ms,
            tokens_used=response.tokens_used,
            action=response.action,
            actions=response.actions,
            requires_preview=response.requires_preview,
            validation_warnings=response.validation_warnings,
            status=response.status,
            answer_preview=response.answer,
        )
        return response
    except Exception as e:
        logger.error(f"Formula/apply error: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/api/execute", response_model=ExecuteResponse)
async def execute_action(request: ExecuteRequest):
    """
    Function Calling endpoint.

    LLM аналізує запит і повертає:
    - JSON-дію для виконання в Excel (status='action_required')
    - Або текстову відповідь (status='success')
    """
    try:
        logger.info(f"Execute request from {request.platform}: {request.query[:100]}")
        event_id = event_logger.new_event_id()
        t0 = time.perf_counter()
        response = await ai_service.execute(request)
        latency_ms = (time.perf_counter() - t0) * 1000.0
        response.event_id = event_id
        await event_logger.log_request(
            event_id=event_id,
            endpoint="/api/execute",
            query=request.query,
            table_data=request.table_data,
            selection=request.selection,
            platform=request.platform,
            history_len=len(request.history or []),
            tier=getattr(response, "tier", None),
            intent=getattr(response, "intent", None),
            model=response.model_used,
            latency_ms=latency_ms,
            tokens_used=response.tokens_used,
            action=response.action,
            actions=response.actions,
            requires_preview=response.requires_preview,
            validation_warnings=response.validation_warnings,
            status=response.status,
            answer_preview=response.answer,
        )
        return response
    except Exception as e:
        logger.error(f"Execute error: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/functions")
async def list_functions():
    """Список доступних Excel функцій для function calling"""
    return {
        "functions": [
            {
                "name": f["name"],
                "description": f["description"],
                "parameters": f["parameters"],
                "required": f["required"]
            }
            for f in EXCEL_FUNCTIONS
        ]
    }

# Додаткові корисні endpoints

def _is_cloud_model(name: str) -> bool:
    """
    Визначити, чи є модель хмарною.
    Ollama Cloud moделі мають у тегу суфікс `-cloud` або `:cloud`:
      - `qwen3.5:397b-cloud`
      - `gpt-oss:120b-cloud`
      - `deepseek-v3.1:cloud`
    Локальні — зазвичай `qwen3.5:4b`, `llama3:8b` тощо.
    """
    if not name:
        return False
    lower = name.lower()
    # Перевіряємо частину після ":" (тег)
    if ":" in lower:
        tag = lower.split(":", 1)[1]
        if tag == "cloud" or tag.endswith("-cloud") or "-cloud" in tag:
            return True
    # Крайній випадок — модель без тегу, але з -cloud у імені
    return lower.endswith("-cloud")


@app.get("/api/models")
async def list_models():
    """Список доступних моделей + поточна активна модель.

    Кожна модель містить поле `is_cloud` — щоб UI міг показати, де вона
    виконується (на машині користувача чи в Ollama Cloud).
    """
    try:
        client = app.state.http_client
        response = await client.get(f"{settings.OLLAMA_HOST}/api/tags")

        if response.status_code == 200:
            data = response.json()
            return {
                "current": ai_service.model,
                "current_is_cloud": _is_cloud_model(ai_service.model),
                "default": settings.OLLAMA_MODEL,
                "models": [
                    {
                        "name": m['name'],
                        "size": m.get('size', 0),
                        "modified": m.get('modified_at', ''),
                        "is_cloud": _is_cloud_model(m.get('name', '')),
                    }
                    for m in data.get('models', [])
                ]
            }
        else:
            raise HTTPException(status_code=500, detail="Failed to fetch models")
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.post("/api/model")
async def set_model(payload: dict):
    """Змінити активну модель Ollama для chat/execute.

    Body: {"model": "qwen2.5:4b"}
    Відповідь містить `is_cloud`, щоб фронтенд показав відповідне повідомлення.
    """
    model_name = (payload or {}).get("model", "").strip()
    if not model_name:
        raise HTTPException(status_code=400, detail="model is required")

    # Перевірити, що така модель існує в Ollama
    try:
        client = app.state.http_client
        response = await client.get(f"{settings.OLLAMA_HOST}/api/tags")
        if response.status_code != 200:
            raise HTTPException(status_code=502, detail="Ollama unreachable")
        available = [m.get('name') for m in response.json().get('models', [])]
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=502, detail=f"Ollama error: {e}")

    if model_name not in available:
        raise HTTPException(
            status_code=404,
            detail=f"Model '{model_name}' not found. Available: {', '.join(available)}"
        )

    previous = ai_service.model
    ai_service.model = model_name
    is_cloud = _is_cloud_model(model_name)
    logger.info(
        f"Active model changed: {previous} -> {model_name} ({'cloud' if is_cloud else 'local'})"
    )
    return {
        "status": "success",
        "previous": previous,
        "current": model_name,
        "is_cloud": is_cloud,
    }

# ==================== WORKBOOK INDEX (multi-sheet RAG) ====================

@app.post("/api/workbook/index", response_model=WorkbookIndexResponse)
async def workbook_index(request: WorkbookIndexRequest):
    """
    Збудувати/перебудувати embedding-індекс для всіх листів workbook.

    Frontend збирає WorkbookSheet[] (name, headers, sample_rows, bounds)
    через Excel.workbook.worksheets і POST'ить сюди. Бекенд для кожного
    листа робить ОДНЕ embedding (nomic-embed-text) і тримає у пам'яті.

    Подальші запити «де я записав витрати?» проходять через ReACT-тулу
    `search_workbook(query)`, яка викликає WorkbookIndex.search() для
    топ-K листів.
    """
    if not request.sheets:
        return WorkbookIndexResponse(
            workbook_id=request.workbook_id,
            sheets_indexed=0,
            skipped=0,
            status="success",
            message="No sheets supplied",
        )
    indexed, skipped = await ai_service.workbook_index.index_workbook(
        request.workbook_id, request.sheets
    )
    return WorkbookIndexResponse(
        workbook_id=request.workbook_id,
        sheets_indexed=indexed,
        skipped=skipped,
        status="success",
        message=f"Indexed {indexed} sheets" + (f", skipped {skipped}" if skipped else ""),
    )


@app.post("/api/workbook/search", response_model=WorkbookSearchResponse)
async def workbook_search(request: WorkbookSearchRequest):
    """
    Пошуковий endpoint для UI (типу autocomplete у пошуку).
    ReACT йде через thinking-тулу — тут окремий REST-варіант для прямих
    клієнтських викликів.
    """
    hits = await ai_service.workbook_index.search(
        request.workbook_id, request.query, top_k=request.top_k
    )
    return WorkbookSearchResponse(
        workbook_id=request.workbook_id,
        query=request.query,
        hits=hits,
    )


@app.get("/api/workbook/status")
async def workbook_status(workbook_id: str):
    """Скільки листів проіндексовано для цього workbook_id."""
    return ai_service.workbook_index.status(workbook_id)


# ==================== DOCUMENT ENDPOINTS ====================

@app.post("/api/upload", response_model=UploadResponse)
async def upload_document(file: UploadFile = File(...)):
    """Завантажити документ для аналізу (PDF, DOCX, XLSX, CSV, TXT)."""
    if not file.filename:
        raise HTTPException(status_code=400, detail="Файл не має імені")

    ext = "." + file.filename.rsplit(".", 1)[-1].lower() if "." in file.filename else ""
    if ext not in SUPPORTED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=f"Непідтримуваний формат. Дозволені: {', '.join(SUPPORTED_EXTENSIONS.keys())}",
        )

    file_bytes = await file.read()
    max_bytes = settings.MAX_UPLOAD_SIZE_MB * 1024 * 1024
    if len(file_bytes) > max_bytes:
        raise HTTPException(
            status_code=400,
            detail=f"Файл перевищує ліміт {settings.MAX_UPLOAD_SIZE_MB} МБ",
        )

    try:
        doc_info = await document_store.upload(file_bytes, file.filename)
        # Передати посилання на document_store в ai_service
        ai_service.document_store = document_store
        return UploadResponse(
            status="success",
            document=doc_info,
            message=f"Документ '{file.filename}' завантажено успішно",
        )
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        logger.error(f"Upload error: {e}")
        raise HTTPException(status_code=500, detail="Помилка завантаження документа")


@app.get("/api/document", response_model=DocumentStatusResponse)
async def get_document_status():
    """Отримати інформацію про поточний завантажений документ."""
    doc = document_store.get_current()
    return DocumentStatusResponse(has_document=doc is not None, document=doc)


@app.delete("/api/document")
async def delete_document():
    """Видалити поточний документ."""
    if document_store.delete_current():
        ai_service.document_store = None
        return {"status": "success", "message": "Документ видалено"}
    raise HTTPException(status_code=404, detail="Немає завантаженого документа")


# ==================== SNAPSHOT ENDPOINTS ====================

@app.get("/api/snapshots")
async def list_snapshots():
    """Список збережених станів документа."""
    return {"snapshots": snapshot_storage.list_snapshots()}


@app.post("/api/snapshots")
async def save_snapshot(request: Request):
    """
    Зберегти стан документа.
    Body: {name, sheet_name, row_count, col_count, formulas, number_formats}
    """
    body = await request.json()
    name = body.get("name", "").strip()
    if not name:
        raise HTTPException(status_code=400, detail="Назва не може бути пустою")

    snap = snapshot_storage.save_snapshot(
        name=name,
        sheet_name=body.get("sheet_name", "Sheet1"),
        row_count=body.get("row_count", 0),
        col_count=body.get("col_count", 0),
        formulas=body.get("formulas", []),
        number_formats=body.get("number_formats", []),
        cell_styles=body.get("cell_styles"),
    )
    return snap


@app.get("/api/snapshots/{snapshot_id}")
async def get_snapshot(snapshot_id: str):
    """Отримати повний знімок (з даними) для відновлення."""
    snap = snapshot_storage.get_snapshot(snapshot_id)
    if not snap:
        raise HTTPException(status_code=404, detail="Знімок не знайдено")
    return snap


@app.delete("/api/snapshots/{snapshot_id}")
async def delete_snapshot(snapshot_id: str):
    """Видалити знімок."""
    if not snapshot_storage.delete_snapshot(snapshot_id):
        raise HTTPException(status_code=404, detail="Знімок не знайдено")
    return {"status": "ok"}


# ==================== SESSION ENDPOINTS ====================

@app.get("/api/sessions")
async def list_sessions():
    """Список всіх сесій (останні 50)."""
    return {"sessions": session_storage.list_sessions()}


@app.post("/api/sessions")
async def create_session():
    """Створити нову сесію."""
    session = session_storage.create_session()
    return session


@app.get("/api/sessions/{session_id}")
async def get_session(session_id: str):
    """Отримати сесію з повідомленнями."""
    session = session_storage.get_session(session_id)
    if not session:
        raise HTTPException(status_code=404, detail="Сесію не знайдено")
    return session


@app.put("/api/sessions/{session_id}")
async def rename_session(session_id: str, request: Request):
    """Перейменувати сесію. Body: {"name": "..."}"""
    body = await request.json()
    name = body.get("name", "").strip()
    if not name:
        raise HTTPException(status_code=400, detail="Назва не може бути пустою")
    if not session_storage.rename_session(session_id, name):
        raise HTTPException(status_code=404, detail="Сесію не знайдено")
    return {"status": "ok"}


@app.delete("/api/sessions/{session_id}")
async def delete_session(session_id: str):
    """Видалити сесію."""
    if not session_storage.delete_session(session_id):
        raise HTTPException(status_code=404, detail="Сесію не знайдено")
    return {"status": "ok"}


@app.post("/api/sessions/{session_id}/messages")
async def add_session_messages(session_id: str, request: Request):
    """
    Додати повідомлення до сесії.
    Body: {"messages": [{"role": "user", "content": "..."}, ...]}
    """
    body = await request.json()
    messages = body.get("messages", [])
    if not messages:
        raise HTTPException(status_code=400, detail="Немає повідомлень")
    if not session_storage.add_messages(session_id, messages):
        raise HTTPException(status_code=404, detail="Сесію не знайдено")
    # Return updated session name (might have been auto-renamed)
    session = session_storage.get_session(session_id)
    return {"status": "ok", "name": session["name"] if session else ""}


@app.get("/api/knowledge")
async def knowledge_search(q: str = ""):
    """
    Пошук у базі знань. Якщо q не вказано — повертає перелік усіх категорій.
    Якщо q вказано — повертає найрелевантніші записи.
    """
    kb = ai_service.knowledge_base
    if not q:
        # Return summary of KB categories
        categories = {}
        for entry in kb._entries:
            cat = entry["category"]
            categories.setdefault(cat, []).append(entry["title"])
        return {"categories": categories, "total_entries": len(kb._entries)}

    entries = await kb.retrieve(q, top_k=5, min_similarity=0.2)
    return {"query": q, "results": entries}


@app.get("/api/stats")
async def get_stats():
    """Статистика використання"""
    return {
        "total_requests": 0,
        "uptime": "N/A",
        "model": settings.OLLAMA_MODEL
    }

# ==================== TEACHER MODE (Excel advisor) ====================

@app.post("/api/ask", response_model=AskResponse)
async def ask_teacher(request: AskRequest):
    """
    Teacher mode: питання по Excel з RAG-контекстом із офіційної документації.
    Не викликає Excel-інструменти — лише пояснює та радить.
    """
    try:
        logger.info(f"Teacher ask: {request.query[:100]}")
        event_id = event_logger.new_event_id()
        t0 = time.perf_counter()
        response = await ai_service.teacher_ask(request)
        latency_ms = (time.perf_counter() - t0) * 1000.0
        response.event_id = event_id
        await event_logger.log_request(
            event_id=event_id,
            endpoint="/api/ask",
            query=request.query,
            history_len=len(request.history or []),
            tier="teacher_rag",
            intent="explanation",
            model=response.model_used,
            latency_ms=latency_ms,
            tokens_used=response.tokens_used,
            status=response.status,
            answer_preview=response.answer,
            extra={"lang": request.lang, "think": request.think, "sources_count": len(response.sources or [])},
        )
        return response
    except Exception as e:
        logger.error(f"Teacher ask error: {e}")
        raise HTTPException(status_code=500, detail=str(e))


@app.post("/api/ask/stream")
async def ask_teacher_stream(request: AskRequest):
    """
    Teacher mode у форматі Server-Sent Events. Frontend бачить відповідь
    по мірі генерації → perceived time ~1-2 сек замість 1-2 хв.

    Формат подій (кожна — один рядок `data: <json>\\n\\n`):
        {"type": "sources", "sources": [...]}
        {"type": "delta", "content": "..."}     (0..N разів)
        {"type": "done", "tokens_used": N, "model_used": "..."}
        {"type": "error", "message": "..."}
    """
    async def event_generator():
        try:
            async for event in ai_service.teacher_ask_stream(request):
                yield f"data: {json.dumps(event, ensure_ascii=False)}\n\n"
        except Exception as e:
            logger.error(f"Teacher stream error: {e}")
            yield f"data: {json.dumps({'type': 'error', 'message': str(e)})}\n\n"

    return StreamingResponse(
        event_generator(),
        media_type="text/event-stream",
        headers={
            "Cache-Control": "no-cache",
            "Connection": "keep-alive",
            "X-Accel-Buffering": "no",  # вимикає proxy-буферизацію
        },
    )


@app.get("/api/docs/stats")
async def docs_stats():
    """Статистика сховища документації (для діагностики teacher mode)."""
    return docs_store.stats()


@app.get("/api/docs/search")
async def docs_search(q: str, top_k: int = 5):
    """Пошук у документації (для діагностики — показує, що знайде RAG)."""
    if not q:
        raise HTTPException(status_code=400, detail="q is required")
    results = await docs_store.retrieve(q, top_k=top_k, min_similarity=0.2)
    return {"query": q, "results": results}

# ==================== EVENT LOG / SELF-LEARNING ====================

@app.post("/api/log/feedback")
async def log_feedback(request: LogFeedbackRequest):
    """
    Фронтенд повідомляє результат виконання дії:
      - executed_ok    — користувач підтвердив і Excel-дія пройшла успішно
      - executed_fail  — підтвердив, але executeExcelAction повернув помилку
      - cancelled      — користувач натиснув «Скасувати» у preview
      - undone         — після успішного виконання юзер натиснув «Відмінити»
      - partial        — multi-action pipeline зупинився посередині
    Ключ `event_id` веде до `request`-події, записаної у /api/execute, /api/chat тощо.
    """
    try:
        await event_logger.log_feedback(
            event_id=request.event_id,
            outcome=request.outcome,
            exec_message=request.exec_message,
            step_results=request.step_results,
            extra=request.extra,
        )
        return {"status": "ok"}
    except Exception as e:
        logger.warning(f"[log/feedback] {e}")
        # Не ламаємо UI через fail логування
        return {"status": "ok", "warning": str(e)}


@app.get("/api/log/settings", response_model=LogSettingsResponse)
async def get_log_settings():
    """Прочитати стан UI-тумблера телеметрії."""
    s = event_logger.load_settings()
    return LogSettingsResponse(
        enabled=bool(s.get("enabled", True)),
        table_data_mode=s.get("table_data_mode", "redacted"),
        retention_days=event_logger.RETENTION_DAYS,
    )


@app.put("/api/log/settings", response_model=LogSettingsResponse)
async def set_log_settings(request: LogSettingsRequest):
    """Увімкнути/вимкнути телеметрію. table_data_mode керується env, не UI."""
    event_logger.save_settings({"enabled": request.enabled})
    s = event_logger.load_settings()
    logger.info(f"[log] telemetry enabled={s['enabled']}")
    return LogSettingsResponse(
        enabled=bool(s.get("enabled", True)),
        table_data_mode=s.get("table_data_mode", "redacted"),
        retention_days=event_logger.RETENTION_DAYS,
    )


@app.get("/api/log/stats")
async def log_stats():
    """Інформація про файли логів (діагностика)."""
    return event_logger.get_stats()


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(
        "app.main:app",
        host=settings.API_HOST,
        port=settings.API_PORT,
        reload=settings.API_RELOAD
    )