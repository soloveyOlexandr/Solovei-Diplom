# app/services/ai_service.py
import asyncio
import json
import re
import ollama
import logging
from typing import List, Dict, Optional, AsyncIterator
from app.models.schemas import (
    ChatRequest, ChatResponse,
    AnalysisResponse, FormulaResponse,
    FormulaRequest, FormulaApplyRequest,
    ExecuteRequest, ExecuteResponse,
    ExcelActionSchema,
    TableData, ChatMessage,
    AskRequest, AskResponse, TeacherSource,
)
from app.models.excel_functions import (
    EXCEL_FUNCTIONS,
    FUNCTION_CALLING_SYSTEM_PROMPT,
    NATIVE_TOOL_SYSTEM_PROMPT,
    OLLAMA_TOOLS,
    AVAILABLE_FUNCTION_NAMES,
    ExcelAction
)
from app.utils.excel_utils import ExcelDataProcessor
from app.services.query_normalizer import QueryNormalizer
from app.services.intent_classifier import IntentClassifier
from app.services.table_context import TableContextBuilder
from app.services.parameter_extractor import extract_parameters
from app.services.knowledge_base import KnowledgeBase
from app.services.action_validator import validate_action
from app.services.react_executor import (
    ReactExecutor,
    is_react_candidate as _is_react_candidate,
)
from app.services.workbook_index import WorkbookIndex
from app.config import settings

logger = logging.getLogger(__name__)


def _strip_think_chunks(buf: str, in_think: bool):
    """
    Стрімінг-фільтр для `<think>...</think>` блоків Qwen3.

    Ідея: текст приходить маленькими чанками з Ollama, і тег може бути
    розбитий на межі (наприклад, один чанк закінчується на `<th`, наступний
    починає з `ink>...`). Тому якщо в хвості буфера є `<`, який може бути
    префіксом `<think>` / `</think>` — тримаємо його в tail до наступного
    виклику, замість того щоб випустити як звичайний текст.

    Повертає (out, think_out, tail, in_think):
        out       — безпечний для показу користувачу текст (поза <think>)
        think_out — текст ВСЕРЕДИНІ <think>...</think> (для UI, якщо треба
                   показати «думки» моделі); якщо не потрібно — ігнорується
        tail      — залишок, який треба додати на початку наступного виклику
        in_think  — чи всередині думального блоку на кінець обробки
    """
    out_parts = []
    think_parts = []
    i = 0
    while i < len(buf):
        if not in_think:
            idx = buf.find("<think>", i)
            if idx != -1:
                out_parts.append(buf[i:idx])
                i = idx + len("<think>")
                in_think = True
                continue
            # Немає повного <think>, але, можливо, хвіст — його префікс
            lt = buf.rfind("<", i)
            if lt != -1 and "<think>".startswith(buf[lt:]):
                out_parts.append(buf[i:lt])
                i = lt
                break
            out_parts.append(buf[i:])
            i = len(buf)
            break
        else:
            idx = buf.find("</think>", i)
            if idx != -1:
                think_parts.append(buf[i:idx])
                i = idx + len("</think>")
                in_think = False
                continue
            # Всередині think; хвіст з `<` може бути префіксом </think>
            lt = buf.rfind("<", i)
            if lt != -1 and "</think>".startswith(buf[lt:]):
                think_parts.append(buf[i:lt])
                i = lt
                break
            think_parts.append(buf[i:])
            i = len(buf)
            break

    return "".join(out_parts), "".join(think_parts), buf[i:], in_think


# Confidence thresholds for embedding classifier
CONFIDENCE_TIER1 = 0.50  # Tier 1: regex-only (no LLM) — action + params extracted directly
CONFIDENCE_REWRITE = 0.35  # Below TIER1 but above this → try rewrite before Tier 2
# Якщо aggregated_score нижче цього числа І жоден keyword-override не форснув
# конкретну дію — не пускаємо у Tier 2 (щоб LLM не галюцинував параметри типу J:J).
# Замість Tier 2 йде plain chat: модель просто відповідає текстом.
CONFIDENCE_FLOOR = 0.40


def _classify_ollama_error(exc: Exception):
    """
    Розпізнати тип помилки від Ollama AsyncClient і повернути
    (kind, user_message_uk, user_message_en).

    kind ∈ {
      "subscription"  — 403, потрібна підписка для cloud-моделі
      "model_missing" — 404, модель не знайдена локально
      "auth"          — 401, проблема з API key
      "rate_limit"    — 429
      "timeout"       — мережевий таймаут / connection refused
      "unknown"       — інше
    }

    Повідомлення user-friendly, БЕЗ stack trace, з конкретною інструкцією
    як зарезолвити проблему.
    """
    msg = str(exc).lower()
    full = str(exc)

    # 403 + subscription/upgrade — Ollama Cloud paid model
    if ("403" in full or "forbidden" in msg) and (
        "subscription" in msg or "upgrade" in msg
    ):
        uk = (
            "❌ Обрана модель потребує платної підписки Ollama Cloud.\n\n"
            "**Що зробити:**\n"
            "1. Або оформіть підписку: https://ollama.com/upgrade\n"
            "2. Або переключіться на локальну/безкоштовну модель — у "
            "`backend/.env` змініть змінну `OLLAMA_MODEL`, наприклад:\n"
            "   - `OLLAMA_MODEL=qwen3:4b` (локальна, швидка)\n"
            "   - `OLLAMA_MODEL=llama3.2:3b` (локальна, маленька)\n"
            "   - `OLLAMA_MODEL=gpt-oss:20b` (відкрита cloud-модель без підписки)\n\n"
            "Перезапустіть бекенд після зміни."
        )
        en = (
            "❌ The selected model requires a paid Ollama Cloud subscription.\n\n"
            "**What to do:**\n"
            "1. Subscribe at https://ollama.com/upgrade, OR\n"
            "2. Switch to a local / free model — in `backend/.env`, set "
            "`OLLAMA_MODEL` to e.g.:\n"
            "   - `OLLAMA_MODEL=qwen3:4b` (local, fast)\n"
            "   - `OLLAMA_MODEL=llama3.2:3b` (local, small)\n"
            "   - `OLLAMA_MODEL=gpt-oss:20b` (free cloud)\n\n"
            "Restart the backend after the change."
        )
        return ("subscription", uk, en)

    # 404 / model not found
    if "404" in full or "model" in msg and ("not found" in msg or "pulling" in msg):
        uk = (
            "❌ Обрана модель не знайдена.\n\n"
            "Завантажте її командою `ollama pull <model-name>` "
            "у терміналі, потім перезапустіть бекенд."
        )
        en = (
            "❌ The selected model was not found.\n\n"
            "Pull it via `ollama pull <model-name>` in the terminal, "
            "then restart the backend."
        )
        return ("model_missing", uk, en)

    # 401 / auth
    if "401" in full or "unauthorized" in msg or "api key" in msg:
        uk = (
            "❌ Помилка автентифікації Ollama.\n\n"
            "Перевірте налаштування `ollama signin` або API key."
        )
        en = (
            "❌ Ollama authentication error.\n\n"
            "Check `ollama signin` or your API key."
        )
        return ("auth", uk, en)

    # 429 / rate limit
    if "429" in full or "rate limit" in msg or "too many requests" in msg:
        uk = (
            "❌ Перевищено ліміт запитів до Ollama Cloud.\n\n"
            "Зачекайте хвилину і спробуйте знову, або переключіться на "
            "локальну модель."
        )
        en = (
            "❌ Ollama Cloud rate limit exceeded.\n\n"
            "Wait a minute and try again, or switch to a local model."
        )
        return ("rate_limit", uk, en)

    # Connection / timeout
    if (
        "connection" in msg or "timeout" in msg or "refused" in msg
        or "could not connect" in msg
    ):
        uk = (
            "❌ Не вдалося підключитися до Ollama.\n\n"
            "Перевірте, що Ollama запущена (`ollama serve`) і доступна на "
            f"`{settings.OLLAMA_HOST}`."
        )
        en = (
            "❌ Could not connect to Ollama.\n\n"
            "Make sure Ollama is running (`ollama serve`) and reachable "
            f"at `{settings.OLLAMA_HOST}`."
        )
        return ("timeout", uk, en)

    # Generic
    return ("unknown", f"❌ Помилка: {str(exc)[:200]}", f"❌ Error: {str(exc)[:200]}")


def _detect_lang(text: str) -> str:
    """Rough language detector: 'uk' (default) or 'en'.

    Counts Cyrillic vs Latin letters in the query. Returns 'en' only when
    there are NO Cyrillic letters AND at least 3 Latin letters. Everything
    else (mixed, all-cyrillic, numbers-only) defaults to 'uk' — це безпечно,
    бо весь інтерфейс і більшість запитів українські.
    """
    if not text:
        return "uk"
    cyr = 0
    lat = 0
    for ch in text:
        o = ord(ch)
        if 0x0400 <= o <= 0x04FF or 0x0500 <= o <= 0x052F:
            cyr += 1
        elif (0x0041 <= o <= 0x005A) or (0x0061 <= o <= 0x007A):
            lat += 1
    if cyr == 0 and lat >= 3:
        return "en"
    return "uk"


class AIService:
    """Сервіс для роботи з AI моделлю"""

    def __init__(self):
        self.model = settings.OLLAMA_MODEL
        self.max_context = settings.MAX_CONTEXT_TOKENS
        self.client = ollama.AsyncClient()
        self.normalizer = QueryNormalizer(use_llm_rewriter=settings.QUERY_NORMALIZER_LLM)
        self.classifier = IntentClassifier()
        self.knowledge_base = KnowledgeBase()
        self.document_store = None  # Встановлюється з main.py після upload
        self.docs_store = None      # Встановлюється з main.py для teacher mode
        # ReACT executor for multi-step / generative requests. Shares the same
        # Ollama client + model — no extra resources. Activation gated by
        # settings.REACT_ENABLED + is_react_candidate(query) heuristic.
        self.react = ReactExecutor(self.client, self.model)
        # Multi-sheet workbook RAG index. Shared with the FastAPI endpoints
        # (/api/workbook/index, /api/workbook/search) and exposed to ReACT
        # as the `search_workbook` thinking tool. In-memory; a single
        # WorkbookIndex instance lives for the FastAPI process lifetime.
        self.workbook_index = WorkbookIndex(self.client)
        try:
            self.classifier.load()
        except Exception as e:
            logger.error(f"Failed to load IntentClassifier: {e}")
        try:
            self.knowledge_base.load()
        except Exception as e:
            logger.error(f"Failed to load KnowledgeBase: {e}")
    
    async def chat(self, request: ChatRequest) -> ChatResponse:
        """Основний метод чату"""
        try:
            logger.info(f"Processing chat request: {request.query[:50]}...")

            # Підготовка повідомлень з KB контекстом
            messages = await self._prepare_messages_with_kb(request)

            # Виклик Ollama (thinking disabled for speed)
            response = await self.client.chat(
                model=self.model,
                messages=messages,
                think=False,
                options={
                    'temperature': 0.7,
                    'num_ctx': self.max_context,
                    'num_predict': 1024,
                }
            )

            raw_answer = response['message']['content']
            # Clean any residual think blocks
            answer = re.sub(r'<think>.*?</think>', '', raw_answer, flags=re.DOTALL).strip()
            answer = re.sub(r'<think>.*$', '', answer, flags=re.DOTALL).strip()
            answer = answer or raw_answer
            tokens_used = response.get('eval_count', 0)
            
            logger.info(f"Response generated: {len(answer)} chars, {tokens_used} tokens")
            
            return ChatResponse(
                answer=answer,
                status="success",
                tokens_used=tokens_used,
                model_used=self.model
            )
            
        except Exception as e:
            logger.error(f"Chat error: {e}")
            return ChatResponse(
                answer=f"Вибачте, сталася помилка: {str(e)}",
                status="error",
                tokens_used=0
            )
    
    async def chat_stream(self, request: ChatRequest) -> AsyncIterator[str]:
        """Streaming відповідь"""
        try:
            messages = self._prepare_messages(request)

            stream = await self.client.chat(
                model=self.model,
                messages=messages,
                stream=True,
                options={'temperature': 0.7}
            )

            async for chunk in stream:
                if chunk.get('message'):
                    content = chunk['message'].get('content', '')
                    if content:
                        yield content

        except Exception as e:
            logger.error(f"Stream error: {e}")
            yield f"Помилка: {str(e)}"
    
    async def analyze_table(self, table_data: TableData) -> AnalysisResponse:
        """Автоматичний аналіз таблиці"""
        try:
            # Підготовка контексту
            context = ExcelDataProcessor.format_table_context(table_data)
            
            # Промпт для аналізу
            prompt = f"""Проаналізуй цю Excel таблицю:

{context}

Надай відповідь у такому форматі:

SUMMARY:
[Короткий опис даних в 2-3 реченнях]

INSIGHTS:
- [Інсайт 1]
- [Інсайт 2]
- [Інсайт 3]

RECOMMENDATIONS:
- [Рекомендація 1]
- [Рекомендація 2]

Відповідай українською мовою."""
            
            response = await self.client.chat(
                model=self.model,
                messages=[{'role': 'user', 'content': prompt}]
            )
            
            answer = response['message']['content']
            
            # Парсинг відповіді
            summary, insights, recommendations = self._parse_analysis(answer)
            
            # Статистика
            stats = ExcelDataProcessor.get_table_statistics(table_data)
            
            return AnalysisResponse(
                summary=summary,
                insights=insights,
                recommendations=recommendations,
                statistics=stats
            )
            
        except Exception as e:
            logger.error(f"Analysis error: {e}")
            return AnalysisResponse(
                summary=f"Помилка аналізу: {str(e)}",
                insights=[],
                recommendations=[],
                statistics={}
            )
    
    async def generate_formula(self, request: FormulaRequest) -> FormulaResponse:
        """Генерація Excel формули"""
        try:
            # Контекст якщо є таблиця
            context = ""
            if request.table_data:
                context = ExcelDataProcessor.format_table_context(request.table_data)
            
            prompt = f"""Ти - експерт Excel формул. Згенеруй формулу для:

{request.description}

{f"Контекст таблиці:\n{context}" if context else ""}

Надай відповідь у форматі:

FORMULA:
[Excel формула, що починається з =]

EXPLANATION:
[Детальне пояснення як працює формула]

EXAMPLE:
[Конкретний приклад використання]

Важливо:
- Формула має бути коректною для Excel
- Використовуй українські назви функцій якщо є (СУМА замість SUM)
- Поясни кожен параметр формули"""
            
            response = await self.client.chat(
                model=self.model,
                messages=[{
                    'role': 'system',
                    'content': 'Ти - експерт Excel формул. Генеруй тільки робочі формули.'
                }, {
                    'role': 'user',
                    'content': prompt
                }]
            )
            
            answer = response['message']['content']
            
            # Парсинг формули
            formula, explanation, example = self._parse_formula(answer)
            
            return FormulaResponse(
                formula=formula,
                explanation=explanation,
                example=example
            )
            
        except Exception as e:
            logger.error(f"Formula generation error: {e}")
            return FormulaResponse(
                formula="",
                explanation=f"Помилка: {str(e)}",
                example=""
            )

    # Regex для валідації A1-reference (cell або range). Підтримує листи: "Sheet1!A1", "'My Sheet'!B2".
    _CELL_REF_RE = re.compile(
        r"^(?:'[^']+'!|[A-Za-z_][A-Za-z0-9_]*!)?\$?[A-Z]{1,3}\$?[1-9][0-9]*(?::\$?[A-Z]{1,3}\$?[1-9][0-9]*)?$"
    )

    async def apply_formula_from_nl(self, request: FormulaApplyRequest) -> ExecuteResponse:
        """
        Природна мова → формула Excel → дія apply_formula, готова до виконання.

        Відрізняється від `generate_formula`:
          - враховує активне виділення (куди вставляти)
          - повертає ExecuteResponse з action=apply_formula (готово для фронта)
          - використовує JSON-вихід замість довільного тексту
        """
        description = (request.description or "").strip()
        if not description:
            return ExecuteResponse(
                answer="Порожній опис формули.",
                status="error",
                action=None,
            )

        # 1) Контекст таблиці + selection — детальніший, ніж у generate_formula,
        # бо модель має вибрати правильні діапазони й target cell
        table_ctx = ""
        try:
            table_ctx = TableContextBuilder.build(request.table_data, request.selection)
        except Exception as e:
            logger.warning(f"[FormulaApply] table_context build failed: {e}")

        selection_hint = ""
        if request.selection and request.selection.address:
            selection_hint = (
                f"Активна клітинка користувача: {request.selection.address}. "
                "Якщо природно — вставляй формулу саме туди. Інакше обери логічне місце "
                "(наприклад, у першій порожній клітинці під колонкою даних).\n"
            )

        # 2) Системний промпт — строго JSON, англомовні назви функцій.
        # Package 2a: на початку додаємо one-liner з межами таблиці, щоб
        # модель не генерувала, напр., "=SUM(H2:H100)" на таблиці до колонки E.
        bounds_hint = TableContextBuilder.bounds_hint(request.table_data)
        rules = [
            "1. Завжди відповідай ЛИШЕ валідним JSON, без markdown-обгортки.",
            "2. Формат: {\"formula\": \"=...\", \"target_cell\": \"<A1-адреса>\", "
            "\"explanation\": \"<коротке пояснення українською>\"}.",
            "3. Формула МУСИТЬ починатися з '=' і використовувати АНГЛІЙСЬКІ назви функцій "
            "(SUM, AVERAGE, AVERAGEIFS, SUMIFS, COUNTIFS, VLOOKUP, XLOOKUP, INDEX, MATCH). "
            "Excel автоматично локалізує їх для користувача.",
            "4. target_cell — це одна A1-адреса (напр. 'B12') або діапазон для масив-формули "
            "(напр. 'E2:E10'). НЕ використовуй адреси на інших аркушах, якщо користувач не вказав.",
            "5. Якщо для запиту потрібні діапазони колонок — використовуй точні межі даних "
            "з наданого контексту (напр. 'B2:B100'), а НЕ 'B:B'.",
            "6. Якщо запит неможливо перекласти в одну формулу — поверни JSON "
            "{\"error\": \"<причина>\"} без поля formula.",
            "7. explanation — 1-2 короткі речення українською, що робить формула.",
        ]
        if bounds_hint:
            rules.insert(0, f"0. {bounds_hint}")
        system_prompt = (
            "Ти — експерт з формул Excel. Твоє завдання — згенерувати формулу "
            "на основі опису користувача та даних його таблиці, і вибрати клітинку, "
            "куди її вставити.\n\n"
            "Правила:\n" + "\n".join(rules)
        )

        user_prompt_parts = []
        if table_ctx:
            user_prompt_parts.append(f"Контекст таблиці:\n{table_ctx}")
        if selection_hint:
            user_prompt_parts.append(selection_hint)
        user_prompt_parts.append(f"Запит користувача: {description}")
        user_prompt = "\n\n".join(user_prompt_parts)

        messages = [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ]

        # 3) LLM call — детермінований режим (temperature низька), без think-блоків
        tokens_used = 0
        try:
            response = await self.client.chat(
                model=self.model,
                messages=messages,
                think=False,
                options={
                    "temperature": 0.1,   # формула має бути детермінованою
                    "num_ctx": self.max_context,
                    "num_predict": 512,
                },
            )
        except Exception as e:
            logger.error(f"[FormulaApply] LLM call failed: {e}")
            return ExecuteResponse(
                answer=f"Помилка під час генерації формули: {e}",
                status="error",
                action=None,
                model_used=self.model,
            )

        raw = (response.get("message", {}).get("content") or "").strip()
        tokens_used = response.get("eval_count", 0)

        # Прибрати залишкові <think>...</think> (Qwen3 safety net)
        raw = re.sub(r"<think>.*?</think>", "", raw, flags=re.DOTALL).strip()

        # 4) Парсинг JSON (може бути в ```json ... ``` обгортці)
        data = self._parse_formula_json(raw)
        if data is None:
            logger.warning(f"[FormulaApply] Could not parse JSON from: {raw[:200]}")
            return ExecuteResponse(
                answer=f"Модель повернула некоректний JSON. Сире:\n{raw[:400]}",
                status="error",
                action=None,
                tokens_used=tokens_used,
                model_used=self.model,
            )

        # Модель може сказати "не можу"
        if isinstance(data.get("error"), str) and data["error"].strip():
            return ExecuteResponse(
                answer=f"Не вдалося згенерувати формулу: {data['error'].strip()}",
                status="error",
                action=None,
                tokens_used=tokens_used,
                model_used=self.model,
            )

        formula = str(data.get("formula", "")).strip()
        target_cell = str(data.get("target_cell", "")).strip()
        explanation = str(data.get("explanation", "")).strip() or "Формулу згенеровано."

        # 5) Валідація
        if not formula.startswith("="):
            return ExecuteResponse(
                answer=f"Отримано невалідну формулу (має починатись з '='): {formula!r}",
                status="error",
                action=None,
                tokens_used=tokens_used,
                model_used=self.model,
            )

        # target_cell не обов'язковий, але якщо є — має бути валідним
        if target_cell and not self._CELL_REF_RE.match(target_cell):
            logger.info(
                f"[FormulaApply] target_cell {target_cell!r} failed A1 validation — falling back"
            )
            target_cell = ""

        # Fallback: якщо модель не вказала target_cell — беремо активну клітинку
        if not target_cell:
            if request.selection and request.selection.address:
                # selection.address може бути "Sheet1!B5" або "B5:C10" — візьмемо
                # першу клітинку, якщо це діапазон
                addr = request.selection.address.split("!", 1)[-1]
                first_cell = addr.split(":", 1)[0]
                if self._CELL_REF_RE.match(first_cell):
                    target_cell = first_cell
            if not target_cell:
                target_cell = "A1"
                logger.warning("[FormulaApply] No target_cell from LLM and no selection — defaulted to A1")

        logger.info(
            "[FormulaApply] description='%s...' → %s -> %s",
            description[:60], target_cell, formula[:80],
        )

        # 6) Будуємо дію
        action = ExcelActionSchema(
            action="apply_formula",
            params={"cell": target_cell, "formula": formula},
            reasoning=explanation,
        )

        # 7) Dry-run валідація: чи формула посилається на реальні дані, чи target_cell
        # не переписує існуючі значення, тощо.
        warnings_list: List[str] = []
        try:
            warnings_list = validate_action(
                action,
                table_data=request.table_data,
                selection=request.selection,
            )
        except Exception as e:
            logger.warning(f"[FormulaApply Validator] {e}")

        # Відповідь для чату: коротке повідомлення, яке покажеться в UI поряд з undo
        answer_text = (
            f"**Формула:** `{formula}`\n"
            f"**Клітинка:** `{target_cell}`\n\n"
            f"{explanation}"
        )

        # Формула — ЗАВЖДИ LLM-згенерована, тому ЗАВЖДИ preview.
        return ExecuteResponse(
            answer=answer_text,
            status="action_required",
            tokens_used=tokens_used,
            model_used=self.model,
            action=action,
            requires_preview=True,
            validation_warnings=warnings_list,
        )

    def _parse_formula_json(self, text: str) -> Optional[Dict]:
        """Витягує JSON з відповіді LLM (з обгорткою ```json або без)."""
        if not text:
            return None
        # Прибрати markdown code fence
        m = re.search(r"```(?:json)?\s*(\{.*?\})\s*```", text, re.DOTALL)
        if m:
            candidate = m.group(1)
        else:
            # Перший { ... останній }
            start = text.find("{")
            end = text.rfind("}")
            if start == -1 or end == -1 or end <= start:
                return None
            candidate = text[start:end + 1]
        try:
            parsed = json.loads(candidate)
            return parsed if isinstance(parsed, dict) else None
        except Exception:
            return None

    async def execute(self, request: ExecuteRequest) -> ExecuteResponse:
        """
        3-Tier execution pipeline:
          Tier 1: Embedding classifier + regex params  (high confidence → instant)
          Tier 2: LLM tool calling with classifier hint (medium confidence)
          Tier 3: Pure LLM                              (low confidence / questions)
        """
        try:
            logger.info(f"Execute request: {request.query[:80]}...")

            # ── Step 1: Normalize query ──────────────────────
            normalized_query, was_normalized = await self.normalizer.normalize(request.query)
            if was_normalized:
                logger.info(f"Query normalized: '{request.query}' → '{normalized_query}'")

            # ── Step 2a: Workbook-search hard route ─────────────────────
            # «які таблиці у мене», «на якому листі продажі», «де я записав
            # витрати» — НЕ пускаємо в classifier (він би сказав
            # create_chart на «продажі»), одразу ReACT. Потрібно щоб
            # workbook був проіндексований; якщо ні — ReACT поверне
            # Observation з ERROR і модель попросить юзера натиснути
            # «Index workbook».
            workbook_id = getattr(request, "workbook_id", None)
            if (
                settings.REACT_ENABLED
                and self._is_workbook_query(normalized_query)
            ):
                logger.info(
                    "[Workbook hard-route] query targets sheet metadata → ReACT"
                )
                react_resp = await self._try_react_first(normalized_query, request)
                if react_resp is not None:
                    return react_resp
                # Якщо ReACT не дав плану — все одно повертаємо текстову
                # відповідь, не пропускаємо в classifier (інакше отримаємо
                # create_chart). Через _try_react_first відповідь може бути
                # final-message без actions (status=success).

            # ── Step 2b: Try ReACT for multi-step / generative requests ──
            # ReACT — ітеративний цикл «думка → інструмент → спостереження», який
            # будує план з декількох дій і повертає їх як composite preview.
            # Триггер: is_react_candidate (multi-step indicators + ≥2 action verbs,
            # АБО generative cues типу «фібоначчі»). Повертає None коли не вийшло
            # — тоді pipeline продовжує звичайним шляхом.
            multi_step = self._is_multi_step_query(normalized_query)
            if settings.REACT_ENABLED and (
                multi_step or _is_react_candidate(normalized_query)
            ):
                react_resp = await self._try_react_first(normalized_query, request)
                if react_resp is not None:
                    return react_resp
                # If ReACT didn't yield a plan AND the query was hard
                # multi-step — degrade gracefully to the legacy "split it
                # up" message instead of hallucinating with one-shot Tier 2.
                if multi_step:
                    return ExecuteResponse(
                        answer=(
                            "Цей запит містить кілька дій одночасно, і ReACT-агент "
                            "не зміг побудувати план автоматично. "
                            "Будь ласка, розбийте його на окремі кроки:\n"
                            "1. Спочатку: «заповни стовпчик E іменами»\n"
                            "2. Потім: «заповни стовпчик G датами»\n"
                            "3. Далі: «запиши формулу в рядок 23»"
                        ),
                        status="success",
                        tokens_used=0,
                        model_used=self.model,
                    )

            # ── Step 3: Check document extraction intent ────
            if self._is_doc_extract_query(normalized_query):
                if self.document_store and self.document_store.get_current():
                    logger.info("[Doc Extract] Returning pre-extracted table data")
                    return await self._execute_doc_to_table(normalized_query, request)
                else:
                    return ExecuteResponse(
                        answer="Спочатку завантажте документ через кнопку «Файл» у панелі швидких дій.",
                        status="success",
                        tokens_used=0,
                        model_used=self.model,
                    )

            # ── Step 3: Classify intent via embeddings ───────
            classification = await self.classifier.classify(normalized_query)

            if classification:
                action = classification["action"]
                confidence = classification["confidence"]
                aggregated = classification.get("aggregated_score", confidence)
                ambiguous = classification.get("ambiguous", False)
                alternatives = classification.get("alternatives", [])

                # ── Keyword override: fix misclassifications ──
                original_action = action
                action = self._keyword_override(normalized_query, action)
                was_overridden = (action != original_action)
                classification["action"] = action

                logger.info(
                    f"[Tier] Classified: {action} (conf={confidence:.3f}, agg={aggregated:.3f}), "
                    f"matched='{classification['matched_query']}'"
                    f"{', AMBIGUOUS' if ambiguous else ''}"
                    f"{', alts=' + str(alternatives) if alternatives else ''}"
                    f"{', OVERRIDDEN' if was_overridden else ''}"
                )

                # ── no_action → plain chat without tools ──
                if action == "no_action":
                    logger.info(f"[Tier 3] Classified as question/analysis (conf={confidence:.3f})")
                    return await self._execute_plain_chat(normalized_query, request)

                # ── [Package B] Complexity gate: reasoning query without action-verb ──
                # Навіть якщо classifier підібрав дію, але юзер формулює як питання
                # ("поясни, як краще організувати дані") — віддамо LLM для справжнього
                # reasoning'у. Keyword-override пропускаємо, щоб forced dispatches
                # («видали порожні рядки») продовжували працювати.
                if not was_overridden and self._is_complex_reasoning_query(normalized_query):
                    logger.info(
                        f"[Complexity gate] Reasoning query detected (classified={action}, "
                        f"conf={confidence:.3f}) → plain chat"
                    )
                    return await self._execute_plain_chat(normalized_query, request)

                # ── Confidence floor: no keyword override AND low aggregated score → plain chat ──
                # Без цього Tier 2 змушений повернути JSON → LLM вигадує параметри
                # (range="J:J", галюцинована таблиця в write_table.data, і т.д.).
                if (
                    not was_overridden
                    and aggregated < CONFIDENCE_FLOOR
                    and not ambiguous  # якщо ambiguous — нехай rewrite/Tier 2 спробують
                ):
                    logger.info(
                        f"[Confidence floor] agg={aggregated:.3f} < {CONFIDENCE_FLOOR} "
                        f"і немає keyword-оверрайду → plain chat замість Tier 2"
                    )
                    return await self._execute_plain_chat(normalized_query, request)

                # ── Tier 1-composite: «видали X і зафарбуй їх» ─────
                # Якщо primary = clear_matching_cells АБО delete_rows_matching,
                # і в query є «зафарбуй/виділи/підсвіти/highlight» + колір —
                # збираємо composite з 2 дій: [highlight_matching_cells, clear].
                # Порядок важливий: highlight ДО clear (після clear матчити нема що).
                composite = self._try_composite_with_highlight(
                    action, normalized_query, request
                )
                if composite is not None:
                    logger.info(
                        f"[Tier 1-composite] Built {len(composite)}-step composite action"
                    )
                    return await self._validate_and_return_actions(
                        composite, 0,
                        tier="regex",
                        table_data=request.table_data,
                        selection=request.selection,
                        query=normalized_query,
                    )

                # ── Tier 1: try regex extraction for primary action ──
                params = extract_parameters(action, normalized_query)
                if params:
                    func_def = next(f for f in EXCEL_FUNCTIONS if f["name"] == action)
                    missing = [p for p in func_def["required"] if p not in params or params[p] is None]
                    if not missing:
                        logger.info(f"[Tier 1] Direct execution: {action}({params}) (conf={confidence:.3f})")
                        return await self._validate_and_return_action(
                            action, params, 0,
                            tier="regex",
                            table_data=request.table_data,
                            selection=request.selection,
                            query=normalized_query,
                        )
                    else:
                        logger.info(f"[Tier 1] Missing params {missing}, falling through")
                else:
                    logger.info(f"[Tier 1] Regex extraction failed for {action}")

                # ── Tier 1.5: If ambiguous, try regex for alternatives ──
                if ambiguous and alternatives:
                    for alt_action in alternatives:
                        if alt_action == "no_action":
                            continue
                        alt_params = extract_parameters(alt_action, normalized_query)
                        if alt_params:
                            alt_func = next((f for f in EXCEL_FUNCTIONS if f["name"] == alt_action), None)
                            if alt_func:
                                alt_missing = [p for p in alt_func["required"] if p not in alt_params or alt_params[p] is None]
                                if not alt_missing:
                                    logger.info(
                                        f"[Tier 1.5] Ambiguous → alternative {alt_action}({alt_params}) "
                                        f"succeeded via regex"
                                    )
                                    return await self._validate_and_return_action(
                                        alt_action, alt_params, 0,
                                        tier="regex",
                                        table_data=request.table_data,
                                        selection=request.selection,
                                        query=normalized_query,
                                    )

                # ── Tier 1.75: Rewrite ambiguous/low-confidence query ──
                if ambiguous or (CONFIDENCE_REWRITE < confidence < CONFIDENCE_TIER1):
                    rewritten = await self._rewrite_query(normalized_query)
                    if rewritten:
                        # Re-classify the rewritten query
                        new_class = await self.classifier.classify(rewritten)
                        if new_class and new_class["action"] != "no_action":
                            new_action = self._keyword_override(rewritten, new_class["action"])
                            new_conf = new_class["confidence"]

                            if new_conf > confidence:
                                logger.info(
                                    f"[Rewrite] Improved: {action}({confidence:.3f}) → "
                                    f"{new_action}({new_conf:.3f})"
                                )

                                # Try regex on ORIGINAL query first (preserves user's values)
                                rw_params = extract_parameters(new_action, normalized_query)
                                if not rw_params:
                                    # Fallback: regex on rewritten query
                                    rw_params = extract_parameters(new_action, rewritten)

                                if rw_params:
                                    func_def = next(
                                        (f for f in EXCEL_FUNCTIONS if f["name"] == new_action), None
                                    )
                                    if func_def:
                                        missing = [
                                            p for p in func_def["required"]
                                            if p not in rw_params or rw_params[p] is None
                                        ]
                                        if not missing:
                                            logger.info(
                                                f"[Tier 1→Rewrite] {new_action}({rw_params})"
                                            )
                                            return await self._validate_and_return_action(
                                                new_action, rw_params, 0,
                                                tier="regex",
                                                table_data=request.table_data,
                                                selection=request.selection,
                                                query=normalized_query,
                                            )

                                # Rewrite improved classification but regex failed →
                                # use rewritten action for Tier 2
                                action = new_action
                                classification = new_class
                                classification["action"] = new_action
                            else:
                                logger.info(
                                    f"[Rewrite] No improvement: {new_action}({new_conf:.3f}) "
                                    f"vs original {action}({confidence:.3f})"
                                )

                # ── Tier 2: LLM extraction with multi-tool fallback ──
                tool_instruction = self._build_tool_instruction(classification)
                logger.info(f"[Tier 2] LLM with instruction: {action} (conf={confidence:.3f})")
                return await self._execute_with_llm(
                    normalized_query, request,
                    tool_instruction=tool_instruction,
                    alternatives=alternatives if ambiguous else [],
                )

            # ── Tier 3: No classifier → plain chat ──
            logger.info("[Tier 3] No classification, plain chat")
            return await self._execute_plain_chat(normalized_query, request)

        except Exception as e:
            logger.error(f"Execute error: {e}")
            import traceback
            logger.error(traceback.format_exc())

            # Перетворюємо технічну помилку Ollama (403/404/etc) на
            # людський меседж з чіткими кроками виходу. Замовчуванням
            # показуємо UA-варіант, EN — для англомовних запитів.
            kind, msg_uk, msg_en = _classify_ollama_error(e)
            try:
                lang = _detect_lang(getattr(request, "query", "") or "")
            except Exception:
                lang = "uk"
            user_msg = msg_en if lang == "en" else msg_uk

            # Опційний auto-fallback на запасну модель при subscription-error.
            # Тільки якщо користувач явно вказав FALLBACK_MODEL у .env та
            # ця модель відрізняється від основної (інакше rerun буде та сама).
            if (
                kind == "subscription"
                and settings.OLLAMA_FALLBACK_MODEL
                and settings.OLLAMA_FALLBACK_MODEL != self.model
            ):
                logger.warning(
                    f"[Fallback] Subscription error on {self.model!r} → "
                    f"retrying with {settings.OLLAMA_FALLBACK_MODEL!r}"
                )
                original_model = self.model
                self.model = settings.OLLAMA_FALLBACK_MODEL
                # Update ReACT executor to use the new model too
                try:
                    self.react.model = self.model
                except Exception:
                    pass
                try:
                    response = await self.execute(request)
                    # Notify user that fallback occurred
                    notice = (
                        f"\n\nℹ Автоматично переключено на запасну модель "
                        f"`{settings.OLLAMA_FALLBACK_MODEL}` через обмеження "
                        f"підписки на `{original_model}`."
                    )
                    if response.answer and "❌" not in response.answer:
                        response.answer = response.answer + notice
                    return response
                except Exception as e2:
                    logger.error(f"[Fallback] also failed: {e2}")
                    # Restore model and fall through to error response
                    self.model = original_model
                    try:
                        self.react.model = self.model
                    except Exception:
                        pass

            return ExecuteResponse(
                answer=user_msg,
                status="error",
                tokens_used=0,
                model_used=self.model
            )

    _DOC_EXTRACT_KEYWORDS = [
        "внеси", "занеси", "витягни", "витягти", "вставити з документ",
        "з документа в таблиц", "з файлу в таблиц", "дані з документ",
        "дані з файл", "перенеси з документ", "перенеси з файл",
        "extract from document", "document to table", "file to table",
        "з документа", "insert from document", "import from file",
        "заповни з документ", "заповни з файл",
    ]

    # ── Reasoning cues that hint the user wants *explanation*, not command ──
    # Ключове: якщо ці слова ТА немає чіткого action-verb → не regex, а chat.
    _REASONING_CUES = [
        "поясни", "поясніть", "роз'ясни", "розкажи", "розкажіть",
        "чому", "чого саме", "чого це", "яка різниця", "у чому різниця",
        "що таке", "що означає", "як працює", "як краще", "що краще",
        "як би ти", "порадь", "порекомендуй", "рекомендуй", "що порадиш",
        "проаналізуй", "порівняй", "оціни", "огляд",
        "що думаєш", "твоя думка", "що ти думаєш",
        # EN
        "explain", "why", "how does", "what is", "what's the difference",
        "compare", "analyze", "analyse", "recommend", "your opinion",
    ]

    # Action verbs — імперативні команди. Наявність хоча б одного сигналізує:
    # користувач ХОЧЕ виконати дію, а не обговорювати її.
    _ACTION_VERBS = [
        "заповни", "запиши", "напиши", "введи", "встав", "встави",
        "очисти", "видали", "зафарбуй", "виділи", "підсвіти", "підкресли",
        "відсортуй", "відсортувати", "сортуй", "фільтруй", "відфільтруй",
        "побудуй", "створи", "додай", "постав", "зроби",
        "об'єднай", "роздели", "розділи", "переклади", "перетвори",
        "замінь", "заміни", "заміни все", "округли",
        "скопіюй", "вставити", "переміст",
        "форматуй", "відформатуй",
        "поміняй", "обміняй",
        # EN
        "fill", "write", "delete", "remove", "clear", "highlight", "color",
        "sort", "filter", "create", "add", "build", "make",
        "replace", "swap", "format", "round", "copy",
    ]

    @classmethod
    def _is_complex_reasoning_query(cls, query: str) -> bool:
        """
        Package: B — complexity gate.

        Повертає True якщо запит:
          1) Містить reasoning cue («поясни», «чому», «як краще»…) І не має
             жодного action-verb. Тобто користувач питає, а не командує.
          2) Довгий (>15 слів) І має ≥2 координативні сполучники або коми-списки
             (складносурядні конструкції), І в ньому ≥1 reasoning cue — тут LLM
             потрібна для декомпозиції та пояснення.

        Якщо True → пропускаємо Tier 1 regex і одразу йдемо в Tier 3 (plain chat),
        бо regex або не зрозуміє, або зрозуміє занадто буквально і дасть canned
        відповідь без справжнього reasoning'у.
        """
        q = (query or "").lower().strip()
        if not q:
            return False

        has_reasoning_cue = any(cue in q for cue in cls._REASONING_CUES)
        has_action_verb = any(v in q for v in cls._ACTION_VERBS)

        # Rule 1: reasoning cue без action-verb → точно не команда
        if has_reasoning_cue and not has_action_verb:
            return True

        # Rule 2: довгий + складносурядний + reasoning cue
        if has_reasoning_cue:
            words = q.split()
            if len(words) > 15:
                # Шукаємо ознаки складної структури: >1 ком, ≥2 «і/та/або»
                comma_count = q.count(",")
                conj_count = sum(q.count(f" {c} ") for c in ("і", "та", "або", "and", "or"))
                if comma_count >= 2 or conj_count >= 2:
                    return True

        return False

    @staticmethod
    def _is_multi_step_query(query: str) -> bool:
        """Detect queries that contain multiple separate actions (too complex for single tool call)."""
        q = query.lower()

        # Count distinct action verbs
        action_verbs = [
            "заповни", "запиши", "напиши", "введи", "встав",
            "очисти", "видали", "зафарбуй", "відсортуй",
            "побудуй", "створи", "додай формулу",
        ]
        verb_count = sum(1 for v in action_verbs if v in q)

        # Count conjunction "після чого", "потім", "а також", "і також"
        multi_step_markers = ["після чого", "потім", "а потім", "далі", "і також"]
        has_multi_marker = any(m in q for m in multi_step_markers)

        # Multiple action verbs + explicit multi-step marker = too complex
        if verb_count >= 2 and has_multi_marker:
            return True
        # 3+ action verbs even without explicit markers
        if verb_count >= 3:
            return True

        return False

    @staticmethod
    def _is_doc_extract_query(query: str) -> bool:
        """Чи запит просить витягти дані з документа в таблицю."""
        q = query.lower()
        return any(kw in q for kw in AIService._DOC_EXTRACT_KEYWORDS)

    # Hard-routing cues for multi-sheet workbook RAG. If ANY of these is in
    # the query, we route directly to ReACT (search_workbook /
    # list_indexed_sheets) and bypass the embeddings classifier — otherwise
    # «на якому листі продажі по місяцям» gets classified as create_chart
    # because of the «продажі по місяцям» substring.
    _WORKBOOK_QUERY_CUES = [
        # «де я записав / на якому листі / в якому аркуші»
        "де я записав", "де я зберіг", "де знаходиться", "де лежить",
        "де записані", "де я зберігав", "де у мене",
        "на якому листі", "в якому листі", "в якому аркуші", "на якому аркуші",
        "знайди лист", "пошукай лист", "знайти серед листів",
        # «які таблиці / списки / що в книзі»
        "які таблиці", "які листи", "які аркуші",
        "список таблиць", "список листів", "список аркушів",
        "перелік таблиць", "перелік листів", "перелік аркушів",
        "що у мене в листах", "що на аркушах", "що в книзі", "що в файлі",
        "покажи листи", "покажи аркуші", "покажи таблиці",
        "покажи всі листи", "покажи всі аркуші", "покажи всі таблиці",
        "таблиці в книзі", "таблиці на аркушах", "таблиці у книзі",
        "як таблиці", "які в мене таблиці", "які таблиці записані",
        # English equivalents
        "where did i", "where is", "which sheet", "find sheet",
        "search workbook", "across sheets",
        "all sheets", "list sheets", "list tables", "show sheets",
        "show tables", "what tables", "what sheets", "all tables",
        "show all sheets", "show all tables",
    ]

    @classmethod
    def _is_workbook_query(cls, query: str) -> bool:
        """True if the query is about workbook-level metadata (which sheet,
        what tables) and should be hard-routed to ReACT bypassing the
        regular classifier-based pipeline."""
        q = (query or "").lower()
        return any(cue in q for cue in cls._WORKBOOK_QUERY_CUES)

    @staticmethod
    def _keyword_override(query: str, classified_action: str) -> str:
        """
        Override classifier result when strong keywords indicate a different action.

        Порядок (важливо):
          1) Опиши/розкажи/поясни → ЗАВЖДИ no_action (плейн-чат без tool-call).
             Це запобігає галюцинаціям типу write_table({data: [[...вигадане...]]})
             на прості питання про існуючу таблицю.
          2) Порахуй/підрахуй/обчисли → apply_formula (якщо немає ознак форматування).
             Це запобігає вибору format_range на запитах на обчислення.
          3) Інші оверрайди — як було раніше.
        """
        q = query.lower()

        # ── (0-highlight) color verb + condition + color name → highlight_matching_cells ──
        # Запит «зафарбуй ПУСТІ комірки в B червоним» НЕ має бути просто
        # format_range на B:B (це фарбує ВЕСЬ стовпчик), а має бути
        # highlight_matching_cells із operator=empty + color=red. Перевіряємо
        # ДО no_action / strong_action_words / priority overrides — інакше
        # «зафарбуй» одразу перетягне запит у format_range.
        #
        # ВАЖЛИВО: цей override НЕ повинен спрацьовувати на запитах з
        # delete-verb («видали ... та зафарбуй»), бо там потрібна composite-
        # дія (clear_matching_cells + highlight_matching_cells). Якщо ми
        # перепишемо classified_action на highlight_matching_cells — composite
        # path у `_try_composite_with_highlight` не запуститься (він вимагає
        # primary = clear_matching_cells / delete_rows_matching).
        _hl_color_verbs = [
            "зафарбуй", "замалюй", "розфарбуй", "пофарбуй",
            "виділи", "підсвіти", "highlight",
        ]
        _hl_condition_words = [
            "порожн", "пуст", "empty",
            "кратн", "ділиться", "divisible",
            "нул", "zero",
            "більш", "менш", "більше за", "менше за",
            "greater than", "less than", "more than",
            "містить", "contain", "starts with", "почина",
            "ends with", "закінчу",
        ]
        _hl_color_names = [
            "червон", "зелен", "син", "жовт", "помаранч", "рожев",
            "фіолетов", "чорн", "білий", "сірий",
            "red", "green", "blue", "yellow", "orange", "pink",
            "purple", "violet", "black", "white", "gray", "grey",
        ]
        # Delete verbs — їх наявність у запиті означає що це composite
        # «видали + зафарбуй», а не просте «зафарбуй умовно». Не редиректимо.
        _hl_delete_verbs = [
            "видали", "видалити", "видалю",
            "очисти", "очистити",
            "зітри", "зітерти",
            "delete", "remove", "clear",
        ]
        if classified_action != "highlight_matching_cells":
            has_color_verb = any(w in q for w in _hl_color_verbs)
            has_condition = any(w in q for w in _hl_condition_words)
            has_color_name = any(w in q for w in _hl_color_names)
            has_delete_verb = any(w in q for w in _hl_delete_verbs)
            if has_color_verb and has_condition and has_color_name and not has_delete_verb:
                logger.info(
                    f"[Keyword override] {classified_action} → "
                    f"highlight_matching_cells (color+condition+color combo)"
                )
                return "highlight_matching_cells"

        # ── (0-swap) Swap cells / ranges → swap_cells / swap_ranges ──
        # «поміняй місцями», «swap», «обміняй» — визначаємо по кількості адрес:
        # якщо 2 одиночні клітинки (G14, H14) → swap_cells;
        # якщо стовпчики/рядки/діапазони → swap_ranges.
        swap_patterns = ["поміняй місцями", "поміняй місце", "міняй місцями",
                         "обміняй", "обміняти", "swap "]
        if any(p in q for p in swap_patterns):
            # Знаходимо всі згадки A1-клітинок / A:A / 1:1
            cells_re = re.findall(r'\b\$?[A-Za-z]{1,3}\$?\d+\b', query)
            # Стовпці згадані як «стовпчик C», «стовпці C і D», «колонку A»
            col_ment = re.search(r'\b(стовпчик|стовпц|колон|column|col)\w*\b', q, re.IGNORECASE)
            row_ment = re.search(r'\b(рядк|рядок|row)\w*\b', q, re.IGNORECASE)
            if col_ment or row_ment or re.search(r'\b[A-Za-z]{1,3}:[A-Za-z]{1,3}\b', query) \
                    or re.search(r'\b\d+:\d+\b', query):
                target = "swap_ranges"
            elif len(cells_re) >= 2:
                target = "swap_cells"
            else:
                # Нема явних адрес — залишаємо класифікатору
                target = None
            if target and classified_action != target:
                logger.info(f"[Keyword override] {classified_action} → {target} (swap intent)")
            if target:
                return target

        # ── (0-delcols) Delete columns matching → delete_columns_matching ──
        # «видали стовпці/колонки де в першому рядку …» — видалення ЦІЛИХ стовпців
        # по значенню у заданому рядку (зазвичай заголовок). Перевірку ставимо
        # ПЕРЕД delete_rows_matching, бо фраза типу «видали стовпці де в першому
        # рядку tesing» містить і «стовп», і «рядк» — треба не переплутати.
        col_delete_markers = ["стовп", "колон", "column", "columns"]
        has_col_marker = any(m in q for m in col_delete_markers)
        delete_verbs_all = ["видали", "видалити", "прибери", "прибрати", "delete", "remove"]
        if any(v in q for v in delete_verbs_all) and has_col_marker:
            # Умова, що відрізняє «видали стовпці de X» від «видали стовпчик C»
            # (останнє — clear_range цілого стовпця). Потрібен оператор/умова
            # або згадка заголовка/рядка.
            conditional_for_col = [
                "де ", "якщо ", "у якому ", "у яких ", "у яких ", "в яких ",
                "where ", "якщо в ", "де в ", " з ",
                "містить", "містять", "дорівн", "рівн", "менше", "більше",
                "порожн", "empty",
                "заголов", "у першому рядку", "в першому рядку",
                "у рядку", "в рядку", "in row", "in the row",
            ]
            if any(c in q for c in conditional_for_col):
                if classified_action != "delete_columns_matching":
                    logger.info(
                        f"[Keyword override] {classified_action} → delete_columns_matching "
                        f"(delete entire columns intent)"
                    )
                return "delete_columns_matching"

        # ── (0-delrows) Delete rows matching → delete_rows_matching ──
        # «видали запис/рядок/позицію/товар де …» — видалення ЦІЛИХ рядків,
        # а не окремих клітинок. Відрізняємо від clear_matching_cells по
        # ключових словах «запис», «рядок», «позицію», «row»,
        # або коли «товар/категорію» поєднане з словом «де в назві/де в…».
        row_delete_markers = ["запис", "рядок", "рядки", "позицію", "позицію товару",
                              "row ", "rows ", "records"]
        has_row_marker = any(m in q for m in row_delete_markers)
        # «видали товар де в назві…», «видали позицію якщо…» — теж delete_rows_matching
        item_with_condition = (
            any(w in q for w in ["товар де", "товар якщо", "категор де", "категор якщо"])
            and (" в назв" in q or " в імен" in q or " де в " in q)
        )
        delete_verbs = ["видали", "видалити", "прибери", "прибрати", "delete", "remove"]
        if any(v in q for v in delete_verbs) and (has_row_marker or item_with_condition):
            if classified_action != "delete_rows_matching":
                logger.info(
                    f"[Keyword override] {classified_action} → delete_rows_matching "
                    f"(delete entire rows intent)"
                )
            return "delete_rows_matching"

        # ── (0a) Merge / group cells → merge_cells ──
        # Тепер ця дія існує як нативна — роутимо туди.
        merge_patterns = [
            "згрупуй клітинк", "згрупуй комірк",
            "об'єднай клітинк", "обʼєднай клітинк", "об'єднай комірк", "обʼєднай комірк",
            "обєднай клітинк", "обєднай комірк",
            "зроби одну велик", "зроби одну комірку",
            "merge cells", "merge range",
        ]
        if any(p in q for p in merge_patterns):
            # «розʼєднай/розбий» → unmerge_cells
            if any(w in q for w in ["розʼєднай", "роз'єднай", "розєднай", "розбий обʼєдн",
                                     "розбий об'єдн", "unmerge"]):
                if classified_action != "unmerge_cells":
                    logger.info(f"[Keyword override] {classified_action} → unmerge_cells")
                return "unmerge_cells"
            if classified_action != "merge_cells":
                logger.info(f"[Keyword override] {classified_action} → merge_cells (merge intent)")
            return "merge_cells"

        # ── (0a-2) Copy / duplicate → copy_range ──
        # «скопіюй A1:A10 у B1», «продублюй стовпчик C», «copy A:A to D1»
        copy_patterns = [
            "скопіюй", "скопіювати", "продублюй", "продублювати", "дублюй",
            "copy ", "duplicate ",
        ]
        if any(p in q for p in copy_patterns):
            # Виключення: «продублюй формулу у C10» — це не copy_range, а apply_formula
            if "формул" not in q and classified_action != "copy_range":
                logger.info(f"[Keyword override] {classified_action} → copy_range")
                return "copy_range"

        # ── (0b) Conditional destructive → clear_matching_cells ──
        # «Видали нулі з A», «видали менше 10», «видали де …», «залиш тільки …» —
        # це умовне очищення. Тепер у нас є нативна дія clear_matching_cells
        # з операторами (eq/lt/gt/contains/mod0/empty/…). Роутимо туди.
        destructive_verbs = ["видали", "видалити", "прибери", "прибрати", "залиш", "залишити",
                             "delete where", "remove where", "remove rows"]
        conditional_markers = [
            "менше", "більше", "дорівн", "не дорівн", "не рівн",
            " де ", " якщо ", "кратн", "парн", "непарн",
            "нул", "порожн", "негативн", "від'ємн", "додатн",
            "містять", "містить", "містит", "починаєтьс", "закінчуєтьс",
            "буква ", "літера ", "символ",
            "less than", "greater than", "equal to", "contains ", "starts with",
        ]
        has_destructive_verb = any(v in q for v in destructive_verbs)
        has_conditional = any(m in q for m in conditional_markers)
        # «видали нулі з колонки A» — destructive + conditional
        if has_destructive_verb and has_conditional:
            if classified_action != "clear_matching_cells":
                logger.info(
                    f"[Keyword override] {classified_action} → clear_matching_cells "
                    f"(conditional destructive)"
                )
            return "clear_matching_cells"

        # ── (0c) Formula intent → apply_formula ──
        # «запиши формулу», «формулою виведи», «порахуй добуток», «у C10 формулу…» —
        # однозначно apply_formula. Без цього класифікатор інколи обирає write_cell
        # і записує літерально речення замість формули (регресія-тест №16).
        formula_intent_patterns = [
            "запиши формул", "напиши формул", "встав формул", "вставити формул",
            "формулою виведи", "формулою порахуй", "формулою обчисли",
            "через формулу", "за допомогою формули", "формулу яка", "формулу, яка",
            "добуток", "множення всіх", "product of", "write formula", "insert formula",
        ]
        # Специфічне: «у <cell> формулу/формула …» як натяк на apply_formula
        near_cell_formula_re = re.compile(r'\b(у|в|to|in)\s+[a-zа-я]*[A-Za-z]+\d+\b.*\bформул', re.IGNORECASE)
        if (any(p in q for p in formula_intent_patterns)
                or near_cell_formula_re.search(query)):
            if classified_action != "apply_formula":
                logger.info(
                    f"[Keyword override] {classified_action} → apply_formula (formula intent)"
                )
            return "apply_formula"

        # ── (0d) Generative column/sequence → fill_formula ──
        # «створи колонку з Фібоначі», «запиши 30 випадкових», «алфавіт у стовпці»,
        # «заповни від X до Y» — тепер роутимо до нативної дії fill_formula,
        # яка вставляє формулу-генератор + autoFill на потрібну кількість клітинок.
        # Раніше повертали no_action і просили plain chat дати формулу як текст —
        # тепер маємо справжній виконавчий інструмент.
        generative_patterns = [
            "фібоначі", "фібоначч", "fibonacci",
            "випадков", "випадкові числ", "random numbers", "random values",
            "алфавіт", "літер алфавіт", "alphabet",
            "послідовніст", "sequence ",
            "арифметичну прогрес", "геометричну прогрес",
            "простих чис", "парних чис", "непарних чис",
            "таблицю множенн", "multiplication table",
        ]
        # «створи/заповни/згенеруй/напиши ... з <правило>» + кількість або діапазон
        generative_verbs = ["створи", "створити", "згенеруй", "згенерувати", "заповни",
                            "заповнити", "зроби", "напиши", "generate", "create"]
        has_gen_verb = any(v in q for v in generative_verbs)
        # «30 значень», «до 15-го», «від 1 до 100»
        count_pattern = re.search(r'\b\d+\s+(значен|чис|рядк|елемент|values|numbers|rows)', q)
        range_pattern = re.search(r'\b(від|from)\s+\d+\s+(до|to)\s+\d+', q)
        if (any(p in q for p in generative_patterns)
                or (has_gen_verb and (count_pattern or range_pattern))):
            if classified_action != "fill_formula":
                logger.info(
                    f"[Keyword override] {classified_action} → fill_formula "
                    f"(generative — autoFill з формулою-генератором)"
                )
            return "fill_formula"

        # ── (1) Description/explanation verbs → ALWAYS no_action ──
        # «опиши/розкажи/поясни/скажи/що в/які дані» — завжди аналітичний текстовий
        # запит, а не tool-call. Модель НЕ має права вигадувати дані для write_table
        # на такий запит.
        describe_patterns = [
            # Explicit describe verbs
            "опиши", "опишіть",
            "розкажи про", "розкажіть про",
            "розкажи мені", "розкажіть мені",
            "розкажи що", "розкажи, що",
            "поясни", "поясніть",
            "describe", "explain",
            # «скажи, які/що…» — розмовна форма того самого
            "скажи, що", "скажи що",
            "скажи, які", "скажи які",
            "скажи, яка", "скажи яка",
            "скажи, скільки", "скажи скільки",
            "скажи мені",
            "tell me ",
            # «що записано / що в таблиц / що міститься / які дані»
            "що записано",
            "що міститься",
            "що знаходиться",
            "що є в ", "що в таблиц", "що у таблиц", "що зараз",
            "що в цій", "що в цьому", "що у цій", "що у цьому",
            "що в даній", "що в поточн", "що у даній", "що у поточн",
            "що тут",
            "які дані",
            "які значення",
            "які колонки", "які стовпц",
            "покажи дані", "покажи що",
            "покажи мені",
            "show me ",
            "what data", "what is in ",
            # Concept explanations
            "що таке ", "що означа",
            "what is ", "what does ",
            "які висновки", "які рекомендац",
        ]
        if any(p in q for p in describe_patterns):
            if classified_action != "no_action":
                logger.info(
                    f"[Keyword override] {classified_action} → no_action (describe verb)"
                )
            return "no_action"

        # ── (2) Calculation verbs → apply_formula ──
        # Якщо користувач каже «порахуй/підрахуй/обчисли» і при цьому НЕ просить форматування,
        # це майже завжди запит на формулу. Без цього оверрайду «порахуй загальну різницю»
        # міг би залетіти у format_range через сусідство в embedding-просторі.
        calc_patterns = [
            "порахуй", "підрахуй", "обчисли", "порахувати", "підрахувати",
            "знайди суму", "знайди середнє", "знайди максимум", "знайди мінімум",
            "загальну суму", "загальну різницю", "загальне середнє",
            "скільки всього", "скільки загалом",
            "calculate ", "compute ", "sum up ", "total of ",
        ]
        if classified_action != "apply_formula" and any(p in q for p in calc_patterns):
            has_format_signal = any(
                k in q for k in [
                    "жирн", "курсив", "підкресл", "колір", "кольор",
                    "зафарбуй", "пофарбуй", "замалюй", "розфарбуй",
                    "bold", "italic", "underline", "color",
                ]
            )
            if not has_format_signal:
                logger.info(
                    f"[Keyword override] {classified_action} → apply_formula (calc verb)"
                )
                return "apply_formula"

        # ── Strong action keywords override even no_action ──
        # These words unambiguously indicate a tool action, never a question
        if classified_action == "no_action":
            strong_action_words = [
                ("format_range", ["зафарбуй", "замалюй", "розфарбуй", "пофарбуй", "жирн", "курсив"]),
                ("insert_column", ["стовпчик перед", "стовпець перед", "колонку перед"]),
                ("clear_range",  ["очисти", "видали", "зітри"]),
                ("create_chart", ["графік", "діаграм", "візуаліз"]),
                ("sort_range",   ["відсортуй", "посортуй", "сортуй"]),
                ("filter_data",  ["фільтр", "відфільтр"]),
            ]
            for action, keywords in strong_action_words:
                if any(kw in q for kw in keywords):
                    logger.info(f"[Keyword override] no_action → {action} (strong keyword)")
                    return action
            # fill_range / write_cell: "заповни" with range context
            if any(kw in q for kw in ["заповни", "запиши", "встав", "введи"]):
                has_range = any(w in q for w in ["стовп", "колонк", "рядо", "діапазон"]) or re.search(r'[A-Za-z]\d+:[A-Za-z]\d+', q)
                action = "fill_range" if has_range else "write_cell"
                logger.info(f"[Keyword override] no_action → {action} (action verb detected)")
                return action
            return classified_action

        # ── Priority overrides (ordered: higher priority first) ──
        # format_range checked BEFORE fill_range because "зафарбуй" > "заповни"
        # apply_formula МАЄ ЙТИ ПЕРШИМ серед write-related actions: запит
        # «у C10 запиши формулу, яка виведе добуток…» класифікатор бачить як
        # write_cell, але слово «формул» — однозначна ознака apply_formula.
        # Якщо Tier 1 _extract_apply_formula не зможе побудувати формулу
        # (немає тригера для PRODUCT, чи неоднозначний range) — pipeline
        # впаде в Tier 2 LLM, який сформулює правильно.
        overrides = [
            ("apply_formula", [
                "формул",     # «формула», «формули», «формулу»
                "formula",
                "обчисли",    # «обчисли суму», «обчисли середнє»
                "calculate",
                "=sum", "=average", "=count", "=max", "=min", "=product",
                "=avg", "=if(",
            ]),
            ("create_chart", ["графік", "діаграм", "chart", "graph",
                              "візуаліз", "visualize", "visualise", "plot ", "plot.", "plot\n"]),
            ("insert_column", ["стовпчик перед", "стовпець перед", "колонку перед", "column before",
                               "порожній стовп", "порожній колон", "додати стовп", "додай стовп"]),
            ("clear_range",  ["очисти", "видали", "зітри", "clear"]),
            ("filter_data",  ["фільтр", "відфільтр", "filter"]),
            ("format_range", [
                "зафарбуй", "замалюй", "розфарбуй", "пофарбуй", "підсвіти",
                "жирн", "курсив", "підкресл", "кольоров",
                "червон", "зелен", "син", "жовт", "помаранч", "рожев", "фіолетов",
                "bold", "italic", "underline", "color",
            ]),
        ]
        for action, keywords in overrides:
            if classified_action != action and any(kw in q for kw in keywords):
                logger.info(f"[Keyword override] {classified_action} → {action} (keyword match)")
                return action

        # "порожн" for clear_range, but NOT when it's "порожній стовпець ПЕРЕД X" (= insert)
        if classified_action != "clear_range" and "порожн" in q:
            is_insert_context = "порожн" in q and any(w in q for w in ["перед", "після", "додат"])
            if not is_insert_context:
                logger.info(f"[Keyword override] {classified_action} → clear_range (порожн keyword)")
                return "clear_range"

        # fill_range: only override if there's a range-like context (стовпчик, діапазон, A1:B10)
        if classified_action != "fill_range" and any(kw in q for kw in ["заповни", "заповніть"]):
            has_range_context = any(w in q for w in [
                "стовп", "колонк", "рядо", "діапазон", "від", "до",
            ]) or re.search(r'[A-Za-z]\d+:[A-Za-z]\d+', q)
            if has_range_context:
                logger.info(f"[Keyword override] {classified_action} → fill_range (keyword + range context)")
                return "fill_range"

        return classified_action

    # ── Rewrite: перефразування незрозумілих запитів ──────────

    _REWRITE_ACTIONS_LIST = None  # lazily built

    @classmethod
    def _get_actions_list(cls) -> str:
        """Build actions list for rewrite prompt (cached)."""
        if cls._REWRITE_ACTIONS_LIST is None:
            lines = []
            for f in EXCEL_FUNCTIONS:
                params = ", ".join(f["required"])
                lines.append(f'- {f["name"]}({params}): {f["description"]}')
            cls._REWRITE_ACTIONS_LIST = "\n".join(lines)
        return cls._REWRITE_ACTIONS_LIST

    async def _rewrite_query(self, query: str) -> Optional[str]:
        """
        Tier 1.5: rewrite an ambiguous user query into a clear Excel command.

        Uses qwen3.5 with minimal tokens to rephrase the query so that
        the embedding classifier can match it with higher confidence.
        Returns rewritten query, or None on failure.
        """
        actions_list = self._get_actions_list()

        prompt = (
            f"Доступні Excel команди:\n{actions_list}\n\n"
            f"Запит користувача: \"{query}\"\n\n"
            f"Перепиши це як одну чітку команду для Excel. "
            f"Збережи всі числа, діапазони, назви стовпців та значення з оригіналу. "
            f"Тільки команду, без пояснень."
        )

        try:
            response = await self.client.chat(
                model=self.model,
                messages=[{"role": "user", "content": prompt}],
                think=False,
                options={
                    "temperature": 0.1,
                    "num_predict": 64,
                    "num_ctx": 1024,
                }
            )

            rewritten = (response["message"].get("content") or "").strip()
            # Clean think blocks just in case
            rewritten = re.sub(r'<think>.*?</think>', '', rewritten, flags=re.DOTALL).strip()
            rewritten = re.sub(r'<think>.*$', '', rewritten, flags=re.DOTALL).strip()

            tokens_used = response.get("eval_count", 0)

            if not rewritten or rewritten.lower() == query.lower():
                logger.info(f"[Rewrite] No improvement: '{rewritten}'")
                return None

            logger.info(
                f"[Rewrite] '{query}' → '{rewritten}' ({tokens_used} tokens)"
            )
            return rewritten

        except Exception as e:
            logger.warning(f"[Rewrite] Failed: {e}")
            return None

    def _build_tool_instruction(self, classification: dict) -> str:
        """
        Build a strong, detailed instruction for the LLM from classifier result.
        Replaces the old weak 'HINT' system.
        """
        action = classification["action"]
        confidence = classification["confidence"]
        matched_query = classification.get("matched_query", "")
        matched_params = classification.get("matched_params", {})
        top_matches = classification.get("top_matches", [])

        func_def = next((f for f in EXCEL_FUNCTIONS if f["name"] == action), None)
        if not func_def:
            return ""

        # Build required params description
        params_desc = []
        for p in func_def["required"]:
            p_info = func_def["parameters"].get(p, {})
            params_desc.append(f"  - {p}: {p_info.get('description', '')}")
        params_block = "\n".join(params_desc)

        lines = [
            f"\n\n## TOOL INSTRUCTION (from embedding classifier)",
            f"Best matching tool: **{action}**",
            f"Description: {func_def['description']}",
            f"Required parameters:",
            params_block,
            f"Closest example: \"{matched_query}\" → {action}({matched_params})",
            f"Confidence: {confidence:.0%}",
            f"",
            f"You MUST call the **{action}** tool with parameters extracted from the user's message.",
            f"If you cannot determine required parameters, respond with a short question asking the user to clarify.",
        ]

        # Show alternatives if confidence is lower
        if confidence < 0.65 and len(top_matches) > 1:
            alt_lines = []
            for m in top_matches[1:3]:
                if m["action"] != "no_action" and m["action"] != action:
                    alt_func = next((f for f in EXCEL_FUNCTIONS if f["name"] == m["action"]), None)
                    if alt_func:
                        alt_lines.append(f"  - {m['action']} ({m['confidence']:.0%}) — {alt_func['description']}")
            if alt_lines:
                lines.append(f"\nAlternative tools if {action} doesn't fit:")
                lines.extend(alt_lines)

        return "\n".join(lines)

    async def _validate_and_return_action(
        self,
        action_name: str,
        action_params: dict,
        tokens_used: int,
        *,
        tier: str = "regex",
        table_data: Optional[TableData] = None,
        selection: Optional[object] = None,
        reasoning_text: Optional[str] = None,
        query: Optional[str] = None,
    ) -> ExecuteResponse:
        """
        Валідація і повернення action_required відповіді.

        `tier` — звідки прийшли параметри:
           "regex"  — Tier 1/1.5/1.75 (regex витяг з user query, параметри явні)
           "llm"    — Tier 2 (LLM згенерував параметри, вищий ризик галюцинації)
           "doc"    — doc-extract (LLM згенерував таблицю з документа)

        Правило preview:
          - llm/doc → завжди requires_preview=True (показуємо картку)
          - regex  → requires_preview=True ЛИШЕ якщо є validation_warnings
        """
        # Auto-convert: write_cell з діапазоном → fill_range
        if action_name == "write_cell" and "cell" in action_params and ":" in str(action_params["cell"]):
            logger.info(f"Auto-convert write_cell → fill_range for range {action_params['cell']}")
            action_name = "fill_range"
            action_params = {"range": action_params["cell"], "value": action_params.get("value", "")}

        # Валідація: чи функція існує
        if action_name not in AVAILABLE_FUNCTION_NAMES:
            logger.warning(f"Unknown function: {action_name}")
            return ExecuteResponse(
                answer=f"Невідома функція: {action_name}",
                status="error",
                tokens_used=tokens_used,
                model_used=self.model
            )

        # Валідація обов'язкових параметрів
        func_def = next(f for f in EXCEL_FUNCTIONS if f["name"] == action_name)
        missing = [p for p in func_def["required"] if p not in action_params]
        if missing:
            logger.warning(f"Missing params for {action_name}: {missing}")
            return ExecuteResponse(
                answer=f"Відсутні обов'язкові параметри: {', '.join(missing)}",
                status="error",
                tokens_used=tokens_used,
                model_used=self.model
            )

        # AI-driven resolve для create_chart: якщо data_range="AUTO" або
        # chart_type="auto" — звертаємось до LLM (з heuristic fallback) щоб
        # обрати тип на основі реальних даних. Робиться ДО валідації, щоб
        # validator побачив уже фінальні параметри.
        chart_reasoning: Optional[str] = None
        if action_name == "create_chart":
            try:
                action_params = await self._resolve_chart_params(
                    action_params, table_data, query
                )
                chart_reasoning = action_params.pop("_chart_reasoning", None)
            except Exception as e:
                logger.warning(f"[AutoChart] resolve failed: {e}")
                # graceful: лишаємо params як є — validator чи executor
                # відобразять помилку звичайним шляхом

        reasoning = reasoning_text or (
            f"Створюю графік ({chart_reasoning})" if chart_reasoning
            else f"Виконую {action_name}"
        )

        # Dry-run валідація параметрів проти табличного контексту
        action_schema = ExcelActionSchema(
            action=action_name,
            params=action_params,
            reasoning=reasoning,
        )
        warnings_list: List[str] = []
        try:
            warnings_list = validate_action(
                action_schema, table_data=table_data, selection=selection
            )
        except Exception as e:
            logger.warning(f"[Validator] Exception: {e}")
            warnings_list = []

        # create_chart завжди показує preview, навіть для Tier 1 без warnings:
        # AI/heuristic міг обрати неочікуваний тип (scatter замість column),
        # користувач має побачити вибір з reasoning і мати змогу скасувати.
        force_preview_for = {"create_chart"}
        requires_preview = (
            (tier in ("llm", "doc"))
            or bool(warnings_list)
            or (action_name in force_preview_for)
        )

        if warnings_list:
            logger.info(
                f"[Validator] {action_name} warnings ({tier}): {warnings_list}"
            )

        # Package A: shadow-LLM пояснення для Tier-1 (regex). Для llm/doc відповідь
        # уже містить human-readable текст від моделі — дублювати не треба.
        answer_text = f"Виконую дію: {reasoning}"
        extra_tokens = 0
        if tier == "regex" and query:
            explanation = await self._generate_regex_explanation(
                query, action_name, action_params
            )
            if explanation:
                answer_text = explanation
                # Токени shadow-LLM не рахуємо як «витрачені на дію» — фіча прозора
                # для користувача. Але логуємо, щоб при потребі підрахувати.

        return ExecuteResponse(
            answer=answer_text,
            status="action_required",
            tokens_used=tokens_used + extra_tokens,
            model_used=self.model,
            action=action_schema,
            requires_preview=requires_preview,
            validation_warnings=warnings_list,
            tier=tier,
        )

    async def _validate_and_return_actions(
        self,
        actions_list: List[Dict],  # [{"action": name, "params": {...}, "reasoning": str?}]
        tokens_used: int,
        *,
        tier: str = "regex",
        table_data: Optional[TableData] = None,
        selection: Optional[object] = None,
        query: Optional[str] = None,
    ) -> ExecuteResponse:
        """
        Multi-action (composite) response. Викликається коли користувач просить
        «X і Y» одним реченням — фронтенд показує список у preview і виконує
        послідовно.

        `actions_list` — упорядкований список дій (перша виконується першою).
        """
        if not actions_list:
            return ExecuteResponse(
                answer="Немає дій для виконання",
                status="error",
                tokens_used=tokens_used,
                model_used=self.model,
            )

        schemas: List[ExcelActionSchema] = []
        all_warnings: List[str] = []

        for idx, item in enumerate(actions_list, start=1):
            a_name = item["action"]
            a_params = item.get("params", {}) or {}
            a_reason = item.get("reasoning") or f"Крок {idx}: {a_name}"

            if a_name not in AVAILABLE_FUNCTION_NAMES:
                return ExecuteResponse(
                    answer=f"Невідома функція: {a_name}",
                    status="error",
                    tokens_used=tokens_used,
                    model_used=self.model,
                )
            func_def = next(f for f in EXCEL_FUNCTIONS if f["name"] == a_name)
            missing = [p for p in func_def["required"] if p not in a_params]
            if missing:
                return ExecuteResponse(
                    answer=f"У кроці {idx} ({a_name}) відсутні параметри: {', '.join(missing)}",
                    status="error",
                    tokens_used=tokens_used,
                    model_used=self.model,
                )

            schema = ExcelActionSchema(action=a_name, params=a_params, reasoning=a_reason)
            schemas.append(schema)

            # Per-step dry-run
            try:
                step_warnings = validate_action(schema, table_data=table_data, selection=selection)
            except Exception as e:
                logger.warning(f"[Validator] Exception on step {idx}: {e}")
                step_warnings = []
            for w in step_warnings:
                all_warnings.append(f"(крок {idx}) {w}")

        # Composite завжди показуємо у preview (очевидний дорогий вплив)
        requires_preview = True
        reasoning_header = " + ".join(s.action for s in schemas)

        # Для composite лишаємо оригінальний tier, а якщо він "regex" / "llm" —
        # помічаємо відповідь як "composite" (це інформативніше для бейджа у UI).
        badge_tier = "composite" if tier in ("regex", "llm") else tier

        # Package A: shadow-LLM пояснення для regex-composite. Для llm-composite
        # відповідь вже прийшла від моделі — не перевизначаємо.
        answer_text = f"Виконую послідовність: {reasoning_header}"
        if tier == "regex" and query:
            composite_summary = " → ".join(s.action for s in schemas)
            explanation = await self._generate_regex_explanation(
                query,
                "composite",
                {"steps": composite_summary, "count": len(schemas)},
            )
            if explanation:
                answer_text = explanation

        return ExecuteResponse(
            answer=answer_text,
            status="action_required",
            tokens_used=tokens_used,
            model_used=self.model,
            action=schemas[0],        # backward-compat: перша дія у .action
            actions=schemas,          # повний список
            requires_preview=requires_preview,
            validation_warnings=all_warnings,
            tier=badge_tier,
        )

    def _try_composite_with_highlight(
        self,
        classified_action: str,
        query: str,
        request: ExecuteRequest,
    ) -> Optional[List[Dict]]:
        """
        Детектор composite: «видали X і зафарбуй їх кольором».

        Повертає список з 2-х дій [highlight..., clear_or_delete...] якщо:
          - primary дія = clear_matching_cells / delete_rows_matching
          - у query є highlight-тригер (зафарбуй/виділи/підсвіти/highlight)
          - у query є колір (червон/зелен/жовт/#RRGGBB/тощо)
          - regex-екстрактори повертають однакові (range + operator + value)
            для обох дій

        Порядок ВАЖЛИВИЙ: highlight ПЕРШИЙ, потім clear/delete — бо після
        destructive кроку матчити вже нема чого.
        """
        if classified_action not in ("clear_matching_cells", "delete_rows_matching"):
            return None

        ql = query.lower()
        highlight_triggers = ["зафарбуй", "зафарбувати", "виділи", "виділіть",
                              "підсвіти", "підсвітіть", "покрас", "фарбою",
                              "highlight", "paint"]
        if not any(t in ql for t in highlight_triggers):
            return None

        # Потрібен колір — використаємо існуючий _find_color
        from app.services.parameter_extractor import _find_color  # local import to avoid cycle
        color = _find_color(query)
        if not color:
            return None

        # Спочатку parse primary
        primary_params = extract_parameters(classified_action, query)
        if not primary_params:
            return None
        func_def = next((f for f in EXCEL_FUNCTIONS if f["name"] == classified_action), None)
        if not func_def:
            return None
        missing = [p for p in func_def["required"] if p not in primary_params or primary_params[p] is None]
        if missing:
            return None

        # Parse highlight (тим же operator+value, але потрібно знати range;
        # для delete_rows_matching range = весь, для clear — той самий що й у primary)
        if classified_action == "clear_matching_cells":
            hl_params = {
                "range": primary_params.get("range", "A:A"),
                "operator": primary_params.get("operator"),
                "color": color,
            }
            if "value" in primary_params:
                hl_params["value"] = primary_params["value"]
        else:  # delete_rows_matching
            col = primary_params.get("column", "A")
            hl_params = {
                "range": f"{col}:{col}",
                "operator": primary_params.get("operator"),
                "color": color,
            }
            if "value" in primary_params:
                hl_params["value"] = primary_params["value"]

        if not hl_params.get("operator"):
            return None

        return [
            {"action": "highlight_matching_cells", "params": hl_params,
             "reasoning": f"Крок 1: зафарбувати {color}"},
            {"action": classified_action, "params": primary_params,
             "reasoning": f"Крок 2: {classified_action}"},
        ]

    # ── Shared param type descriptions for Tier 2 prompt building ──
    _PARAM_TYPES = {
        "cell": "cell address like A1 or B5",
        "range": "range like A1:B10, A:A (column), 1:1 (row), A1:Z10000 (all)",
        "value": "the value the user wants (number or text)",
        "formula": "Excel formula starting with = (SUM, AVERAGE, MAX, MIN, COUNT, COUNTIF...)",
        "format_type": "one of: bold, italic, underline, fill",
        "color": "hex color: #FF0000=red, #00FF00=green, #0000FF=blue, #FFFF00=yellow",
        "column": "column letter like A, B, C",
        "ascending": "true or false",
        "chart_type": "one of: line, bar, column, pie, area",
        "data_range": "data range like A1:B10",
        "title": "chart title",
        "row_index": "row number",
        "start_cell": "starting cell like A1",
        "data": "2D array",
        "condition": "condition like >100, <50, =text",
    }

    async def _execute_with_llm(
        self,
        normalized_query: str,
        request: ExecuteRequest,
        tool_instruction: str = "",
        alternatives: Optional[list] = None,
    ) -> ExecuteResponse:
        """
        Tier 2: Focused JSON parameter extraction with multi-tool fallback.

        1. Try LLM extraction for the primary action.
        2. If it fails (bad JSON, missing params) AND there are alternatives →
           try regex extraction for each alternative, then LLM if needed.
        3. If everything fails → fall through to Tier 3.
        """
        # Extract primary action name from the instruction
        action_name = None
        if tool_instruction:
            m = re.search(r'Best matching tool: \*\*(\w+)\*\*', tool_instruction)
            if m:
                action_name = m.group(1)

        if not action_name:
            logger.warning("[Tier 2] No action in instruction, falling to Tier 3")
            return await self._execute_plain_chat(normalized_query, request)

        # ── Try primary action ──────────────────────────────
        result = await self._tier2_extract_for_action(
            action_name, normalized_query, request
        )
        if result is not None:
            return result

        # ── Multi-tool fallback: try alternatives ───────────
        if alternatives:
            logger.info(f"[Tier 2 Fallback] Primary {action_name} failed, trying alternatives: {alternatives}")
            for alt_action in alternatives:
                if alt_action == action_name or alt_action == "no_action":
                    continue

                # First: quick regex attempt for the alternative
                alt_params = extract_parameters(alt_action, normalized_query)
                if alt_params:
                    func_def = next((f for f in EXCEL_FUNCTIONS if f["name"] == alt_action), None)
                    if func_def:
                        missing = [p for p in func_def["required"] if p not in alt_params or alt_params[p] is None]
                        if not missing:
                            logger.info(f"[Tier 2 Fallback] Regex success for {alt_action}({alt_params})")
                            return await self._validate_and_return_action(
                                alt_action, alt_params, 0,
                                tier="regex",
                                table_data=request.table_data,
                                selection=request.selection,
                                query=normalized_query,
                            )

                # Then: LLM extraction for the alternative
                alt_result = await self._tier2_extract_for_action(
                    alt_action, normalized_query, request
                )
                if alt_result is not None:
                    logger.info(f"[Tier 2 Fallback] LLM success for alternative: {alt_action}")
                    return alt_result

            logger.info("[Tier 2 Fallback] All alternatives exhausted, falling to Tier 3")

        return await self._execute_plain_chat(normalized_query, request)

    async def _tier2_extract_for_action(
        self,
        action_name: str,
        normalized_query: str,
        request: ExecuteRequest,
    ) -> Optional[ExecuteResponse]:
        """
        Try LLM-based parameter extraction for a single action.
        Returns ExecuteResponse on success, None on failure (so caller can try next).
        """
        func_def = next((f for f in EXCEL_FUNCTIONS if f["name"] == action_name), None)
        if not func_def:
            return None

        params_lines = []
        for p in func_def["parameters"]:
            desc = self._PARAM_TYPES.get(p, "value")
            params_lines.append(f'  "{p}": ({desc})')

        query_hints = self._extract_query_hints(normalized_query, action_name)

        # ── Full table/selection context (з координатами A1, значеннями, діапазонами) ──
        # Раніше тут було лише "Table: N rows, columns: X, Y" — модель не бачила ані
        # значень, ані реальних діапазонів → вигадувала range=J:J там, де даних нема.
        # Тепер даємо такий самий багатий контекст, як для plain chat.
        table_ctx = ""
        try:
            table_ctx = TableContextBuilder.build(request.table_data, request.selection)
        except Exception as e:
            logger.warning(f"[Tier 2] TableContextBuilder failed: {e}")
            # Fallback to minimal context
            if request.table_data and request.table_data.headers:
                cols = ", ".join(request.table_data.headers[:10])
                n_rows = len(request.table_data.rows) if request.table_data.rows else 0
                table_ctx = f"Table: {n_rows} rows, columns: {cols}"
            if request.selection:
                table_ctx += f"\nSelected: {request.selection.address}"

        # KB context (tool patterns only)
        kb_context = ""
        try:
            kb_entries = await self.knowledge_base.retrieve(
                normalized_query, top_k=2, min_similarity=0.35
            )
            if kb_entries:
                tool_entries = [e for e in kb_entries if e["category"] == "tool_pattern"]
                if tool_entries:
                    kb_context = "\n".join(
                        f"Reference: {e['content']}" for e in tool_entries[:1]
                    )
        except Exception as e:
            logger.warning(f"[Tier 2] KB retrieval failed: {e}")

        # Stronger system prompt: forbid invented ranges, require use of visible data.
        # Package 2a: жорстка one-liner про межі таблиці на самому початку — LLM гірше
        # ігнорує обмеження з середини user-повідомлення, ніж з system prompt.
        bounds_hint = TableContextBuilder.bounds_hint(request.table_data)
        system_prompt_parts = [
            "You extract Excel action parameters. CRITICAL RULES:",
        ]
        if bounds_hint:
            system_prompt_parts.append(f"0. {bounds_hint}")
        system_prompt_parts.extend([
            "1. Use ONLY the cell addresses and data ranges that are EXPLICITLY VISIBLE "
            "in the 'Колонки' / 'Таблиця' context below. Never invent ranges like J:J "
            "if the table only has columns A–D.",
            "2. If the user's request does not clearly match this action's parameters, "
            "return an empty JSON object {} — another handler will take over.",
            "3. Prefer the narrowest range that satisfies the request (e.g. data range "
            "of one column, not whole column A:A, unless user explicitly asks for the "
            "whole column).",
            "4. Output strictly valid JSON with only the listed keys. No prose.",
        ])
        system_prompt = "\n".join(system_prompt_parts)

        prompt = (
            f'User request: "{normalized_query}"\n'
            f'Action: "{action_name}"\n'
            f'Return JSON with:\n'
            f'{chr(10).join(params_lines)}\n'
        )
        if query_hints:
            prompt += f'Hints: {query_hints}\n'
        if kb_context:
            prompt += f'{kb_context}\n'
        if table_ctx:
            prompt += f'\n── Table context ──\n{table_ctx}\n\n'
        prompt += (
            'Return ONLY valid JSON with actual values taken from the context above. '
            'No invented ranges. No extra keys.'
        )

        try:
            response = await self.client.chat(
                model=self.model,
                messages=[
                    {'role': 'system', 'content': system_prompt},
                    {'role': 'user', 'content': prompt},
                ],
                format='json',
                think=False,
                options={
                    'temperature': 0.1,
                    'num_ctx': 4096,
                    'num_predict': 256,
                }
            )
        except Exception as e:
            logger.error(f"[Tier 2] LLM call failed for {action_name}: {e}")
            return None

        answer_text = (response['message'].get('content') or '').strip()
        tokens_used = response.get('eval_count', 0)

        logger.info(f"[Tier 2] {action_name} JSON response: {answer_text[:300]}")

        if not answer_text:
            logger.warning(f"[Tier 2] Empty JSON for {action_name}")
            return None

        try:
            raw_params = json.loads(answer_text)
        except json.JSONDecodeError:
            logger.warning(f"[Tier 2] Invalid JSON for {action_name}: {answer_text[:200]}")
            return None

        if not isinstance(raw_params, dict):
            return None

        params = self._postprocess_params(action_name, raw_params, request)

        # Validate required params exist
        missing = [p for p in func_def["required"] if p not in params or params[p] is None]
        if missing:
            logger.warning(f"[Tier 2] {action_name} missing required params {missing} after extraction")
            return None

        logger.info(f"[Tier 2] Extracted params for {action_name}: {params}")
        return await self._validate_and_return_action(
            action_name, params, tokens_used,
            tier="llm",
            table_data=request.table_data,
            selection=request.selection,
            query=normalized_query,
        )

    @staticmethod
    def _extract_query_hints(query: str, action: str) -> str:
        """Extract meaning from Ukrainian keywords to help LLM with param extraction."""
        q = query.lower()
        hints = []

        # Value hints
        if 'нул' in q:
            hints.append('value=0 (нулями means zeros)')
        if 'одиниц' in q:
            hints.append('value=1')

        # Range hints
        if any(w in q for w in ['заголовк', 'шапк', 'header']):
            hints.append('range="1:1" (headers = first row)')
        if any(w in q for w in ['перший рядок', 'першу строку', 'first row']):
            hints.append('range="1:1"')
        if any(w in q for w in ['все', 'всю таблиц', 'всі дані']):
            hints.append('range="A1:Z10000" (all data)')

        # Formula hints
        if action == 'apply_formula':
            if any(w in q for w in ['середн', 'average', 'avg']):
                hints.append('formula should use AVERAGE, not SUM')
            elif any(w in q for w in ['максим', 'найбільш', 'max']):
                hints.append('formula should use MAX')
            elif any(w in q for w in ['мінім', 'найменш', 'min']):
                hints.append('formula should use MIN')
            elif any(w in q for w in ['кільк', 'порахуй скільки', 'count']):
                hints.append('formula should use COUNTA or COUNTIF')

        # Color hints
        if 'червон' in q:
            hints.append('color="#FF0000"')
        elif 'зелен' in q:
            hints.append('color="#00FF00"')
        elif 'син' in q:
            hints.append('color="#0000FF"')
        elif 'жовт' in q:
            hints.append('color="#FFFF00"')
        elif 'помаранч' in q:
            hints.append('color="#FFA500"')

        # Format hints
        if any(w in q for w in ['жирн', 'bold', 'товст']):
            hints.append('format_type="bold"')
        elif any(w in q for w in ['курсив', 'italic']):
            hints.append('format_type="italic"')
        elif any(w in q for w in ['зафарбуй', 'замалюй', 'розфарбуй', 'пофарбуй', 'червон', 'зелен', 'син', 'жовт']):
            hints.append('format_type="fill"')

        # Sort hints
        if any(w in q for w in ['спадан', 'зменш', 'descend']):
            hints.append('ascending=false')

        return ". ".join(hints)

    @staticmethod
    def _postprocess_params(action: str, params: dict, request) -> dict:
        """Fix common issues in LLM-extracted parameters."""
        clean = {}
        for k, v in params.items():
            # Skip empty strings and None
            if v is None or v == '' or v == 'null':
                continue
            clean[k] = v

        # Fix range: natural language → Excel range
        if 'range' in clean:
            rng = str(clean['range']).strip()
            r_lower = rng.lower()
            # Check if it's already a valid Excel range (A1:B10, A:A, 1:1, etc)
            is_valid_range = bool(re.match(
                r'^[A-Za-z]{1,3}\d*:[A-Za-z]{1,3}\d*$|^\d+:\d+$', rng
            ))
            if is_valid_range:
                clean['range'] = rng.upper()
            # "first row", "перший рядок" → "1:1"
            elif any(w in r_lower for w in ['first row', 'перший рядок', 'header', 'заголовк', 'перший', 'first']):
                clean['range'] = '1:1'
            # "all", "все" → large range
            elif any(w in r_lower for w in ['all', 'все', 'вся', 'entire', 'whole', 'всю', 'таблиц']):
                clean['range'] = 'A1:Z10000'
            # "selection" → use actual selection
            elif 'select' in r_lower or 'виділ' in r_lower:
                if request.selection:
                    clean['range'] = request.selection.address
            # Contains Cyrillic or other non-range text → use default
            elif re.search(r'[а-яА-ЯіІїЇєЄґҐ]', rng):
                clean['range'] = 'A1:Z10000'

        # Fix format_type normalization
        if 'format_type' in clean:
            ft = str(clean['format_type']).lower()
            if ft in ('color', 'fill', 'background', 'bg', 'заливка', 'колір'):
                clean['format_type'] = 'fill'
            elif ft in ('bold', 'жирний', 'жирним'):
                clean['format_type'] = 'bold'
            elif ft in ('italic', 'курсив'):
                clean['format_type'] = 'italic'
            elif ft in ('underline', 'підкреслення'):
                clean['format_type'] = 'underline'

        # Fix color: name → hex
        if 'color' in clean:
            c = str(clean['color']).lower().strip()
            # Remove 'default', 'none', etc
            if c in ('default', 'none', 'null', '', 'n/a'):
                del clean['color']
            else:
                color_map = {
                    'red': '#FF0000', 'червон': '#FF0000',
                    'green': '#00FF00', 'зелен': '#00FF00',
                    'blue': '#0000FF', 'син': '#0000FF',
                    'yellow': '#FFFF00', 'жовт': '#FFFF00',
                    'orange': '#FFA500', 'помаранч': '#FFA500',
                    'white': '#FFFFFF', 'біл': '#FFFFFF',
                    'black': '#000000', 'чорн': '#000000',
                    'pink': '#FFC0CB', 'рожев': '#FFC0CB',
                    'purple': '#800080', 'фіолетов': '#800080',
                    'gray': '#808080', 'сір': '#808080',
                    'cyan': '#00FFFF', 'блакитн': '#87CEEB',
                }
                if c.startswith('#') and len(c) == 7:
                    pass  # already hex
                else:
                    matched = False
                    for name, hex_code in color_map.items():
                        if name in c or c.startswith(name):
                            clean['color'] = hex_code
                            matched = True
                            break
                    if not matched:
                        del clean['color']  # remove invalid color

        # Fix column: must be a letter like A, B, C
        if 'column' in clean:
            col = str(clean['column']).strip().upper()
            if re.match(r'^[A-Z]{1,3}$', col):
                clean['column'] = col
            else:
                clean['column'] = 'A'  # default

        # Fix formula: ensure starts with =
        if 'formula' in clean:
            f = str(clean['formula']).strip()
            if f and not f.startswith('='):
                clean['formula'] = '=' + f
            # Fix empty formulas like "=SUM()" → "=SUM(A:A)"
            if re.match(r'^=\w+\(\)$', f):
                clean['formula'] = f.replace('()', '(A:A)')

        # Fix ascending: ensure boolean
        if 'ascending' in clean:
            v = clean['ascending']
            if isinstance(v, str):
                clean['ascending'] = v.lower() in ('true', '1', 'yes', 'так')

        return clean

    async def _execute_doc_to_table(
        self,
        normalized_query: str,
        request: ExecuteRequest,
    ) -> ExecuteResponse:
        """
        Програмне витягнення таблиці з документа → write_table дія.
        Без LLM — дані вже витягнуті при завантаженні файлу.
        """
        table_data = self.document_store.get_table_data()
        if not table_data:
            return ExecuteResponse(
                answer="У документі не знайдено табличних даних. "
                       "Підтримуються: XLSX, CSV, PDF (з таблицями), DOCX (з таблицями), TXT (з роздільниками).",
                status="error", tokens_used=0, model_used=self.model,
            )

        doc_info = self.document_store.get_current()
        logger.info(f"[Doc Extract] Returning pre-extracted table: {len(table_data)} rows from {doc_info.filename}")

        return await self._validate_and_return_action(
            "write_table", {"start_cell": "A1", "data": table_data}, 0,
            tier="doc",
            table_data=request.table_data,
            selection=request.selection,
            reasoning_text=f"Запис таблиці з документа {doc_info.filename}",
        )

    # =========================================================================
    # AI-driven chart type & range resolution (для create_chart)
    # =========================================================================
    # Якщо користувач каже просто «побудуй графік» — extractor ставить
    # data_range="AUTO" та chart_type="auto". У цьому блоці ми:
    #   1. Замінюємо AUTO range на реальні bounds table_data (A1:LR)
    #   2. Класифікуємо типи колонок (date / number / text / boolean)
    #   3. Питаємо LLM, який тип графіка обрати, з 5-ма sample rows
    #   4. На таймаут / помилку — fallback на евристику без LLM
    #   5. Записуємо reasoning у params['_chart_reasoning'] для UI

    @staticmethod
    def _col_letter_to_idx(letter: str) -> int:
        """A→0, B→1, Z→25, AA→26, ZZ→701. Повертає -1 якщо не літера."""
        s = (letter or "").upper().strip()
        if not s:
            return -1
        n = 0
        for ch in s:
            if not ch.isalpha():
                return -1
            n = n * 26 + (ord(ch) - ord('A') + 1)
        return n - 1

    @staticmethod
    def _idx_to_col_letter(n: int) -> str:
        """0→A, 25→Z, 26→AA, 701→ZZ."""
        if n < 0:
            n = 0
        s = ""
        n = n + 1
        while n > 0:
            n, r = divmod(n - 1, 26)
            s = chr(ord('A') + r) + s
        return s

    @staticmethod
    def _parse_a1_range(range_str: str):
        """
        Parse 'A1:C100' → (col_start_idx, row_start_idx, col_end_idx, row_end_idx),
        all 0-based (Excel-row 1 → idx 0). Підтримує:
          - 'A1' → (0,0,0,0)
          - 'A:A' → (0,None,0,None) — тільки колонки
          - '1:10' → (None,0,None,9) — тільки рядки
          - 'A1:C100' — звичайний діапазон
        Повертає None якщо парс не вдався.
        """
        if not range_str:
            return None
        s = range_str.replace(' ', '').strip()
        if ':' not in s:
            m = re.match(r'^([A-Za-z]+)(\d+)$', s)
            if not m:
                return None
            c = AIService._col_letter_to_idx(m.group(1))
            r = int(m.group(2)) - 1
            return (c, r, c, r)
        a, b = s.split(':', 1)
        m1 = re.match(r'^([A-Za-z]*)(\d*)$', a)
        m2 = re.match(r'^([A-Za-z]*)(\d*)$', b)
        if not m1 or not m2:
            return None
        c1 = AIService._col_letter_to_idx(m1.group(1)) if m1.group(1) else None
        r1 = int(m1.group(2)) - 1 if m1.group(2) else None
        c2 = AIService._col_letter_to_idx(m2.group(1)) if m2.group(1) else None
        r2 = int(m2.group(2)) - 1 if m2.group(2) else None
        return (c1, r1, c2, r2)

    @staticmethod
    def _resolve_auto_range(table_data: Optional[TableData]) -> str:
        """
        Визначає 'A1:LR' що покриває всі дані table_data + headers.
        Excel-row 1 = headers, далі rows. Якщо table_data відсутній —
        fallback 'A1:B10'.
        """
        if not table_data:
            return "A1:B10"
        headers = list(getattr(table_data, "headers", []) or [])
        rows = list(getattr(table_data, "rows", []) or [])
        n_cols = len(headers) if headers else (len(rows[0]) if rows else 1)
        n_rows = len(rows)
        if n_cols < 1:
            n_cols = 1
        if n_rows < 1:
            n_rows = 1
        last_col = AIService._idx_to_col_letter(n_cols - 1)
        last_row = n_rows + 1  # +1 на header row
        return f"A1:{last_col}{last_row}"

    @staticmethod
    def _slice_table_by_range(
        table_data: Optional[TableData],
        range_str: str,
    ):
        """
        Витягує (sub_headers, sub_rows) з table_data, що відповідають
        Excel-діапазону range_str. Excel-row 1 у моделі = table_data.headers,
        Excel-row N (N≥2) = table_data.rows[N-2].

        Якщо range покриває менше колонок — обрізаємо headers і кожен row.
        Якщо range починається з row≥2 — sub_rows пропорційно зміщуються;
        sub_headers беремо з відповідного зрізу table_data.headers (а не з
        першого data-row), бо це коректно для типового UX.
        """
        if not table_data:
            return ([], [])
        headers = list(getattr(table_data, "headers", []) or [])
        rows = list(getattr(table_data, "rows", []) or [])
        n_cols = len(headers) if headers else (len(rows[0]) if rows else 0)
        n_rows = len(rows)
        if n_cols == 0:
            return ([], [])

        parsed = AIService._parse_a1_range(range_str)
        if parsed is None:
            return (headers, rows)
        c1, r1, c2, r2 = parsed
        if c1 is None:
            c1 = 0
        if c2 is None:
            c2 = n_cols - 1
        if r1 is None:
            r1 = 0
        if r2 is None:
            r2 = n_rows  # включно з header row
        c1 = max(0, min(c1, n_cols - 1))
        c2 = max(0, min(c2, n_cols - 1))
        if c1 > c2:
            c1, c2 = c2, c1
        if r1 > r2:
            r1, r2 = r2, r1

        sub_headers = headers[c1:c2 + 1] if headers else []

        # Excel-row 1 (idx 0) → headers, Excel-row 2 (idx 1) → rows[0]
        data_r1 = max(0, r1 - 1)
        data_r2 = max(0, r2 - 1)
        sub_rows = []
        for row in rows[data_r1:data_r2 + 1]:
            sub_rows.append(row[c1:c2 + 1])
        return (sub_headers, sub_rows)

    @staticmethod
    def _classify_column_types(headers, rows_subset):
        """
        Для кожної колонки повертає тип: 'date' / 'number' / 'text' / 'boolean'.
        Дивимось на ≤30 непустих значень. Поріг — ≥70% майоріті в одному типі.
        """
        if not headers:
            return []
        n_cols = len(headers)
        sample = rows_subset[:30] if rows_subset else []
        date_pat = re.compile(
            r'^\d{4}-\d{1,2}-\d{1,2}'                         # 2025-01-15
            r'|^\d{1,2}[./]\d{1,2}[./]\d{2,4}$'                # 15.01.2025 or 1/15/25
            r'|^\d{1,2}\s+(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec'
            r'|січ|лют|бер|кві|тра|чер|лип|сер|вер|жов|лис|гру)',
            re.IGNORECASE,
        )
        out = []
        for ci in range(n_cols):
            vals = [
                row[ci] for row in sample
                if ci < len(row) and row[ci] is not None and row[ci] != ""
            ]
            if not vals:
                out.append("text")
                continue
            n_total = len(vals)
            n_num = n_date = n_bool = 0
            for v in vals:
                if isinstance(v, bool):
                    n_bool += 1
                    continue
                if isinstance(v, (int, float)):
                    n_num += 1
                    continue
                sv = str(v).strip()
                if date_pat.match(sv):
                    n_date += 1
                    continue
                try:
                    float(sv.replace(',', '.').replace(' ', ''))
                    n_num += 1
                except ValueError:
                    pass
            threshold = max(1, int(n_total * 0.7))
            if n_date >= threshold:
                out.append("date")
            elif n_num >= threshold:
                out.append("number")
            elif n_bool >= threshold:
                out.append("boolean")
            else:
                out.append("text")
        return out

    @staticmethod
    def _heuristic_chart_type(column_types, n_rows):
        """
        Швидка евристика на випадок коли LLM не вкладається в таймаут.
        Повертає (chart_type, columns, reason), де `columns` — список
        0-based індексів колонок (відносно вибраного діапазону), які
        треба передати в графік. None → беремо все.

        Pie вимагає рівно 2 колонок (категорія + значення) — інакше Excel
        просто намалює перший series. Тому для pie ми завжди намагаємось
        звузити до text+number.
        """
        if not column_types:
            return ("column", None, "тип за замовчуванням (пусті дані)")
        n_date = column_types.count("date")
        n_num = column_types.count("number")
        n_text = column_types.count("text")

        # helper: знайти перший index конкретного типу
        def first_idx(t):
            for i, ct in enumerate(column_types):
                if ct == t:
                    return i
            return None

        # Часовий ряд: дата + число → line, всі колонки
        if n_date >= 1 and n_num >= 1:
            return ("line", None, "часовий ряд (дата + числа)")
        # 1 категорія + 1 число, мало рядків → pie (звужуємо до пари)
        if n_text == 1 and n_num == 1 and 2 <= n_rows <= 8:
            cat_i = first_idx("text")
            val_i = first_idx("number")
            cols = sorted([cat_i, val_i]) if cat_i is not None and val_i is not None else None
            return ("pie", cols, "одна категорія + значення, мало рядків (частки цілого)")
        # 1 категорія + 1 число, багато → bar/column (всі колонки)
        if n_text == 1 and n_num == 1:
            if n_rows > 15:
                return ("bar", None, "багато категорій — горизонтальні стовпці краще читаються")
            return ("column", None, "категорії × значення")
        # 2+ числові колонки без тексту/дати → scatter
        if n_num >= 2 and n_text == 0 and n_date == 0:
            # Беремо перші 2 числові
            num_idx = [i for i, ct in enumerate(column_types) if ct == "number"][:2]
            return ("scatter", num_idx if len(num_idx) == 2 else None,
                    "дві числові колонки — діаграма розсіювання для кореляції")
        # Багато числових з категорією → column grouped
        if n_num >= 2 and (n_text >= 1 or n_date >= 1):
            return ("column", None, "кілька метрик у розрізі категорій")
        return ("column", None, "універсальний тип за замовчуванням")

    @staticmethod
    def _narrow_range_to_columns(orig_range: str, selected_col_indices):
        """
        Звужує прямокутний діапазон orig_range, лишаючи тільки колонки з
        selected_col_indices (0-based, ВІДНОСНО початку orig_range).

        Якщо колонки несуміжні — повертаємо прямокутник, що ОБРАМЛЯЄ всі обрані
        (включно з пропусками). Excel обробить це коректно — series, які не в
        списку, просто не покажуться, але axis залишиться. Це компроміс перед
        повноцінною підтримкою множинних діапазонів (Sheet1!A:A,C:C), яку
        Office.js підтримує тільки через addAxes/series API.
        """
        if not selected_col_indices:
            return orig_range
        parsed = AIService._parse_a1_range(orig_range)
        if parsed is None:
            return orig_range
        c1, r1, c2, r2 = parsed
        if c1 is None:
            c1 = 0
        if c2 is None:
            c2 = c1
        # Абсолютні індекси
        valid = [c1 + i for i in selected_col_indices if 0 <= c1 + i <= c2]
        if not valid:
            return orig_range
        new_c1 = min(valid)
        new_c2 = max(valid)
        if new_c1 == c1 and new_c2 == c2:
            return orig_range  # без змін
        # Будуємо новий A1
        col_a = AIService._idx_to_col_letter(new_c1)
        col_b = AIService._idx_to_col_letter(new_c2)
        row_a = (r1 + 1) if r1 is not None else 1
        if r2 is not None:
            return f"{col_a}{row_a}:{col_b}{r2 + 1}"
        return f"{col_a}{row_a}:{col_b}{row_a}"

    async def _choose_chart_type_llm(
        self,
        query: str,
        headers,
        column_types,
        sample_rows,
        lang: str,
    ):
        """
        Просимо LLM обрати ОДИН тип з [line, bar, column, pie, area, scatter]
        на основі headers + типів + 5 sample rows. Повертає (chart_type, reason)
        або None при таймауті/помилці. Caller робить fallback на heuristic.
        """
        if not settings.AUTO_CHART_ENABLED:
            return None

        cols_lines = []
        for h, t in zip(headers or [], column_types or []):
            cols_lines.append(f"  - «{h}» ({t})")
        cols_block = "\n".join(cols_lines) if cols_lines else "  (no columns)"

        sample_lines = []
        for row in (sample_rows or [])[:settings.AUTO_CHART_SAMPLE_ROWS]:
            cells = []
            for v in row:
                sv = str(v) if v is not None else ""
                if len(sv) > 30:
                    sv = sv[:27] + "…"
                cells.append(sv)
            sample_lines.append("  | " + " | ".join(cells) + " |")
        sample_block = "\n".join(sample_lines) if sample_lines else "  (no rows)"

        if lang == "en":
            system_prompt = (
                "You choose the best chart for given Excel data and user intent.\n"
                "Output STRICT JSON with these fields:\n"
                '  "chart_type": ONE of "line"|"bar"|"column"|"pie"|"area"|"scatter"\n'
                '  "columns":    array of 0-based column indices to USE for the chart '
                '(from the list below), e.g. [0, 2]. Use this to EXCLUDE irrelevant columns. '
                'If all columns are relevant, return [].\n'
                '  "reason":     short reason, max 15 words\n'
                "RULES:\n"
                "- pie REQUIRES exactly 2 columns: 1 categorical + 1 numeric. "
                "ALWAYS specify columns for pie.\n"
                "- scatter REQUIRES exactly 2 numeric columns. ALWAYS specify columns.\n"
                "- line for time-series (date column + numeric); ≤8 rows of category+value → pie; "
                "many categories → bar (horizontal); category × numbers → column; "
                "2 numeric → scatter; cumulative trends → area.\n"
                "- Read the user's query carefully — it tells you WHICH columns matter."
            )
        else:
            system_prompt = (
                "Ти обираєш найкращий графік для табличних даних Excel і наміру користувача.\n"
                "Поверни СТРОГО JSON з полями:\n"
                '  "chart_type": РІВНО ОДИН з "line"|"bar"|"column"|"pie"|"area"|"scatter"\n'
                '  "columns":    масив 0-based індексів колонок, які треба ВЗЯТИ для графіка '
                '(зі списку нижче), напр. [0, 2]. Використовуй щоб ВИКЛЮЧИТИ неприпустимі колонки. '
                'Якщо всі колонки релевантні — поверни [].\n'
                '  "reason":     коротка причина українською, макс 15 слів\n'
                "ПРАВИЛА:\n"
                "- pie ВИМАГАЄ рівно 2 колонки: 1 категорія + 1 число. "
                "ЗАВЖДИ вкажи columns для pie.\n"
                "- scatter ВИМАГАЄ рівно 2 числові колонки. ЗАВЖДИ вкажи columns.\n"
                "- line для часових рядів (дата + число); ≤8 рядків категорія+значення → pie; "
                "багато категорій → bar (горизонт.); категорія × числа → column; "
                "2 числові → scatter; накопичувальні тренди → area.\n"
                "- УВАЖНО читай запит користувача — він каже ЯКІ колонки потрібні."
            )

        # Indexed columns block — щоб LLM міг точно посилатись на 0,1,2,...
        cols_lines_indexed = []
        for i, (h, t) in enumerate(zip(headers or [], column_types or [])):
            cols_lines_indexed.append(f"  [{i}] «{h}» ({t})")
        cols_indexed_block = "\n".join(cols_lines_indexed) if cols_lines_indexed else "  (no columns)"

        user_prompt = (
            f"User query: {query}\n\n"
            f"Available columns (use indices in 'columns' field):\n{cols_indexed_block}\n\n"
            f"Sample rows ({len(sample_rows or [])}):\n{sample_block}"
        )

        try:
            response = await asyncio.wait_for(
                self.client.chat(
                    model=self.model,
                    messages=[
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": user_prompt},
                    ],
                    think=False,
                    format="json",
                    options={
                        "temperature": 0.2,
                        "num_ctx": 2048,
                        "num_predict": settings.AUTO_CHART_MAX_TOKENS,
                    },
                ),
                timeout=settings.AUTO_CHART_TIMEOUT_SEC,
            )
        except asyncio.TimeoutError:
            logger.info(
                f"[AutoChart] LLM timeout ({settings.AUTO_CHART_TIMEOUT_SEC}s) → heuristic fallback"
            )
            return None
        except Exception as e:
            logger.warning(f"[AutoChart] LLM error: {e}")
            return None

        raw = (response.get("message", {}).get("content") or "").strip()
        raw = re.sub(r"<think>.*?</think>", "", raw, flags=re.DOTALL).strip()
        # Зняти можливий ```json fence
        raw_clean = re.sub(r"^```(?:json)?\s*", "", raw.strip())
        raw_clean = re.sub(r"\s*```$", "", raw_clean).strip()
        try:
            data = json.loads(raw_clean)
        except Exception:
            m = re.search(r"\{[^{}]*\}", raw, re.DOTALL)
            if not m:
                logger.warning(f"[AutoChart] Cannot parse LLM JSON: {raw[:200]}")
                return None
            try:
                data = json.loads(m.group(0))
            except Exception:
                logger.warning(f"[AutoChart] JSON parse failed: {raw[:200]}")
                return None

        ct = str(data.get("chart_type", "")).strip().lower()
        valid = {"line", "bar", "column", "pie", "area", "scatter"}
        if ct not in valid:
            logger.warning(f"[AutoChart] Invalid type from LLM: {ct!r}")
            return None
        reason = str(data.get("reason", "")).strip()
        # Обрізаємо markdown і надмірну балакучість
        reason = re.sub(r"\*\*([^*]+)\*\*", r"\1", reason)
        reason = re.sub(r"\*([^*]+)\*", r"\1", reason)
        if len(reason) > 200:
            reason = reason[:197] + "…"

        # columns: список 0-based індексів. Очищаємо від невалідних.
        n_cols = len(headers or [])
        raw_cols = data.get("columns")
        cols = None
        if isinstance(raw_cols, list):
            cleaned = []
            for v in raw_cols:
                try:
                    iv = int(v)
                except (TypeError, ValueError):
                    continue
                if 0 <= iv < n_cols and iv not in cleaned:
                    cleaned.append(iv)
            if cleaned:
                cols = sorted(cleaned)

        # Pie без явних columns — спробуємо вгадати з типів
        if ct == "pie" and not cols and column_types:
            txt_idx = next((i for i, t in enumerate(column_types) if t == "text"), None)
            num_idx = next((i for i, t in enumerate(column_types) if t == "number"), None)
            if txt_idx is not None and num_idx is not None:
                cols = sorted([txt_idx, num_idx])
                logger.info(f"[AutoChart] Pie: auto-picked text+number columns {cols}")

        # Scatter — переконуємось що рівно 2 числові
        if ct == "scatter" and column_types:
            num_idx = [i for i, t in enumerate(column_types) if t == "number"]
            if not cols or len(cols) != 2 or any(column_types[i] != "number" for i in cols):
                if len(num_idx) >= 2:
                    cols = num_idx[:2]
                    logger.info(f"[AutoChart] Scatter: forced 2 numeric columns {cols}")

        logger.info(f"[AutoChart] LLM chose: type={ct}, cols={cols} — {reason}")
        return (ct, cols, reason)

    async def _resolve_chart_params(
        self,
        params: dict,
        table_data: Optional[TableData],
        query: Optional[str],
    ) -> dict:
        """
        Розрезолвити sentinel-значення 'AUTO' (data_range) та 'auto' (chart_type)
        у конкретні значення на основі table_data + LLM/heuristic.

        Повертає НОВИЙ dict params (без mutation вхідного). Додає
        '_chart_reasoning' з людським поясненням для UI; caller може
        витягнути та помістити в reasoning_text.
        """
        p = dict(params or {})
        raw_range = str(p.get("data_range", "") or "")
        raw_type = str(p.get("chart_type", "") or "").lower()
        reasoning_parts = []

        # 1. Resolve range
        if raw_range.upper() == "AUTO" or not raw_range:
            if table_data:
                resolved_range = self._resolve_auto_range(table_data)
                reasoning_parts.append(f"діапазон={resolved_range} (вся таблиця)")
            else:
                resolved_range = "A1:B10"
                reasoning_parts.append("діапазон=A1:B10 (немає даних)")
            p["data_range"] = resolved_range
        else:
            # Користувач вказав явно — нічого не міняємо, лише логуємо
            pass

        # 2. Resolve chart_type AND optionally narrow columns
        valid_types = {"line", "bar", "column", "pie", "area", "scatter"}
        if raw_type == "auto" or raw_type not in valid_types:
            sub_headers, sub_rows = (
                self._slice_table_by_range(table_data, p["data_range"])
                if table_data else ([], [])
            )
            col_types = self._classify_column_types(sub_headers, sub_rows)
            n_rows = len(sub_rows)

            llm_lang = _detect_lang(query or "") if query else "uk"
            llm_result = await self._choose_chart_type_llm(
                query or "", sub_headers, col_types, sub_rows, llm_lang
            )
            if llm_result:
                chart_type, sel_cols, reason = llm_result
                reasoning_parts.append(f"тип={chart_type} (AI: {reason})")
            else:
                chart_type, sel_cols, reason = self._heuristic_chart_type(col_types, n_rows)
                reasoning_parts.append(f"тип={chart_type} (евристика: {reason})")
            p["chart_type"] = chart_type

            # Narrow data_range до релевантних колонок, якщо AI/heuristic їх вказав
            if sel_cols and sub_headers:
                new_range = self._narrow_range_to_columns(p["data_range"], sel_cols)
                if new_range != p["data_range"]:
                    chosen_names = [sub_headers[i] for i in sel_cols if i < len(sub_headers)]
                    reasoning_parts.append(
                        f"колонки={'×'.join(chosen_names)} ({new_range})"
                    )
                    p["data_range"] = new_range

        # ---------- helper: побудувати ranges для конкретних колонок ----------
        def _build_col_ranges(orig_range_str, indices_in_subset):
            """
            indices_in_subset — 0-based індекси відносно sub_headers (в межах orig_range).
            Повертає список A1-діапазонів («C1:C13», «B1:B13», ...) — по одному
            на кожну колонку, у вказаному порядку. Header-рядок ВКЛЮЧЕНИЙ
            (Excel сам зрозуміє його як підпис series).
            """
            parsed = AIService._parse_a1_range(orig_range_str)
            if parsed is None:
                return []
            c1, r1, c2, r2 = parsed
            if c1 is None:
                c1 = 0
            if r1 is None:
                r1 = 0
            if r2 is None:
                r2 = r1
            out = []
            for idx in indices_in_subset:
                abs_col = c1 + idx
                if c2 is not None and abs_col > c2:
                    continue
                col_letter = AIService._idx_to_col_letter(abs_col)
                out.append(f"{col_letter}{r1 + 1}:{col_letter}{r2 + 1}")
            return out

        # 3. Post-resolve narrowing для pie/scatter навіть з ЯВНИМ типом.
        # Користувач каже «кругова» зі всією таблицею (3+ колонок) → pie зробить
        # некоректну візуалізацію. Намагаємося звузити до 1 категорії + 1 число
        # (для pie) або 2 числових (для scatter).
        final_type = str(p.get("chart_type", "") or "").lower()
        if final_type in {"pie", "scatter"}:
            sub_headers, sub_rows = (
                self._slice_table_by_range(table_data, p["data_range"])
                if table_data else ([], [])
            )
            if sub_headers and len(sub_headers) > 2:
                col_types = self._classify_column_types(sub_headers, sub_rows)
                pick = None
                if final_type == "pie":
                    # Для pie кращою категорією є та text-колонка, де НАЙМЕНШЕ
                    # унікальних значень — це означає, що дані вже згруповані
                    # за смислом (товар: 4 унікальні з 12 → справжня категорія;
                    # місяць: 12 унікальних з 12 → просто labels, не для pie).
                    text_idxs = [
                        i for i, t in enumerate(col_types) if t in ("text", "date")
                    ]
                    cat_idx = None
                    if text_idxs:
                        def uniq_count(ci):
                            vals = set()
                            for row in sub_rows:
                                if ci < len(row) and row[ci] is not None and row[ci] != "":
                                    vals.add(str(row[ci]))
                            return len(vals) or 999  # 0 → put last
                        # Беремо text-колонку з МІНІМУМОМ унікальних. При нічиїй —
                        # лівішу (стабільність). Виключаємо колонки де всі унікальні
                        # (≥80% унікальності — це labels, а не категорія).
                        n = len(sub_rows) or 1
                        candidates = [
                            (uniq_count(ci), ci) for ci in text_idxs
                            if uniq_count(ci) < n * 0.8 or n <= 8
                        ]
                        if candidates:
                            candidates.sort()
                            cat_idx = candidates[0][1]
                        else:
                            cat_idx = text_idxs[0]
                    num_idx = next(
                        (i for i, t in enumerate(col_types) if t == "number"),
                        None,
                    )
                    if cat_idx is not None and num_idx is not None:
                        pick = sorted([cat_idx, num_idx])
                elif final_type == "scatter":
                    nums = [i for i, t in enumerate(col_types) if t == "number"]
                    if len(nums) >= 2:
                        pick = nums[:2]
                if pick:
                    new_range = self._narrow_range_to_columns(p["data_range"], pick)
                    if new_range != p["data_range"]:
                        chosen_names = [sub_headers[i] for i in pick if i < len(sub_headers)]
                        reasoning_parts.append(
                            f"звужено для {final_type}: {'×'.join(chosen_names)} ({new_range})"
                        )
                        p["data_range"] = new_range

        # 4. Генерація окремих category_range / values_range для коректної
        # роботи Excel chart.series API. Це критично:
        #  - Excel sheet.charts.add() з ChartSeriesBy.columns припускає, що
        #    ПЕРША колонка діапазону = labels (categories). Якщо у нас
        #    діапазон B1:C13 де B=число, C=текст, Excel прийме B як labels
        #    (числа!) і pie вийде безглуздим.
        #  - Розв'язання: передаємо category і values як ОКРЕМІ діапазони,
        #    кожен — одна колонка. excel-actions.js буде використовувати
        #    chart.series.setXAxisValues() для коректної прив'язки.
        #
        # Працює для будь-якого final_type ∈ {pie, bar, column, line, scatter},
        # коли в фінальному data_range рівно 2 колонки і їх типи коректні.
        if final_type in {"pie", "bar", "column", "line", "scatter"}:
            final_headers, final_rows = (
                self._slice_table_by_range(table_data, p["data_range"])
                if table_data else ([], [])
            )
            if final_headers and len(final_headers) == 2:
                final_types = self._classify_column_types(final_headers, final_rows)
                cat_idx = val_idx = None
                if final_type == "scatter":
                    if final_types == ["number", "number"]:
                        cat_idx, val_idx = 0, 1  # X, Y
                else:
                    # category-перша, value-друга (text/date → category)
                    for i, t in enumerate(final_types):
                        if t in ("text", "date") and cat_idx is None:
                            cat_idx = i
                        elif t == "number" and val_idx is None:
                            val_idx = i
                    # Якщо обидві числові — лишаємо як є (не генеруємо
                    # окремі ranges, Excel впорається з base orientation)
                if cat_idx is not None and val_idx is not None and cat_idx != val_idx:
                    col_ranges = _build_col_ranges(p["data_range"], [cat_idx, val_idx])
                    if len(col_ranges) == 2:
                        if final_type == "scatter":
                            p["x_values_range"] = col_ranges[0]
                            p["values_range"] = col_ranges[1]
                        else:
                            p["category_range"] = col_ranges[0]
                            p["values_range"] = col_ranges[1]
                        reasoning_parts.append(
                            f"category={col_ranges[0]}, values={col_ranges[1]}"
                        )

        if reasoning_parts:
            p["_chart_reasoning"] = "; ".join(reasoning_parts)

        return p

    async def _generate_regex_explanation(
        self,
        query: str,
        action_name: str,
        params: dict,
    ) -> Optional[str]:
        """
        Package A: shadow-LLM explanation for Tier-1 regex matches.

        Regex точно розпізнав команду → залишаємо action як є, але додатково
        питаємо LLM: «опиши людською, що зараз буде зроблено». Юзер отримує
        контекстне пояснення замість canned "Виконую дію: delete_rows_matching".

        Returns:
            str: коротке речення-пояснення (≤25 слів)
            None: таймаут, помилка, фіча вимкнена → caller падає на canned текст
        """
        if not settings.REGEX_EXPLAIN_ENABLED:
            return None

        lang = _detect_lang(query)

        # Короткий опис параметрів — без JSON-шуму, щоб модель зрозуміла контекст
        param_lines = []
        for k, v in (params or {}).items():
            if isinstance(v, (list, dict)):
                # для data / коментаря — скорочуємо
                s = str(v)
                if len(s) > 80:
                    s = s[:77] + "…"
                param_lines.append(f"{k}={s}")
            else:
                param_lines.append(f"{k}={v}")
        params_summary = "; ".join(param_lines) if param_lines else "без параметрів"

        if lang == "en":
            system_prompt = (
                "You explain Excel actions in a single friendly sentence. "
                "Rules: English only, max 25 words, no markdown, no lists, "
                "no action code names (write_cell → 'write value to cell'), "
                "no 'I will' / 'going to' boilerplate — just state what happens. "
                "Do NOT ask for confirmation."
            )
        else:
            system_prompt = (
                "Ти коротко пояснюєш Excel-дії одним природним реченням. "
                "Правила: українська мова, максимум 25 слів, без markdown, "
                "без списків, без технічних назв дій (write_cell → «записую значення в клітинку»), "
                "без фраз «Я виконаю» / «Зараз буде» — просто констатуй, що станеться. "
                "НЕ проси підтвердження."
            )

        user_prompt = (
            f"Запит користувача: «{query}»\n"
            f"Дія: {action_name}\n"
            f"Параметри: {params_summary}"
        )

        try:
            response = await asyncio.wait_for(
                self.client.chat(
                    model=self.model,
                    messages=[
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": user_prompt},
                    ],
                    think=False,
                    options={
                        "temperature": 0.3,
                        "num_ctx": 1024,
                        "num_predict": settings.REGEX_EXPLAIN_MAX_TOKENS,
                    },
                ),
                timeout=settings.REGEX_EXPLAIN_TIMEOUT_SEC,
            )
        except asyncio.TimeoutError:
            logger.info(
                f"[RegexExplain] Timeout ({settings.REGEX_EXPLAIN_TIMEOUT_SEC}s) → canned fallback"
            )
            return None
        except Exception as e:
            logger.warning(f"[RegexExplain] LLM error: {e}")
            return None

        text = (response.get("message", {}).get("content") or "").strip()
        # Захист від think-блоків та markdown
        text = re.sub(r"<think>.*?</think>", "", text, flags=re.DOTALL).strip()
        text = re.sub(r"<think>.*$", "", text, flags=re.DOTALL).strip()
        # Прибираємо inline-markdown: **bold**, *italic*, __bold__, _italic_, `code`
        text = re.sub(r"\*\*([^*]+)\*\*", r"\1", text)
        text = re.sub(r"__([^_]+)__", r"\1", text)
        text = re.sub(r"\*([^*]+)\*", r"\1", text)
        text = re.sub(r"`([^`]+)`", r"\1", text)
        text = text.strip("`* _\n")
        # Однорядкова версія (видаляємо зайві переноси)
        text = re.sub(r"\s+", " ", text)
        # Захист від надмірної балакучості
        if len(text) > 240:
            text = text[:237] + "…"
        if not text:
            return None
        logger.info(f"[RegexExplain] Generated: {text[:120]}")
        return text

    async def _try_react_first(
        self,
        normalized_query: str,
        request: ExecuteRequest,
    ) -> Optional[ExecuteResponse]:
        """
        Run the ReACT loop. Returns:
          - ExecuteResponse with composite preview if a plan was built
          - None if the loop failed / produced no plan (caller falls back)

        Wraps `_validate_and_return_actions` so warnings/preview UX are
        identical to other multi-action paths. Tier label = "react".
        """
        try:
            result = await self.react.run(
                normalized_query,
                request.table_data,
                workbook_id=getattr(request, "workbook_id", None),
                workbook_index=self.workbook_index,
            )
        except Exception as e:
            logger.warning(f"[ReACT] Executor crashed: {e}")
            return None

        if not result.plan:
            logger.info(
                f"[ReACT] No plan ({result.abort_reason or 'empty'}, "
                f"{result.total_iterations} steps)"
            )
            return None

        logger.info(
            f"[ReACT] Plan ready: {len(result.plan)} action(s), "
            f"{result.total_iterations} steps, "
            f"final_msg={result.final_message!r}"
        )

        # ── Hand off to the existing composite-preview infrastructure ──
        # All write actions go through validate_and_return_actions, which
        # gives us per-action validation, preview-card grouping, and the
        # composite undo snapshot on the client.
        response = await self._validate_and_return_actions(
            result.plan, 0,
            tier="react",
            table_data=request.table_data,
            selection=request.selection,
            query=normalized_query,
        )

        # Replace the canned "Виконую N дій" with the agent's actual summary
        # when we have one — gives a much more informative preview header.
        if result.final_message:
            response.answer = result.final_message
        elif settings.REACT_VERBOSE:
            # In verbose mode, surface the chain-of-thought as a compact
            # one-liner so the user can see what the agent figured out.
            thoughts = [
                s.thought for s in result.steps
                if s.thought and not s.parse_error
            ]
            if thoughts:
                # Last thought is usually the most informative
                response.answer = f"Агент: {thoughts[-1][:200]}"

        # Attach full ReACT trace for the UI panel. Frontend reads
        # response.react_trace to render the «think → tool → observe» chain
        # as an expandable block in the preview card.
        try:
            response.react_trace = self.react.serialise_trace(result)
        except Exception as e:
            logger.warning(f"[ReACT] trace serialise failed: {e}")

        return response

    @staticmethod
    def _extract_cell_facts(query: str, table_data: Optional[TableData]) -> str:
        """
        Знаходить у запиті cell-refs (D3, A1, B12...) і повертає рядок з ТОЧНИМИ
        поточними значеннями цих клітинок з table_data. Повертає порожній
        рядок якщо комірок не знайдено або table_data пустий.

        Вирішує проблему: коли користувач питає «що в D3», LLM на Tier 3
        міг брати значення з history (попередній fill_range action), а не з
        реального table_data → відповідав неправдиво. З цими «довіреними
        фактами» модель отримує ground-truth перед усім іншим контекстом.

        Excel-row 1 у моделі = headers, Excel-row N (N≥2) = rows[N-2].
        """
        if not table_data or not query:
            return ""
        headers = list(getattr(table_data, "headers", []) or [])
        rows = list(getattr(table_data, "rows", []) or [])
        if not headers and not rows:
            return ""

        n_cols = len(headers) if headers else (len(rows[0]) if rows else 0)
        n_data_rows = len(rows)

        # Знаходимо cell-refs: A1..ZZZ9999999, але виключаємо range parts (A1:B2)
        # за allgreedy-приключенням, потім фільтруємо.
        # Захищаємось від cell-refs всередині розмов про колонки/рядки —
        # тут шукаємо саме адреси клітинок, не «стовпчик A» і не «рядок 5».
        cell_pattern = re.compile(r'\b([A-Za-z]{1,3})(\d{1,7})\b')
        seen = set()
        facts = []
        for m in cell_pattern.finditer(query):
            col_letter = m.group(1).upper()
            row_num = int(m.group(2))
            key = f"{col_letter}{row_num}"
            if key in seen:
                continue
            seen.add(key)

            # 0-based індекси
            col_idx = AIService._col_letter_to_idx(col_letter)
            if col_idx < 0 or col_idx >= n_cols:
                continue
            if row_num < 1:
                continue

            if row_num == 1:
                # Header row
                value = headers[col_idx] if col_idx < len(headers) else ""
                role = "заголовок"
            else:
                data_idx = row_num - 2
                if data_idx < 0 or data_idx >= n_data_rows:
                    facts.append(f"  {key} = (порожня — поза межами даних)")
                    continue
                row = rows[data_idx] if data_idx < len(rows) else []
                value = row[col_idx] if col_idx < len(row) else None
                role = "значення"

            # Format value compactly
            if value is None or value == "":
                facts.append(f"  {key} = (порожня)")
            elif isinstance(value, (int, float)) and not isinstance(value, bool):
                facts.append(f"  {key} = {value} ({role})")
            elif isinstance(value, bool):
                facts.append(f"  {key} = {'TRUE' if value else 'FALSE'} ({role})")
            else:
                sv = str(value)
                if len(sv) > 200:
                    sv = sv[:197] + "…"
                facts.append(f'  {key} = "{sv}" ({role})')

            # Захист від надмірного контексту — не більше 8 фактів
            if len(facts) >= 8:
                break

        return "\n".join(facts)

    async def _execute_plain_chat(
        self,
        normalized_query: str,
        request: ExecuteRequest,
    ) -> ExecuteResponse:
        """
        Tier 3: Plain LLM chat WITHOUT tools parameter.
        Used for questions, analysis, and as fallback when tools break the model.
        """
        # ── Language detection (simple, robust) ────────────────────
        # Qwen 4B часто ігнорує soft instruction «відповідай мовою запиту»
        # і падає на мову system prompt. Тому детектимо мову явно і
        # формулюємо system prompt на тій же мові + hard instruction.
        lang = _detect_lang(normalized_query)

        if lang == "en":
            system_content = (
                "You are an Excel AI assistant. Answer data questions, analyze "
                "tables, suggest formulas, and give practical advice. Be concise.\n"
                "CRITICAL: Respond in English only — the user wrote in English.\n\n"
                "WHEN USER ASKS FOR GENERATION / CONDITIONAL / MERGE:\n"
                "- Generate a sequence (Fibonacci, random, alphabet, 30 values …) → "
                "give ONE ready-to-paste Excel formula (e.g. `=RANDBETWEEN(0,1)`, "
                "`=SEQUENCE(15,1,1,1)`, `=CHAR(64+ROW())`). The user can paste it "
                "via the ƒx button.\n"
                "- Conditional delete («delete rows where value<10», «remove zeros») → "
                "explain briefly that auto-delete by condition is not supported; "
                "suggest a FILTER/IF formula and Remove Duplicates workflow.\n"
                "- Merge cells → explain it is not available as a tool; suggest "
                "manual Home → Merge & Center.\n"
                "- NEVER give vague step-by-step prose when a single formula works.\n\n"
                "RESPONSE FORMATTING (Markdown):\n"
                "- Use **bold** for key terms and numbers.\n"
                "- Use bullet lists (- item) for insights or steps.\n"
                "- Use `##` headings for sections (e.g. ## Summary, ## Insights, ## Recommendations).\n"
                "- Wrap Excel formulas in `inline code`, e.g. `=SUM(A1:A10)`.\n"
                "- Longer formulas or code go in ```excel ... ``` blocks.\n"
                "- No HTML tags. Output real Markdown, not literal asterisks."
            )
        else:
            system_content = (
                "Ти — Excel AI асистент. Відповідай на питання про дані, "
                "аналізуй таблиці, пропонуй формули та давай поради. Будь стислим.\n"
                "ВАЖЛИВО: Відповідай українською — користувач написав українською.\n\n"
                "КОЛИ КОРИСТУВАЧ ПРОСИТЬ ГЕНЕРАЦІЮ / УМОВНЕ ВИДАЛЕННЯ / ОБʼЄДНАННЯ:\n"
                "- Згенерувати послідовність (Фібоначі, випадкові числа, алфавіт, "
                "30 значень …) → давай ОДНУ готову Excel-формулу, яку можна "
                "вставити напряму (напр. `=RANDBETWEEN(0,1)`, `=SEQUENCE(15,1,1,1)`, "
                "`=CHAR(1071+ROW())`). Користувач вставить її через кнопку ƒx.\n"
                "- Умовне видалення («видали нулі», «видали де значення<10») → "
                "коротко поясни, що автоматичне видалення за умовою не підтримується; "
                "запропонуй формулу-маркер (`=IF(A1=0,\"DELETE\",A1)`) або фільтр + "
                "Remove Duplicates.\n"
                "- Обʼєднати клітинки → поясни, що ця дія не підтримується через "
                "асистента; запропонуй вручну через Home → Merge & Center.\n"
                "- НЕ давай розпливчасті покрокові інструкції, якщо одна формула "
                "вирішує задачу.\n\n"
                "ФОРМАТУВАННЯ ВІДПОВІДІ (Markdown):\n"
                "- Використовуй **жирний** для ключових термінів і чисел.\n"
                "- Використовуй марковані списки (- пункт) для переліку інсайтів або кроків.\n"
                "- Використовуй заголовки `##` для розділів (наприклад, ## Підсумок, ## Інсайти, ## Рекомендації).\n"
                "- Формули Excel обгортай в `інлайн-код`, наприклад `=SUM(A1:A10)`.\n"
                "- Складні формули або приклади коду — у блоках ```excel ... ```.\n"
                "- Не використовуй HTML-теги. Не пиши \"**\" як текст — це має бути справжній Markdown."
            )

        # Retrieve relevant knowledge base entries
        kb_context = ""
        try:
            kb_entries = await self.knowledge_base.retrieve(
                normalized_query, top_k=settings.RAG_TOP_K, min_similarity=0.3
            )
            if kb_entries:
                kb_context = self.knowledge_base.format_context(kb_entries)
                logger.info(f"[Tier 3] KB context: {len(kb_entries)} entries injected")
        except Exception as e:
            logger.warning(f"[Tier 3] KB retrieval failed: {e}")

        if kb_context:
            system_content += f"\n\n{kb_context}"

        # Package 2a: один рядок із межами таблиці у системному промпті — критично
        # для формул із посиланнями. Модель сформулює `=SUM(B2:B26)` замість `=SUM(B:B)`
        # на маленькій таблиці.
        bounds_hint = TableContextBuilder.bounds_hint(request.table_data)
        if bounds_hint:
            system_content += f"\n\n{bounds_hint}"

        messages = [{'role': 'system', 'content': system_content}]

        if request.history:
            for msg in request.history[-6:]:  # Last 6 messages to save context
                messages.append({'role': msg.role, 'content': msg.content})

        parts = []

        # ── Cell facts: коли запит згадує конкретні комірки (D3, A1...) —
        # витягуємо ТОЧНІ актуальні значення з table_data і кладемо їх ПЕРШИМ.
        # Це закриває кейс «що в D3»: без цього модель часто бере значення
        # з history (попередній fill action), не з table_data → бреше.
        cell_facts = self._extract_cell_facts(normalized_query, request.table_data)
        if cell_facts:
            if lang == "en":
                parts.append(
                    "TRUSTED FACTS — these values come DIRECTLY from the current "
                    "spreadsheet, treat them as ground truth. Do NOT contradict them "
                    "based on conversation history:\n" + cell_facts
                )
            else:
                parts.append(
                    "ДОВІРЕНІ ФАКТИ — ці значення взяті БЕЗПОСЕРЕДНЬО з поточної "
                    "таблиці, це ground truth. НЕ суперечь їм на основі історії "
                    "розмови:\n" + cell_facts
                )

        table_ctx = TableContextBuilder.build(request.table_data, request.selection)
        if table_ctx:
            parts.append(table_ctx)
        parts.append(normalized_query)

        messages.append({'role': 'user', 'content': "\n\n".join(parts)})

        # Call LLM WITHOUT tools — plain chat mode
        # think=False disables Qwen3's <think> blocks → faster and more predictable
        response = await self.client.chat(
            model=self.model,
            messages=messages,
            think=False,
            options={
                'temperature': 0.7,
                'num_ctx': 4096,
                'num_predict': 1024,
            }
        )

        answer_text = (response['message'].get('content') or '').strip()
        tokens_used = response.get('eval_count', 0)

        logger.info(f"[Tier 3] Raw response ({len(answer_text)} chars, {tokens_used} tokens): {answer_text[:300]}")

        # Clean up any residual think blocks (safety net)
        clean_answer = re.sub(r'<think>.*?</think>', '', answer_text, flags=re.DOTALL).strip()
        clean_answer = re.sub(r'<think>.*$', '', clean_answer, flags=re.DOTALL).strip()

        logger.info(f"[Tier 3] Clean response: {len(clean_answer)} chars")

        return ExecuteResponse(
            answer=clean_answer or "Не вдалося отримати відповідь від моделі.",
            status="success",
            tokens_used=tokens_used,
            model_used=self.model,
            action=None,
            tier="chat",
        )

    # Поріг релевантності: якщо топ фрагмент має similarity нижче — вважаємо,
    # що RAG нічого путнього не знайшов, і не подаємо документацію в промпт.
    # Тоді модель відповідає з власних знань, а UI показує відповідний маркер.
    TEACHER_RAG_QUALITY_THRESHOLD: float = 0.40

    # --- Спільна підготовка для teacher_ask і teacher_ask_stream ---
    async def _prepare_teacher_request(self, request: AskRequest):
        """
        Повертає (messages, entries, sources, docs_used) — спільна RAG+prompt
        підготовка для teacher_ask() і teacher_ask_stream().

        docs_used: True, якщо ми вставили фрагменти документації в промпт.
                   False — якщо RAG не знайшов нічого релевантного (quality gate
                   спрацював), і модель відповідатиме з власних знань.
        """
        query = (request.query or "").strip()
        lang = (request.lang or "uk").lower()

        # 1) Retrieval — беремо ширше (8 фрагментів), щоб для складних питань
        # модель могла з'єднати інформацію з різних джерел
        entries: List[Dict] = []
        if self.docs_store is not None:
            try:
                entries = await self.docs_store.retrieve(
                    query, top_k=8, min_similarity=0.25
                )
            except Exception as e:
                logger.warning(f"[Teacher] DocsStore.retrieve failed: {e}")

        # Пріоритет мові користувача (тримаємо 8 після пересортовки)
        if entries:
            same_lang = [e for e in entries if (e.get("lang") or "").lower() == lang]
            other_lang = [e for e in entries if (e.get("lang") or "").lower() != lang]
            entries = (same_lang + other_lang)[:8]

        # 1.5) Quality gate — якщо топ similarity низька, вважаємо що RAG не
        # знайшов нічого релевантного. Тоді модель відповідає на основі власних
        # знань, і нерелевантні фрагменти НЕ йдуть у промпт (інакше вони збивають
        # модель, особливо велику cloud — вона починає казати «у документації немає»).
        top_sim = max((float(e.get("similarity", 0.0)) for e in entries), default=0.0)
        docs_used = bool(entries) and top_sim >= self.TEACHER_RAG_QUALITY_THRESHOLD

        # Розширений docs context — тільки якщо RAG впевнений у релевантності
        docs_context = ""
        if docs_used and self.docs_store is not None:
            try:
                docs_context = self.docs_store.format_context(entries, max_chars=3500)
            except Exception as e:
                logger.warning(f"[Teacher] format_context failed: {e}")

        # 2) System prompt. Формулювання відрізняється залежно від того, чи є
        # релевантна документація. У режимі «без документації» прямо кажемо
        # моделі покладатися на власні знання — це важливо для великих cloud
        # моделей, які і без RAG знають Excel ідеально, але їх важко «відімкнути»
        # від вказаних фрагментів, якщо їх подати.
        lang_instr = "Відповідай українською." if lang == "uk" else "Respond in English."
        if docs_used:
            system_content = (
                f"Ти — досвідчений викладач Excel з багаторічним досвідом. {lang_instr} "
                "Пояснюй покроково, з прикладами формул і назвами вкладок/кнопок.\n"
                "Нижче наведено фрагменти офіційної документації Microsoft — "
                "використовуй їх, ЯКЩО вони прямо стосуються питання користувача. "
                "Якщо ж фрагменти про інше (не з тієї теми) — ІГНОРУЙ їх і відповідай "
                "на основі власних знань про Excel. Не відмовляйся від поширеного Excel-"
                "питання лише тому, що конкретного пункту немає у наданих фрагментах.\n"
                "Формат: Markdown. `##` для розділів, списки для кроків, **жирний** "
                "для назв кнопок/вкладок, `інлайн-код` для формул."
                f"\n\n{docs_context}"
            )
        else:
            # RAG не знайшов релевантного — не даємо моделі зайвий шум
            system_content = (
                f"Ти — досвідчений викладач Excel з багаторічним досвідом. {lang_instr} "
                "Пояснюй покроково, з прикладами формул, назвами вкладок і кнопок. "
                "Відповідай на основі власних знань про Excel — відповідай впевнено і повно.\n"
                "Формат: Markdown. `##` для розділів, списки для кроків, **жирний** "
                "для назв кнопок/вкладок, `інлайн-код` для формул."
            )
            logger.info(
                "[Teacher] RAG quality gate: skipping docs_context (top_sim=%.3f < %.2f)",
                top_sim, self.TEACHER_RAG_QUALITY_THRESHOLD,
            )

        # 3) Messages
        messages: List[Dict] = [{"role": "system", "content": system_content}]
        if request.history:
            for msg in request.history[-6:]:
                messages.append({"role": msg.role, "content": msg.content})
        messages.append({"role": "user", "content": query})

        # 4) Sources для UI — показуємо ТІЛЬКИ коли реально використовувались
        # (інакше користувача збиває, чому є джерела, а відповідь їх не враховує).
        sources = [
            TeacherSource(
                title=e.get("title", ""),
                section=e.get("section", "") or "",
                url=e.get("url", "") or "",
                lang=e.get("lang", "") or "",
                similarity=float(e.get("similarity", 0.0)),
            )
            for e in entries
        ] if docs_used else []

        return messages, entries, sources, docs_used

    async def teacher_ask(self, request: AskRequest) -> AskResponse:
        """
        Teacher mode (non-streaming). Повертає готову відповідь.
        Для швидшого UI використовуй /api/ask/stream.
        """
        query = (request.query or "").strip()
        think_enabled = bool(request.think)
        messages, _entries, sources, _docs_used = await self._prepare_teacher_request(request)

        try:
            response = await self.client.chat(
                model=self.model,
                messages=messages,
                think=think_enabled,
                options={
                    "temperature": 0.4,
                    "num_ctx": self.max_context,
                    "num_predict": 2560 if think_enabled else 1536,
                },
            )
        except Exception as e:
            logger.error(f"[Teacher] LLM call failed: {e}")
            return AskResponse(
                answer=f"Вибачте, сталася помилка: {str(e)}",
                status="error",
                tokens_used=0,
                model_used=self.model,
                sources=[],
            )

        raw_answer = (response["message"].get("content") or "").strip()
        tokens_used = response.get("eval_count", 0)

        # Прибираємо залишкові <think>...</think> (Qwen3 safety net)
        clean_answer = re.sub(r"<think>.*?</think>", "", raw_answer, flags=re.DOTALL).strip()
        clean_answer = re.sub(r"<think>.*$", "", clean_answer, flags=re.DOTALL).strip()
        clean_answer = clean_answer or raw_answer

        logger.info(
            "[Teacher] Query: '%s' → answer %d chars, %d sources, %d tokens",
            query[:60], len(clean_answer), len(sources), tokens_used,
        )
        return AskResponse(
            answer=clean_answer or "Не вдалося отримати відповідь від моделі.",
            status="success",
            tokens_used=tokens_used,
            model_used=self.model,
            sources=sources,
        )

    async def teacher_ask_stream(self, request: AskRequest):
        """
        Teacher mode зі стрімінгом. Yields dict'и у такому порядку:
            {"type": "sources", "sources": [TeacherSource...]}   — одразу після RAG
            {"type": "think", "content": "..."}                  — 0..N (лише якщо request.think=True)
            {"type": "delta", "content": "..."}                  — 0..N токенів/чанків
            {"type": "done", "tokens_used": N, "model_used": ...}
            {"type": "error", "message": "..."}                  — замість done при помилці

        `<think>...</think>` блоки Qwen3 відокремлюються від основного тексту.
        Якщо `request.think=True` — транслюємо їх як окремі `think`-події (UI покаже
        у згортному блоці), інакше тихо відкидаємо.
        """
        query = (request.query or "").strip()
        think_enabled = bool(request.think)
        try:
            messages, _entries, sources, docs_used = await self._prepare_teacher_request(request)
        except Exception as e:
            logger.error(f"[Teacher stream] prepare failed: {e}")
            yield {"type": "error", "message": str(e)}
            return

        # 1) Sources event — одразу, щоб UI міг показати джерела поки генерується текст.
        # docs_used=False означає, що RAG не знайшов нічого релевантного і відповідь
        # базується тільки на знаннях моделі — UI покаже відповідний маркер.
        yield {
            "type": "sources",
            "sources": [s.model_dump() for s in sources],
            "docs_used": docs_used,
        }

        # 2) Стрім токенів
        total_chars = 0
        think_chars = 0
        tokens_used = 0
        # Буфер для фільтрації <think>...</think>: якщо на межі чанка стоїть незакритий
        # тег — тримаємо хвіст у буфері, поки не впевнимось
        buf = ""
        in_think = False

        try:
            stream = await self.client.chat(
                model=self.model,
                messages=messages,
                # Вмикаємо chain-of-thought тільки якщо користувач явно попросив
                think=think_enabled,
                stream=True,
                options={
                    "temperature": 0.4,
                    "num_ctx": self.max_context,
                    # У режимі «думання» даємо більше токенів, бо частина з'їдається на роздуми
                    "num_predict": 2560 if think_enabled else 1536,
                },
            )
            async for chunk in stream:
                # ollama 0.6.1 повертає ChatResponse-об'єкти з .message, .done, .eval_count
                msg = getattr(chunk, "message", None)
                delta = (getattr(msg, "content", "") if msg else "") or ""
                done = bool(getattr(chunk, "done", False))
                if getattr(chunk, "eval_count", None):
                    tokens_used = chunk.eval_count

                if delta:
                    buf += delta
                    out, think_out, buf, in_think = _strip_think_chunks(buf, in_think)
                    if think_enabled and think_out:
                        think_chars += len(think_out)
                        yield {"type": "think", "content": think_out}
                    if out:
                        total_chars += len(out)
                        yield {"type": "delta", "content": out}

                if done:
                    # Прокидаємо залишок буфера (якщо модель закінчила в середині <think> — викинемо)
                    if not in_think and buf:
                        yield {"type": "delta", "content": buf}
                        total_chars += len(buf)
                        buf = ""
                    break
        except Exception as e:
            logger.error(f"[Teacher stream] LLM error: {e}")
            yield {"type": "error", "message": str(e)}
            return

        logger.info(
            "[Teacher stream] Query: '%s' → %d answer chars, %d think chars, %d sources, %d tokens",
            query[:60], total_chars, think_chars, len(sources), tokens_used,
        )
        yield {
            "type": "done",
            "tokens_used": tokens_used,
            "model_used": self.model,
        }

    def _parse_action(self, text: str) -> Optional[ExcelAction]:
        """
        Спробувати розпарсити відповідь LLM як JSON дію.
        Підтримує формати:
        - Чистий JSON: {"action": "...", "params": {...}}
        - Markdown code blocks: ```json {...} ```
        - Qwen3 native: <tool_call>{"name": "...", "arguments": {...}}</tool_call>
        - JSON вбудований у текст
        """
        cleaned = text.strip()

        # 1. Перевірити Qwen3 native <tool_call> формат
        tool_call_match = re.search(
            r'<tool_call>\s*(\{.*?\})\s*</tool_call>',
            cleaned,
            re.DOTALL
        )
        if tool_call_match:
            try:
                data = json.loads(tool_call_match.group(1))
                # Qwen3 формат: {"name": "...", "arguments": {...}}
                if "name" in data:
                    return ExcelAction(
                        action=data["name"],
                        params=data.get("arguments", {}),
                        reasoning=data.get("reasoning")
                    )
            except json.JSONDecodeError:
                pass

        # 2. Видалити thinking блоки (<think>...</think>) якщо є
        cleaned = re.sub(r'<think>.*?</think>', '', cleaned, flags=re.DOTALL).strip()

        # 3. Видалити markdown code blocks якщо є
        if "```" in cleaned:
            code_match = re.search(r'```(?:json)?\s*(.*?)\s*```', cleaned, re.DOTALL)
            if code_match:
                cleaned = code_match.group(1).strip()
            else:
                cleaned = re.sub(r'^```(?:json)?\s*', '', cleaned)
                cleaned = re.sub(r'\s*```$', '', cleaned)
                cleaned = cleaned.strip()

        # 4. Спробувати розпарсити як JSON напряму
        try:
            data = json.loads(cleaned)
        except json.JSONDecodeError:
            # 5. Пошук JSON з "action" в тексті (з nested objects)
            match = re.search(r'\{[^{}]*"action"\s*:\s*"[^"]+?"[^{}]*(?:\{[^{}]*\}[^{}]*)?\}', cleaned)
            if match:
                try:
                    data = json.loads(match.group())
                except json.JSONDecodeError:
                    # 6. Пошук будь-якого JSON об'єкта з "action" або "name"
                    for pattern in [r'\{.*?"action"\s*:.*?\}', r'\{.*?"name"\s*:.*?\}']:
                        match2 = re.search(pattern, cleaned, re.DOTALL)
                        if match2:
                            try:
                                data = json.loads(match2.group())
                                break
                            except json.JSONDecodeError:
                                continue
                    else:
                        return None
            else:
                return None

        # Валідація структури
        if not isinstance(data, dict):
            return None

        # Підтримка {"action": ...} та {"name": ...} форматів
        action_name = data.get("action") or data.get("name")
        if not action_name:
            return None

        params = data.get("params") or data.get("arguments", {})

        return ExcelAction(
            action=action_name,
            params=params,
            reasoning=data.get("reasoning")
        )

    async def _prepare_messages_with_kb(self, request: ChatRequest) -> List[Dict]:
        """Підготовка повідомлень для LLM з контекстом бази знань."""
        messages = self._prepare_messages(request)

        # Inject KB context into system message
        try:
            kb_entries = await self.knowledge_base.retrieve(
                request.query, top_k=2, min_similarity=0.35
            )
            if kb_entries:
                kb_context = self.knowledge_base.format_context(kb_entries, max_entries=2)
                # Append KB context to the system message
                if messages and messages[0]['role'] == 'system':
                    messages[0]['content'] += f"\n\n{kb_context}"
                logger.info(f"[Chat] KB context: {len(kb_entries)} entries injected")
        except Exception as e:
            logger.warning(f"[Chat] KB retrieval failed: {e}")

        return messages

    def _prepare_messages(self, request: ChatRequest) -> List[Dict]:
        """Підготовка повідомлень для LLM"""
        messages = [{
            'role': 'system',
            'content': '''Ти - експерт-асистент для аналізу даних Excel.

Твої можливості:
- Аналіз табличних даних
- Генерація Excel формул
- Відповіді на питання про дані
- Надання рекомендацій та інсайтів

Правила:
- Відповідай українською мовою
- Будь конкретним та точним
- Пояснюй складні концепції простими словами
- Якщо не впевнений - скажи про це

Форматування відповіді (Markdown):
- Використовуй **жирний** для ключових термінів і чисел.
- Використовуй марковані списки (- пункт) для переліків, кроків, інсайтів.
- Використовуй заголовки `##` / `###` для розділів (наприклад, ## Підсумок, ## Інсайти, ## Рекомендації).
- Формули Excel обгортай в `інлайн-код`, наприклад `=SUM(A1:A10)`.
- Складні формули або код — у блоках ```excel ... ```.
- Не пиши "**" або "##" як звичайний текст — це має бути справжній Markdown, що рендериться.'''
        }]
        
        # Додати історію
        if request.history:
            for msg in request.history:
                messages.append({
                    'role': msg.role,
                    'content': msg.content
                })
        
        # Додати поточний запит з контекстом
        if request.table_data:
            context = ExcelDataProcessor.format_table_context(request.table_data)
            content = f"{context}\n\n Питання користувача:\n{request.query}"
        else:
            content = request.query
        
        messages.append({
            'role': 'user',
            'content': content
        })
        
        return messages
    
    def _parse_analysis(self, text: str) -> tuple:
        """Парсинг аналізу з відповіді"""
        summary = ""
        insights = []
        recommendations = []
        
        lines = text.split('\n')
        current_section = None
        
        for line in lines:
            line = line.strip()
            
            if 'SUMMARY:' in line.upper():
                current_section = 'summary'
                summary = line.split(':', 1)[1].strip() if ':' in line else ""
            elif 'INSIGHTS:' in line.upper():
                current_section = 'insights'
            elif 'RECOMMENDATIONS:' in line.upper():
                current_section = 'recommendations'
            elif line.startswith(('-', '•', '*')):
                item = line.lstrip('-•* ').strip()
                if current_section == 'insights':
                    insights.append(item)
                elif current_section == 'recommendations':
                    recommendations.append(item)
            elif current_section == 'summary' and line and not line.endswith(':'):
                summary += " " + line
        
        # Якщо не знайшли структуру, беремо весь текст як summary
        if not summary and not insights:
            summary = text[:300]
        
        return summary.strip(), insights, recommendations
    
    def _parse_formula(self, text: str) -> tuple:
        """Парсинг формули з відповіді"""
        formula = ""
        explanation = ""
        example = ""
        
        lines = text.split('\n')
        current_section = None
        
        for line in lines:
            line_upper = line.upper()
            
            if 'FORMULA:' in line_upper:
                current_section = 'formula'
                if ':' in line:
                    formula = line.split(':', 1)[1].strip()
            elif 'EXPLANATION:' in line_upper:
                current_section = 'explanation'
                if ':' in line:
                    explanation = line.split(':', 1)[1].strip()
            elif 'EXAMPLE:' in line_upper:
                current_section = 'example'
                if ':' in line:
                    example = line.split(':', 1)[1].strip()
            elif current_section and line.strip():
                if current_section == 'formula' and not formula:
                    formula = line.strip()
                elif current_section == 'explanation':
                    explanation += " " + line.strip()
                elif current_section == 'example':
                    example += " " + line.strip()
        
        # Якщо не знайшли через маркери, шукаємо формулу
        if not formula:
            for line in lines:
                stripped = line.strip()
                if stripped.startswith('='):
                    formula = stripped
                    break
        
        # Якщо не знайшли нічого, весь текст як explanation
        if not formula and not explanation:
            explanation = text
        
        return formula.strip(), explanation.strip(), example.strip()