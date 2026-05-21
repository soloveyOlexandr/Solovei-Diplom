# app/config.py
from pydantic_settings import BaseSettings
from typing import Optional

class Settings(BaseSettings):
    # API налаштування
    API_HOST: str = "0.0.0.0"
    API_PORT: int = 8000
    API_RELOAD: bool = True
    
    # Ollama налаштування
    OLLAMA_MODEL: str = "qwen3.5:4b"
    OLLAMA_HOST: str = "http://localhost:11434"
    OLLAMA_TIMEOUT: int = 300
    
    # CORS
    ALLOWED_ORIGINS: list = [
        "https://localhost:3000",
        "https://localhost:3001",
        "https://*.officeapps.live.com",
    ]
    
    # Контекст
    MAX_CONTEXT_TOKENS: int = 8192
    MAX_TABLE_ROWS: int = 1000

    # Нормалізатор запитів
    QUERY_NORMALIZER_LLM: bool = True  # Увімкнути LLM-переписувач (повільніше, але точніше)

    # База знань (RAG)
    KB_ENABLED: bool = True
    KB_MIN_SIMILARITY: float = 0.3

    # Документи
    UPLOAD_DIR: str = "uploads"
    MAX_UPLOAD_SIZE_MB: int = 20
    CHUNK_SIZE_CHARS: int = 1800
    CHUNK_OVERLAP_CHARS: int = 250
    SMALL_DOC_THRESHOLD_CHARS: int = 7000
    RAG_TOP_K: int = 3
    EMBED_MODEL: str = "nomic-embed-text"

    # Package A: shadow-LLM explanation for Tier-1 (regex) action responses.
    # Коли regex напряму розпізнав команду, ми паралельно питаємо LLM про
    # коротке людське пояснення («зрозумів: видаляю 3 порожні рядки в колонці B»)
    # замість canned «Виконую дію: …». Фіча по-замовчуванню УВІМКНЕНА.
    # Якщо LLM не вкладається в таймаут (cold-start Ollama, cloud-затримка),
    # падаємо назад на canned текст без помилки.
    REGEX_EXPLAIN_ENABLED: bool = True
    REGEX_EXPLAIN_TIMEOUT_SEC: float = 4.0
    REGEX_EXPLAIN_MAX_TOKENS: int = 80

    # AI-керований вибір типу графіка для create_chart.
    # Коли користувач каже просто «побудуй графік» / «зроби діаграму» без
    # вказівки конкретного типу — backend дивиться на дані (заголовки,
    # типи колонок, кількість рядків) і просить LLM обрати найкращий тип
    # (line / bar / column / pie / area / scatter). Якщо LLM не вкладається
    # в таймаут — fallback на евристику, яка приймає рішення на основі
    # типів колонок без виклику моделі.
    AUTO_CHART_ENABLED: bool = True
    AUTO_CHART_TIMEOUT_SEC: float = 6.0
    AUTO_CHART_MAX_TOKENS: int = 120
    # Скільки рядків з вибраного діапазону відправляти LLM як зразок.
    # 5 — достатньо щоб модель побачила формат, не перевантажуючи контекст.
    AUTO_CHART_SAMPLE_ROWS: int = 5

    # Якщо обрана модель — cloud (наприклад gpt-oss:120b-cloud) і Ollama
    # повертає 403 "subscription required", автоматично переключаємось
    # на цю запасну модель. Порожній рядок — auto-fallback вимкнений.
    # Рекомендація: вкажіть локальну модель (qwen3:4b, llama3:8b тощо).
    OLLAMA_FALLBACK_MODEL: str = ""

    # ReACT pattern (Reasoning + Acting): для складних багатоетапних запитів.
    # Замість one-shot LLM tool-calling (Tier 2) ми робимо ітеративний цикл:
    #   thought → read_tool → observation → thought → write_tool (queued in plan)
    # → ... → final_plan. План повертається як composite preview.
    # ВАЖЛИВО: всі read-tools виконуються СЕРВЕРСАЙД на table_data; write-tools
    # лише додаються в план, не виконуються — клієнт виконає атомарно після
    # підтвердження. Жодних додаткових round-trips до Excel не потрібно.
    REACT_ENABLED: bool = True
    REACT_MAX_STEPS: int = 5
    # Загальний бюджет часу на весь цикл (всі LLM-виклики разом).
    REACT_TIMEOUT_SEC: float = 60.0
    # Бюджет токенів на одну LLM відповідь у циклі.
    REACT_STEP_MAX_TOKENS: int = 400
    # Скільки символів обзервації від read-tool лишаємо у контексті.
    # Більше = модель краще «бачить» дані, але швидко з'їдає контекст.
    REACT_OBSERVATION_CAP_CHARS: int = 600
    # Чи логувати весь chain-of-thought у відповіді (для UI debug). На off
    # ми ховаємо thoughts, лишаємо тільки фінальний план + summary reasoning.
    REACT_VERBOSE: bool = True

    class Config:
        env_file = ".env"

settings = Settings()