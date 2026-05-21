"""
build_docs_index.py — рахує ембединги для чанків Excel-документації і кладе їх
у `backend/app/data/excel_docs_embeddings.npy`.

Вхід:  backend/app/data/excel_docs.json   (створюється scripts/fetch_excel_docs.py)
Вихід: backend/app/data/excel_docs_embeddings.npy  (float32 matrix [N, dim])

Запуск (з backend/, venv увімкнений, Ollama запущений):
    python -m scripts.build_docs_index

Опції:
    --batch 32           Скільки чанків відправляти в Ollama за раз
    --model nomic-embed-text   Модель ембедингів (за замовчуванням з settings.EMBED_MODEL)
    --in <path>          Перевизначити шлях до excel_docs.json
    --out <path>         Перевизначити шлях до .npy
    --force              Рахувати заново, навіть якщо розмір кешу сходиться

Формула ембедингу (повинна збігатися з DocsStore._search_text):
    f"{title}. {section}. {content[:400]}".strip()
"""
from __future__ import annotations

import argparse
import json
import logging
import sys
import time
from pathlib import Path
from typing import List, Optional

import numpy as np
import ollama

# Робимо можливим `python -m scripts.build_docs_index` з backend/
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from app.config import settings  # noqa: E402

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("build_docs_index")

_BACKEND_DIR = Path(__file__).resolve().parent.parent
_DATA_DIR = _BACKEND_DIR / "app" / "data"
_DEFAULT_IN = _DATA_DIR / "excel_docs.json"
_DEFAULT_OUT = _DATA_DIR / "excel_docs_embeddings.npy"


def _search_text(entry: dict) -> str:
    """Має ТОЧНО збігатися з DocsStore._search_text у runtime."""
    title = entry.get("title", "")
    section = entry.get("section", "")
    content = entry.get("content", "")[:400]
    return f"{title}. {section}. {content}".strip()


def _embed_batch(texts: List[str], model: str, retries: int = 3) -> List[List[float]]:
    """Виклик ollama.embed з ретраями. Повертає список векторів."""
    last_err: Optional[Exception] = None
    for attempt in range(1, retries + 1):
        try:
            resp = ollama.embed(model=model, input=texts)
            embeddings = resp.get("embeddings")
            if not embeddings or len(embeddings) != len(texts):
                raise RuntimeError(f"Неповна відповідь embed: {len(embeddings or [])} != {len(texts)}")
            return embeddings
        except Exception as e:
            last_err = e
            logger.warning("embed attempt %d/%d failed: %s", attempt, retries, e)
            time.sleep(1.5 * attempt)
    raise RuntimeError(f"embed failed after {retries} retries: {last_err}")


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Обчислення ембедингів для excel_docs.json")
    parser.add_argument("--in", dest="in_path", default=str(_DEFAULT_IN))
    parser.add_argument("--out", dest="out_path", default=str(_DEFAULT_OUT))
    parser.add_argument("--model", default=settings.EMBED_MODEL)
    parser.add_argument("--batch", type=int, default=32)
    parser.add_argument("--force", action="store_true",
                        help="Перераховувати навіть якщо .npy вже збігається за розміром")
    args = parser.parse_args(argv)

    in_path = Path(args.in_path).resolve()
    out_path = Path(args.out_path).resolve()

    if not in_path.exists():
        logger.error("Не знайдено %s. Спочатку запусти python -m scripts.fetch_excel_docs", in_path)
        return 2

    try:
        entries = json.loads(in_path.read_text(encoding="utf-8"))
    except Exception as e:
        logger.error("Не вдалося прочитати %s: %s", in_path, e)
        return 2

    entries = [e for e in entries if isinstance(e, dict) and e.get("content")]
    n = len(entries)
    if n == 0:
        logger.error("У %s немає валідних записів — нічого рахувати", in_path)
        return 1

    logger.info("Вхідних чанків: %d | модель: %s | batch: %d", n, args.model, args.batch)

    # Перевірка кешу — якщо розмір збігається і не --force, пропускаємо
    if out_path.exists() and not args.force:
        try:
            existing = np.load(out_path)
            if existing.shape[0] == n:
                logger.info(
                    "Кеш %s вже має %d векторів розміром %d — пропускаю. "
                    "Використай --force щоб перерахувати.",
                    out_path, existing.shape[0], existing.shape[1],
                )
                return 0
            else:
                logger.info(
                    "Розмір кешу (%d) не збігається з чанками (%d) — перерахунок",
                    existing.shape[0], n,
                )
        except Exception as e:
            logger.warning("Не вдалося прочитати існуючий .npy: %s (перерахую)", e)

    # Спочатку робимо тестовий embed, щоб дізнатись dim
    sample_texts = [_search_text(entries[0])]
    try:
        sample = _embed_batch(sample_texts, args.model)
    except Exception as e:
        logger.error("Не вдалося звернутись до Ollama: %s", e)
        logger.error("Переконайся, що Ollama запущений і модель `%s` встановлена (ollama pull %s)",
                     args.model, args.model)
        return 1
    dim = len(sample[0])
    logger.info("Розмірність ембедингу: %d", dim)

    matrix = np.zeros((n, dim), dtype=np.float32)
    matrix[0] = np.asarray(sample[0], dtype=np.float32)

    batch = max(1, int(args.batch))
    idx = 1
    t0 = time.time()
    while idx < n:
        end = min(idx + batch, n)
        batch_entries = entries[idx:end]
        batch_texts = [_search_text(e) for e in batch_entries]
        vectors = _embed_batch(batch_texts, args.model)
        for k, vec in enumerate(vectors):
            matrix[idx + k] = np.asarray(vec, dtype=np.float32)
        done = end
        elapsed = time.time() - t0
        rate = done / elapsed if elapsed else 0.0
        eta = (n - done) / rate if rate else 0.0
        logger.info("Прогрес: %d/%d (%.1f/s, ETA %.0fs)", done, n, rate, eta)
        idx = end

    out_path.parent.mkdir(parents=True, exist_ok=True)
    np.save(out_path, matrix)
    logger.info("Збережено %s — shape=%s, %.1f MB",
                out_path, matrix.shape, out_path.stat().st_size / 1024 / 1024)
    logger.info("Тепер можна перезапустити backend — DocsStore підхопить кеш автоматично.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
