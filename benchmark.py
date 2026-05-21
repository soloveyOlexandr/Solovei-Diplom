"""Бенчмарк часу обробки запитів за рівнями конвеєра.

Передумова: worktree-backend запущено на http://localhost:8000.

Запуск:
    pip install requests
    python benchmark.py

На виході:
    - benchmark_results.csv  (зведені числа для вставки у Word)
    - Таблиця 4.2 і Таблиця 4.3 у консолі
"""
import csv
import statistics
import time
from collections import Counter

import requests

API = "http://localhost:8000/api/execute"
RUNS = 10          # кількість прогонів кожного запиту
WARMUP = True      # один прогрівний запуск моделі перед вимірюваннями
TIMEOUT_SEC = 180  # підвищити до 300 якщо ReACT падає за таймаутом

# Мінімальна тестова таблиця для контексту запитів
TABLE_DATA = {
    "sheet_name": "Sheet1",
    "headers": ["A", "B", "C", "D", "E"],
    "rows": [[i, i * 2, i * 3, i % 7, f"row{i}"] for i in range(1, 51)],
}

# (№, текст запиту, очікуваний бакет: "regex" | "llm" | "chat" | "react")
QUERIES = [
    (1,  "Запиши 100 в А1",                                                "regex"),
    (2,  "Зафарбуй стовпчик В червоним",                                    "regex"),
    (3,  "видали рядок 5",                                                  "regex"),
    (4,  "Запиши значення 42 у клітинку C5",                                "regex"),
    (5,  "Очисти стовпчик D",                                              "regex"),
    (6,  "Об'єднай А1 і В1",                                                "regex"),
    (7,  "побудуй лінійний графік за A1:B10",                                "llm"),
    (8,  "відсортуй стовпець C за спаданням",                                "llm"),
    (9,  "у C10 запиши формулу суми діапазону A1:A10",                       "llm"),
    (10, "поясни різницю між функціями VLOOKUP та INDEX/MATCH",             "chat"),
    (11, "що означає помилка #REF! у формулі",                              "chat"),
    (12, "склади план тренувань на тиждень",                                "chat"),
    (13, "впорядкуй таблицю — видали порожні рядки та зроби заголовки жирними", "react"),
    (14, "з колонки B видали значення кратні 3 та зафарбуй червоним",       "react"),
    (15, "запиши в стовпчик A 12 чисел Фібоначчі",                           "react"),
]

TIER_LABEL = {
    "regex": "Tier 1 (детермінований)",
    "llm":   "Tier 2 (function calling)",
    "chat":  "Tier 3 (вільна генерація)",
    "react": "ReACT",
}


def call_once(query: str) -> tuple[float, str]:
    """Виконати один запит до /api/execute, повернути (час у мс, tier)."""
    payload = {"query": query, "table_data": TABLE_DATA, "history": []}
    t0 = time.perf_counter()
    r = requests.post(API, json=payload, timeout=TIMEOUT_SEC)
    elapsed_ms = (time.perf_counter() - t0) * 1000
    r.raise_for_status()
    data = r.json()
    return elapsed_ms, (data.get("tier") or "unknown")


def main():
    if WARMUP:
        print("Прогрівний запуск...")
        try:
            call_once("запиши 1 в A1")
        except Exception as e:
            print(f"  прогрів не вдався: {e}")

    rows = []
    for num, query, expected_tier in QUERIES:
        print(f"\n[{num}/{len(QUERIES)}] {query!r}  (очікується {expected_tier})")
        times, actual_tiers = [], []
        for i in range(RUNS):
            try:
                ms, tier = call_once(query)
            except Exception as e:
                print(f"  прогон {i+1}: ПОМИЛКА {e}")
                continue
            times.append(ms)
            actual_tiers.append(tier)
            print(f"  прогон {i+1}/{RUNS}: {ms:.0f} мс, tier={tier}")

        if not times:
            print(f"  УСІ прогони запиту №{num} провалилися — пропускаю.")
            continue

        mean_ms = statistics.mean(times)
        p50_ms = statistics.median(times)
        p95_ms = (statistics.quantiles(times, n=20)[18]
                  if len(times) >= 5 else max(times))
        actual_tier = max(set(actual_tiers), key=actual_tiers.count)

        rows.append({
            "num": num,
            "query": query,
            "expected_tier": expected_tier,
            "actual_tier": actual_tier,
            "correct": expected_tier == actual_tier,
            "mean_ms": round(mean_ms),
            "p50_ms": round(p50_ms),
            "p95_ms": round(p95_ms),
        })

    if not rows:
        print("\nЖодного успішного прогону. Перевірте, чи backend запущений на 8000.")
        return

    # ── CSV для вставки у Word ──
    with open("benchmark_results.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=rows[0].keys())
        w.writeheader()
        w.writerows(rows)

    # ── Таблиця 4.2 ──
    print("\nТАБЛИЦЯ 4.2: Час обробки запитів за рівнями (мс)")
    print(f"{'№':>2} | {'Запит':<55} | {'Рівень':<28} | "
          f"{'mean':>6} | {'p50':>6} | {'p95':>6}")
    print("-" * 120)
    for r in rows:
        print(f"{r['num']:>2} | {r['query'][:55]:<55} | "
              f"{TIER_LABEL.get(r['actual_tier'], r['actual_tier']):<28} | "
              f"{r['mean_ms']:>6} | {r['p50_ms']:>6} | {r['p95_ms']:>6}")

    # ── Таблиця 4.3 ──
    tiers = ["regex", "llm", "chat", "react"]
    expected_counter = Counter(r["expected_tier"] for r in rows)
    actual_counter = Counter(r["actual_tier"] for r in rows)
    print("\nТАБЛИЦЯ 4.3: Точність маршрутизації")
    print(f"{'Рівень':<28} | {'усього':>6} | {'правильно':>9} | "
          f"{'precision':>9} | {'recall':>6}")
    print("-" * 78)
    for t in tiers:
        correct = sum(1 for r in rows
                      if r["expected_tier"] == t and r["actual_tier"] == t)
        expected_n = expected_counter[t]
        actual_n = actual_counter[t]
        precision = correct / actual_n if actual_n else 0
        recall = correct / expected_n if expected_n else 0
        print(f"{TIER_LABEL[t]:<28} | {expected_n:>6} | {correct:>9} | "
              f"{precision:>9.2f} | {recall:>6.2f}")
    total_correct = sum(1 for r in rows if r["correct"])
    overall = total_correct / len(rows) if rows else 0
    print(f"{'Разом':<28} | {len(rows):>6} | {total_correct:>9} | "
          f"{overall:>9.2f} | {overall:>6.2f}")

    print(f"\nГотово. Зведення збережено у benchmark_results.csv ({len(rows)} рядків).")


if __name__ == "__main__":
    main()
