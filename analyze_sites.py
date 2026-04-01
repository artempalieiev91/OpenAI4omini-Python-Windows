"""
Аналіз сайтів через OpenAI (gpt-4o-mini), Excel на вхід/вихід.
Windows: два робочі потоки обробляють URL з черги.
Ключ API: файл .env у папці скрипта (OPENAI_API_KEY=...) або змінна оточення.
"""

from __future__ import annotations

import os
import re
import signal
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, TimeoutError as FuturesTimeout
from dataclasses import dataclass
from pathlib import Path
from queue import Empty, Queue
from typing import Any

import requests
from bs4 import BeautifulSoup
from dotenv import load_dotenv
from openai import OpenAI
from openpyxl import Workbook, load_workbook

# --- шляхи (каталог скрипта) ---
BASE_DIR = Path(__file__).resolve().parent
PROMPT_FILE = BASE_DIR / "prompt.txt"
INPUT_XLSX = BASE_DIR / "input.xlsx"
OUTPUT_XLSX = BASE_DIR / "analysis_results.xlsx"
LOG_FILE = BASE_DIR / "debug_log.txt"

NUM_WORKERS = 2
AI_TIMEOUT_SEC = 50
FETCH_TIMEOUT_SEC = 10
TEXT_MAX_LEN = 8000
IDLE_STOP_SEC = 60
SAVE_EVERY_N = 50

USER_AGENT = "Mozilla/5.0 (compatible; Python-requests; site-analyzer)"


@dataclass
class OpenAiResult:
    is_relevant: bool | None
    description: str


def write_log(message: str, *, to_console: bool = True) -> None:
    ts = time.strftime("%H:%M:%S")
    line = f"[{ts}] {message}"
    if to_console:
        print(line, flush=True)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def fetch_content(url: str) -> str:
    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT})
    variants: list[str] = []
    if re.match(r"^https?://", url, re.I):
        variants.append(url)
    else:
        variants.extend([f"http://{url}", f"https://{url}"])
    for variant in variants:
        try:
            r = session.get(variant, timeout=FETCH_TIMEOUT_SEC, allow_redirects=True)
            if 200 <= r.status_code < 300:
                return r.text or ""
        except requests.RequestException:
            continue
    return ""


def extract_text(html: str) -> str:
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style"]):
        tag.decompose()
    body = soup.body or soup
    text = body.get_text(separator=" ", strip=True)
    text = re.sub(r"\s+", " ", text).strip()
    return text[:TEXT_MAX_LEN] if len(text) > TEXT_MAX_LEN else text


def is_product_company(
    client: OpenAI, text: str, prompt: str
) -> OpenAiResult:
    response = client.chat.completions.create(
        model="gpt-4o-mini",
        messages=[
            {"role": "user", "content": f"{prompt} Contents: {text}"},
        ],
        timeout=float(AI_TIMEOUT_SEC),
    )
    response_str = (response.choices[0].message.content or "").strip()
    is_rel: bool | None = None
    if "Relevant123" in response_str:
        is_rel = True
    if "Relevant234" in response_str:
        is_rel = False
    description = response_str
    for marker in ("Relevant123", "Relevant234"):
        description = description.replace(marker, "")
    description = description.strip()
    return OpenAiResult(is_rel, description)


def run_ai_with_timeout(
    client: OpenAI, text: str, prompt: str
) -> OpenAiResult | None:
    def _call() -> OpenAiResult:
        return is_product_company(client, text, prompt)

    with ThreadPoolExecutor(max_workers=1) as ex:
        fut = ex.submit(_call)
        try:
            return fut.result(timeout=AI_TIMEOUT_SEC)
        except FuturesTimeout:
            return None


class SharedState:
    def __init__(self) -> None:
        self.lock = threading.Lock()
        self.last_success = time.time()
        self.completed_since_save = 0
        self.stop = False


def save_workbook(wb: Any, path: Path) -> None:
    wb.save(path)


def worker(
    task_q: Queue,
    prompt: str,
    client: OpenAI,
    result_wb: Any,
    result_sheet: Any,
    state: SharedState,
    output_path: Path,
) -> None:
    while True:
        try:
            item = task_q.get(timeout=0.5)
        except Empty:
            with state.lock:
                if state.stop:
                    break
            continue
        if item is None:
            task_q.task_done()
            break
        index, url = item
        with state.lock:
            if state.stop:
                task_q.task_done()
                continue
        write_log(f"🔎 [{index}] Processing: {url}")

        try:
            t0 = time.perf_counter()
            html = fetch_content(url)
            fetch_time = round(time.perf_counter() - t0, 2)
            if not html:
                write_log(f"   → ⚠️ Failed to fetch (Time: {fetch_time}s)")
                with state.lock:
                    if state.stop:
                        task_q.task_done()
                        continue
                    row = result_sheet.max_row + 1
                    result_sheet.cell(row=row, column=1, value=url)
                    result_sheet.cell(row=row, column=2, value="Failed to fetch content")
                    state.completed_since_save += 1
                    _maybe_save(result_wb, output_path, state)
                    if time.time() - state.last_success > IDLE_STOP_SEC:
                        write_log(
                            "⏱ СТОП: Немає успішних відповідей понад 60 секунд — зберігаємо і завершуємо."
                        )
                        state.stop = True
                task_q.task_done()
                continue

            text = extract_text(html)
            tlen = len(text)
            write_log(f"   → 📥 Loaded ({fetch_time}s). Sending {tlen} chars to AI...")

            result = run_ai_with_timeout(client, text, prompt)

            with state.lock:
                if state.stop:
                    task_q.task_done()
                    continue

                row = result_sheet.max_row + 1
                result_sheet.cell(row=row, column=1, value=url)

                if result is None or result.is_relevant is None:
                    write_log("   → ⏱ TIMEOUT (AI не відповів за 50с)")
                    result_sheet.cell(row=row, column=2, value="Timeout")
                elif result.is_relevant:
                    write_log("   → ✅ Relevant")
                    result_sheet.cell(row=row, column=2, value="Relevant")
                    result_sheet.cell(row=row, column=3, value=result.description)
                    state.last_success = time.time()
                elif result.is_relevant is False:
                    write_log("   → ❌ Not relevant")
                    result_sheet.cell(row=row, column=2, value="Not relevant")
                    state.last_success = time.time()
                else:
                    write_log("   → ❓ Unknown response")
                    result_sheet.cell(row=row, column=2, value="Unknown")
                    state.last_success = time.time()

                state.completed_since_save += 1
                _maybe_save(result_wb, output_path, state)

                if time.time() - state.last_success > IDLE_STOP_SEC:
                    write_log(
                        "⏱ СТОП: Немає успішних відповідей понад 60 секунд — зберігаємо і завершуємо."
                    )
                    state.stop = True

        except Exception as e:
            write_log(f"   → 💥 ERROR: {e}")
            with state.lock:
                if not state.stop:
                    row = result_sheet.max_row + 1
                    result_sheet.cell(row=row, column=1, value=url)
                    result_sheet.cell(row=row, column=2, value="Error")
                    state.completed_since_save += 1
                    _maybe_save(result_wb, output_path, state)

        task_q.task_done()


def _maybe_save(wb: Any, path: Path, state: SharedState) -> None:
    if state.completed_since_save >= SAVE_EVERY_N:
        write_log(f"💾 Проміжне збереження після {state.completed_since_save} нових рядків...")
        save_workbook(wb, path)
        state.completed_since_save = 0


def load_existing_urls(path: Path) -> set[str]:
    existing: set[str] = set()
    if not path.is_file():
        return existing
    wb = load_workbook(path, read_only=True)
    try:
        ws = wb.active
        for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
            if row[0] is not None:
                existing.add(str(row[0]).strip())
    finally:
        wb.close()
    return existing


def main() -> int:
    # .env у папці зі скриптом; існуюча змінна оточення має пріоритет
    load_dotenv(BASE_DIR / ".env")
    api_key = os.environ.get("OPENAI_API_KEY", "").strip()
    if not api_key:
        print(
            "Задайте ключ: створіть файл .env поруч зі скриптом з рядком OPENAI_API_KEY=sk-...\n"
            "або змінну оточення OPENAI_API_KEY.",
            file=sys.stderr,
        )
        return 1

    if not PROMPT_FILE.is_file():
        print(f"Немає файлу: {PROMPT_FILE}", file=sys.stderr)
        return 1
    if not INPUT_XLSX.is_file():
        print(f"Немає файлу: {INPUT_XLSX}", file=sys.stderr)
        return 1

    prompt = PROMPT_FILE.read_text(encoding="utf-8")
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(f"\n\n=== НОВИЙ ЗАПУСК: {time.strftime('%Y-%m-%d %H:%M:%S')} ===\n")

    start = time.perf_counter()
    existing = load_existing_urls(OUTPUT_XLSX)

    in_wb = load_workbook(INPUT_XLSX, read_only=True)
    try:
        in_sheet = in_wb.active
        rows = list(in_sheet.iter_rows(values_only=True))
    finally:
        in_wb.close()

    if OUTPUT_XLSX.is_file():
        result_wb = load_workbook(OUTPUT_XLSX)
        result_sheet = result_wb.active
    else:
        result_wb = Workbook()
        result_sheet = result_wb.active
        result_sheet.cell(row=1, column=1, value="Сайт")
        result_sheet.cell(row=1, column=2, value="Результат")
        result_sheet.cell(row=1, column=3, value="Опис")

    client = OpenAI(api_key=api_key)

    tasks: list[tuple[int, str]] = []
    for index, row in enumerate(rows):
        if not row:
            continue
        url = str(row[0]).strip() if row[0] is not None else ""
        if not url or url in existing:
            continue
        tasks.append((index, url))

    state = SharedState()
    task_q: Queue = Queue()
    for t in tasks:
        task_q.put(t)

    def on_sigint(_signum: int, _frame: Any) -> None:
        write_log("\n🛑 Скрипт зупинено вручну. Зберігаємо прогрес...")
        with state.lock:
            state.stop = True
        save_workbook(result_wb, OUTPUT_XLSX)
        write_log(f"💾 Прогрес збережено у {OUTPUT_XLSX}")
        os._exit(0)

    signal.signal(signal.SIGINT, on_sigint)

    threads: list[threading.Thread] = []
    for _ in range(NUM_WORKERS):
        th = threading.Thread(
            target=worker,
            args=(task_q, prompt, client, result_wb, result_sheet, state, OUTPUT_XLSX),
            daemon=True,
        )
        th.start()
        threads.append(th)

    for _ in range(NUM_WORKERS):
        task_q.put(None)

    for th in threads:
        th.join()

    save_workbook(result_wb, OUTPUT_XLSX)
    elapsed = round(time.perf_counter() - start, 2)
    write_log(f"✅ Готово. Час виконання: {elapsed} секунд")
    write_log(f"📄 Результат збережено у файл: {OUTPUT_XLSX}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
