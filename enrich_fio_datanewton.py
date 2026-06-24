"""Дозаполнение ФИО руководителя и должности через datanewton.ru (без токенов)."""
import asyncio
import logging
from openpyxl import load_workbook
from tqdm import tqdm
import aiohttp

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler("logs/enrich_fio_datanewton.log", encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger(__name__)

INPUT_FILE = "okved_companies_full.xlsx"
OUTPUT_FILE = "okved_companies_full.xlsx"

DATANEWTON_URL = "https://datanewton.ru/api/v1/counterparty/suggestions"
HEADERS = {
    "Accept": "application/json",
    "Content-Type": "application/json",
    "Referer": "https://datanewton.ru/",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/146.0.0.0 Safari/537.36",
}

SURNAME_COL = 6
FIRST_NAME_COL = 7
PATRONYMIC_COL = 8
POSITION_COL = 9
INN_COL = 11
FULL_NAME_COL = 1

MIN_CONCURRENCY = 3
MAX_CONCURRENCY = 20
START_CONCURRENCY = 5
ROUND_SIZE = 200
SAVE_EVERY = 1000


async def fetch_one(session, inn):
    for attempt in range(3):
        try:
            async with session.get(
                DATANEWTON_URL,
                params={"query": inn, "active_only": "false"},
                timeout=aiohttp.ClientTimeout(total=15),
            ) as resp:
                if resp.status == 429:
                    return inn, None, "throttled"
                if resp.status != 200:
                    return inn, None, "error"
                data = await resp.json()
                cps = data.get("data", {}).get("counterparties", [])
                if not cps:
                    return inn, None, "ok"
                cp = cps[0]
                manager_name = cp.get("manager_name", "") or ""
                manager_pos = cp.get("manager_position", "") or ""
                if not manager_name:
                    return inn, None, "ok"
                return inn, {"name": manager_name, "position": manager_pos}, "ok"
        except asyncio.TimeoutError:
            if attempt < 2:
                await asyncio.sleep(1)
        except aiohttp.ClientError:
            if attempt < 2:
                await asyncio.sleep(0.5)
    return inn, None, "timeout"


async def worker(session, queue, results, semaphore):
    while True:
        try:
            inn = queue.get_nowait()
        except asyncio.QueueEmpty:
            return
        async with semaphore:
            result = await fetch_one(session, inn)
        results.append(result)


async def process_round(inns, concurrency):
    queue = asyncio.Queue()
    for inn in inns:
        queue.put_nowait(inn)

    results = []
    semaphore = asyncio.Semaphore(concurrency)
    connector = aiohttp.TCPConnector(limit=concurrency, limit_per_host=concurrency)

    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        workers = [worker(session, queue, results, semaphore) for _ in range(concurrency)]
        await asyncio.gather(*workers)

    return results


def adjust_concurrency(current, stats):
    total = stats["ok"] + stats["throttled"] + stats["timeout"] + stats["error"]
    if total == 0:
        return current
    bad = stats["throttled"] + stats["timeout"]
    bad_ratio = bad / total
    if bad_ratio > 0.15:
        return max(MIN_CONCURRENCY, current // 2)
    if bad_ratio > 0.05:
        return max(MIN_CONCURRENCY, current - 2)
    if bad_ratio == 0 and stats["ok"] >= 10:
        return min(MAX_CONCURRENCY, current + 2)
    return current


def parse_fio(manager_name):
    parts = manager_name.split()
    return {
        "surname": parts[0].title() if len(parts) > 0 else "",
        "first_name": parts[1].title() if len(parts) > 1 else "",
        "patronymic": parts[2].title() if len(parts) > 2 else "",
    }


def run(ws, wb=None):
    """Запуск обогащения ФИО на переданном worksheet."""
    needs = []
    for r in range(2, ws.max_row + 1):
        surname = ws.cell(row=r, column=SURNAME_COL).value
        if surname:
            continue
        inn = str(ws.cell(row=r, column=INN_COL).value or "").strip()
        if not inn:
            continue
        needs.append((inn, r))

    log.info(f"[datanewton] Нужно дозаполнить ФИО: {len(needs)}")

    if not needs:
        log.info("[datanewton] Нечего дозаполнять")
        return 0

    inn_to_row = {inn: row for inn, row in needs}
    all_inns = [inn for inn, _ in needs]

    concurrency = START_CONCURRENCY
    enriched = 0
    processed = 0

    try:
        for round_start in range(0, len(all_inns), ROUND_SIZE):
            round_inns = all_inns[round_start:round_start + ROUND_SIZE]
            results = asyncio.run(process_round(round_inns, concurrency))

            stats = {"ok": 0, "throttled": 0, "timeout": 0, "error": 0}
            for inn, data, status in results:
                stats[status] += 1
                if not data:
                    continue
                row = inn_to_row[inn]
                fio = parse_fio(data["name"])
                if fio["surname"]:
                    ws.cell(row=row, column=SURNAME_COL).value = fio["surname"]
                    ws.cell(row=row, column=FIRST_NAME_COL).value = fio["first_name"]
                    ws.cell(row=row, column=PATRONYMIC_COL).value = fio["patronymic"]
                    ws.cell(row=row, column=POSITION_COL).value = data["position"].title()
                    enriched += 1

            processed += len(round_inns)
            prev = concurrency
            concurrency = adjust_concurrency(concurrency, stats)
            conc_msg = f" -> {concurrency}" if concurrency != prev else ""

            log.info(
                f"[datanewton] {processed}/{len(all_inns)} | "
                f"+{enriched} | c={prev}{conc_msg} | "
                f"ok={stats['ok']} 429={stats['throttled']} tout={stats['timeout']} err={stats['error']}"
            )

            if wb and processed % SAVE_EVERY < ROUND_SIZE:
                wb.save(OUTPUT_FILE)
                log.info(f"[datanewton] Промежуточное сохранение: {enriched} обогащено")

    except Exception:
        log.exception(f"[datanewton] Ошибка! Обогащено до краша: {enriched}")
        raise
    finally:
        if wb and enriched > 0:
            wb.save(OUTPUT_FILE)
            log.info(f"[datanewton] Аварийное сохранение: {enriched} обогащено")

    log.info(f"[datanewton] Готово! Обогащено: {enriched} из {len(needs)} (финальная c={concurrency})")
    return enriched


def main():
    log.info(f"Загружаем {INPUT_FILE}...")
    wb = load_workbook(INPUT_FILE)
    ws = wb.active

    try:
        run(ws, wb)
    except Exception:
        wb.save(OUTPUT_FILE)
        log.info(f"Аварийное сохранение в {OUTPUT_FILE}")
        raise

    wb.save(OUTPUT_FILE)


if __name__ == "__main__":
    main()
