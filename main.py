"""Единая точка входа для конвейера обогащения данных ОКВЭД.
fetch загружает из bo.nalog, fio+okved работают параллельно на общем workbook."""
import argparse
import subprocess
import sys
import threading
import logging
import time
from openpyxl import load_workbook

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
log = logging.getLogger(__name__)

OUTPUT_FILE = "okved_companies_full.xlsx"

STEP_NAMES = ["fetch", "fio", "okved"]
STEP_DESCRIPTIONS = {
    "fetch": "Загрузка компаний из bo.nalog.gov.ru по ОКВЭД",
    "fio": "ФИО руководителя (datanewton.ru)",
    "okved": "Названия ОКВЭД по кодам",
}

PARALLEL_STEPS = {"fio", "okved"}


def run_fetch():
    result = subprocess.run([sys.executable, "fetch_companies.py"])
    if result.returncode != 0:
        log.error(f"Ошибка на шаге 'fetch' (код {result.returncode})")
        sys.exit(result.returncode)


def run_parallel_steps(steps):
    """Запускает fio/okved параллельно на одном workbook."""
    log.info(f"Загружаем {OUTPUT_FILE} для параллельного обогащения...")
    wb = load_workbook(OUTPUT_FILE)
    ws = wb.active
    log.info(f"Строк в таблице: {ws.max_row - 1}")

    results = {}
    errors = {}
    lock = threading.Lock()

    def run_step(name):
        try:
            if name == "fio":
                from enrich_fio_datanewton import run
            elif name == "okved":
                from enrich_okved_names import run
            else:
                return

            result = run(ws, wb=None)
            with lock:
                results[name] = result
        except Exception as e:
            with lock:
                errors[name] = e
            log.exception(f"Ошибка в шаге '{name}'")

    threads = []
    parallel = [s for s in steps if s in PARALLEL_STEPS]

    log.info(f"Параллельный запуск: {', '.join(parallel)}")
    start = time.time()

    for name in parallel:
        t = threading.Thread(target=run_step, name=f"step-{name}", args=(name,))
        threads.append(t)
        t.start()

    try:
        for t in threads:
            t.join()
    except KeyboardInterrupt:
        log.warning("Прервано пользователем (Ctrl+C)")
    finally:
        wb.save(OUTPUT_FILE)
        log.info(f"Сохранено в {OUTPUT_FILE}")

    elapsed = time.time() - start
    log.info(f"Параллельные шаги завершены за {elapsed:.1f}с")

    for name, err in errors.items():
        log.error(f"Шаг '{name}' упал: {err}")

    if errors:
        sys.exit(1)


def main():
    parser = argparse.ArgumentParser(
        description="Конвейер обогащения данных компаний по ОКВЭД",
        formatter_class=argparse.RawTextHelpFormatter,
    )
    parser.add_argument(
        "steps",
        nargs="*",
        metavar="STEP",
        help="Шаги для выполнения (по умолчанию — все).\n"
        + "\n".join(f"  {name:<10} {STEP_DESCRIPTIONS[name]}" for name in STEP_NAMES),
    )
    parser.add_argument("--list", action="store_true", help="Показать доступные шаги")
    parser.add_argument("--from", dest="from_step", metavar="STEP", help="Начать с указанного шага")
    parser.add_argument("--sequential", action="store_true", help="Запускать все шаги последовательно")
    args = parser.parse_args()

    if args.list:
        print("Доступные шаги конвейера:\n")
        for i, name in enumerate(STEP_NAMES, 1):
            parallel = " [параллельно]" if name in PARALLEL_STEPS else ""
            print(f"  {i}. {name:<10} {STEP_DESCRIPTIONS[name]}{parallel}")
        return

    steps_to_run = list(STEP_NAMES)
    if args.from_step:
        if args.from_step not in STEP_NAMES:
            print(f"Неизвестный шаг: {args.from_step}")
            print(f"Доступные: {', '.join(STEP_NAMES)}")
            sys.exit(1)
        idx = STEP_NAMES.index(args.from_step)
        steps_to_run = STEP_NAMES[idx:]
    elif args.steps:
        for s in args.steps:
            if s not in STEP_NAMES:
                print(f"Неизвестный шаг: {s}")
                print(f"Доступные: {', '.join(STEP_NAMES)}")
                sys.exit(1)
        steps_to_run = [s for s in STEP_NAMES if s in args.steps]

    print(f"Запуск шагов: {', '.join(steps_to_run)}\n")

    if "fetch" in steps_to_run:
        print(f"{'='*60}")
        print(f"[1] {STEP_DESCRIPTIONS['fetch']}")
        print(f"{'='*60}")
        run_fetch()
        print()

    parallel_steps = [s for s in steps_to_run if s in PARALLEL_STEPS]
    if parallel_steps:
        if args.sequential:
            for name in parallel_steps:
                print(f"{'='*60}")
                print(f"[sequential] {STEP_DESCRIPTIONS[name]}")
                print(f"{'='*60}")
                wb = load_workbook(OUTPUT_FILE)
                ws = wb.active
                if name == "fio":
                    from enrich_fio_datanewton import run
                elif name == "okved":
                    from enrich_okved_names import run
                run(ws, wb)
                wb.save(OUTPUT_FILE)
                print()
        else:
            print(f"{'='*60}")
            print(f"[параллельно] {', '.join(STEP_DESCRIPTIONS[s] for s in parallel_steps)}")
            print(f"{'='*60}")
            run_parallel_steps(parallel_steps)

    print("\nКонвейер завершён.")


if __name__ == "__main__":
    main()
