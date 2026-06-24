"""Загрузка компаний из bo.nalog.gov.ru по кодам ОКВЭД.
Заменяет ручную выгрузку pb.nalog.ru — ОГРН, адрес, выручка, дата рег. из одного API."""
import csv
import re
import time
import logging
from pathlib import Path
from datetime import datetime
import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from tqdm import tqdm

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler("logs/fetch_companies.log", encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger(__name__)

OUTPUT_FILE = "okved_companies_full.xlsx"
INACTIVE_FILE = "inactive_companies.xlsx"
FSTEC_FILES = ["data/reg1.csv"]

BO_NALOG_URL = "https://bo.nalog.gov.ru/advanced-search/organizations"
PAGE_SIZE = 2000
PERIOD = "2025"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/146.0.0.0 Safari/537.36",
    "Accept": "*/*",
    "Referer": "https://bo.nalog.gov.ru/search",
}
COOKIES = {"disclaimed": "true"}

OKVED_CODES = [
    "26.20", "26.20.1", "26.20.2", "26.20.3", "26.20.4",
    "26.30", "26.30.1", "26.30.11", "26.30.12", "26.30.13", "26.30.14", "26.30.2",
    "62.01", "62.02", "62.03", "62.09",
    "63.11", "63.11.1", "63.12",
    "74.90", "74.90.9", "74.90.92", "74.90.93", "74.90.94", "74.90.99",
]

EXCEL_HEADERS = [
    "Наименование",
    "Сокращенное наименование",
    "Адрес юридического лица",
    "ОГРН",
    "Дата регистрации",
    "Фамилия",
    "Имя",
    "Отчество",
    "Должность",
    "Размер (в рублях)",
    "ИНН юридического лица",
    "Совпавшие коды ОКВЭД",
    "Код и наименование вида деятельности",
    "Номер лицензии",
    "Дата лицензии",
    "Дата начала действия лицензии",
    "Наименование лицензируемого вида деятельности",
]

NUM_COLS = len(EXCEL_HEADERS)
INN_COL = 11

FSTEC_TZKI_CODES = {
    "а": "Контроль защищённости конфиденциальной информации от утечки по техническим каналам",
    "а1": "Контроль защищённости информации, содержащей гостайну, от утечки по техническим каналам",
    "б": "Контроль защищённости конфиденциальной информации от НСД и её модификации в средствах и системах информатизации",
    "в": "Проектирование в защищённом исполнении средств и систем информатизации, защищаемых помещений",
    "г": "Установка, монтаж, наладка, испытания, ремонт средств защиты информации",
    "г1": "Установка, монтаж, наладка, испытания, ремонт средств защиты информации (гостайна)",
    "д": "Проектирование, установка, монтаж, наладка, испытания, ремонт, обслуживание ТСЗИ",
    "д1": "Проектирование, установка, монтаж, наладка, испытания, ремонт, обслуживание ТСЗИ (гостайна)",
    "е": "Разработка, внедрение, эксплуатация и обслуживание средств и систем в защищённом исполнении",
    "е4": "Разработка, внедрение, эксплуатация и обслуживание средств и систем в защищённом исполнении (в сфере обороны)",
    "е5": "Разработка, внедрение, эксплуатация и обслуживание средств и систем в защищённом исполнении (в правоохранительной сфере)",
    "е6": "Разработка, внедрение, эксплуатация и обслуживание средств и систем в защищённом исполнении (иное)",
}


def decode_fstec_activity(codes_str):
    codes = [c.strip() for c in codes_str.split(";") if c.strip()]
    return "; ".join(FSTEC_TZKI_CODES.get(c, c) for c in codes)


def load_fstec_licenses():
    licenses = {}
    for csv_file in FSTEC_FILES:
        if not Path(csv_file).exists():
            continue
        with open(csv_file, "r", encoding="utf-8") as f:
            reader = csv.reader(f)
            next(reader, None)
            for row in reader:
                if len(row) < 11:
                    continue
                inn = row[5].strip().strip('"')
                status = row[10].strip().strip('"')
                if not inn or status != "Действующая":
                    continue
                if inn not in licenses:
                    licenses[inn] = []
                licenses[inn].append({
                    "number": row[0].strip().strip('"'),
                    "issue_date": row[1].strip().strip('"'),
                    "activity": decode_fstec_activity(row[8].strip().strip('"')),
                })
    log.info(f"ФСТЭК: {sum(len(v) for v in licenses.values())} лицензий для {len(licenses)} компаний")
    return licenses


def load_existing_data():
    if not Path(OUTPUT_FILE).exists():
        return {}
    wb = load_workbook(OUTPUT_FILE)
    ws = wb.active
    data = {}
    for r in range(2, ws.max_row + 1):
        inn = str(ws.cell(row=r, column=INN_COL).value or "").strip()
        if not inn:
            continue
        row_data = []
        for c in range(1, NUM_COLS + 1):
            row_data.append(ws.cell(row=r, column=c).value or "")
        data[inn] = row_data
    log.info(f"Существующий файл: {len(data)} компаний")
    return data


def fetch_page(session, okved, page):
    for attempt in range(3):
        try:
            resp = session.get(
                BO_NALOG_URL,
                params={
                    "allFieldsMatch": "false",
                    "okved": okved,
                    "period": PERIOD,
                    "page": page,
                    "size": PAGE_SIZE,
                },
                timeout=30,
            )
            if resp.status_code == 429:
                time.sleep(3)
                continue
            if resp.status_code != 200:
                log.warning(f"HTTP {resp.status_code} для ОКВЭД {okved} page {page}")
                return None
            return resp.json()
        except Exception as e:
            log.warning(f"Ошибка ОКВЭД {okved} page {page}: {e}")
            time.sleep(1)
    return None


def assemble_address(item):
    parts = []
    for key in ["index", "region", "city", "settlement", "district", "street"]:
        val = item.get(key)
        if val:
            parts.append(str(val).strip())
    house = item.get("house")
    building = item.get("building")
    office = item.get("office")
    if house:
        parts.append(f"д. {house}")
    if building:
        parts.append(f"стр. {building}")
    if office:
        parts.append(f"оф. {office}")
    return ", ".join(parts)


def format_date(date_str):
    if not date_str:
        return ""
    try:
        dt = datetime.strptime(date_str, "%Y-%m-%d")
        return dt.strftime("%d.%m.%Y")
    except (ValueError, TypeError):
        return str(date_str)


def parse_okved_code(okved2_html):
    """Извлекает числовой код ОКВЭД из HTML-строки типа '<strong>26.20</strong>'."""
    if not okved2_html:
        return ""
    m = re.search(r"(\d+[\d.]*)", str(okved2_html))
    return m.group(1) if m else str(okved2_html)


def fetch_all_companies(session):
    companies = {}
    total_api_requests = 0

    for okved in tqdm(OKVED_CODES, desc="ОКВЭД"):
        data = fetch_page(session, okved, 0)
        total_api_requests += 1
        if not data:
            log.info(f"  {okved}: нет данных")
            continue

        total = data.get("totalElements", 0)
        total_pages = data.get("totalPages", 0)

        def process_items(items, query_okved):
            for item in items:
                if item.get("statusCode") != "ACTIVE":
                    continue
                inn = item.get("inn", "").strip()
                if not inn:
                    continue

                if inn in companies:
                    companies[inn]["matched_okveds"].add(query_okved)
                    item_okved = parse_okved_code(item.get("okved2"))
                    if item_okved:
                        companies[inn]["matched_okveds"].add(item_okved)
                    continue

                item_okved = parse_okved_code(item.get("okved2"))
                okveds = {query_okved}
                if item_okved:
                    okveds.add(item_okved)

                revenue = None
                bfo = item.get("bfo")
                if bfo and bfo.get("gainSum") is not None:
                    revenue = int(bfo["gainSum"]) * 1000

                companies[inn] = {
                    "short_name": item.get("shortName", ""),
                    "ogrn": item.get("ogrn", ""),
                    "address": assemble_address(item),
                    "status_date": format_date(item.get("statusDate")),
                    "revenue": revenue,
                    "matched_okveds": okveds,
                }

        process_items(data.get("content", []), okved)

        for page in range(1, total_pages):
            page_data = fetch_page(session, okved, page)
            total_api_requests += 1
            if not page_data:
                break
            process_items(page_data.get("content", []), okved)

        active = sum(1 for c in companies.values() if okved in c["matched_okveds"])
        log.info(f"  {okved}: {total} всего, +{active} активных (уникальных)")

    log.info(f"Всего уникальных компаний: {len(companies)}")
    log.info(f"Запросов к API: {total_api_requests}")
    return companies


def build_row(inn, company, fstec, existing):
    fl = fstec.get(inn, [])

    # ФИО из существующих данных (заполнено DaData ранее) или из имени ИП
    surname = existing[5] if existing else ""
    first_name = existing[6] if existing else ""
    patronymic = existing[7] if existing else ""
    position = existing[8] if existing else ""

    if not surname:
        name = company["short_name"]
        if "ИНДИВИДУАЛЬНЫЙ ПРЕДПРИНИМАТЕЛЬ" in name.upper():
            m = re.search(r"[Ии]ндивидуальный\s+предприниматель\s+(\S+)\s+(\S+)\s+(\S+)", name)
            if not m:
                m = re.search(r"ИП\s+(\S+)\s+(\S+)\s+(\S+)", name)
            if m:
                surname, first_name, patronymic = m.group(1), m.group(2), m.group(3)
                position = "Индивидуальный предприниматель"

    full_name = existing[0] if existing and existing[0] else company["short_name"]
    revenue = company["revenue"] if company["revenue"] else (existing[9] if existing else "")

    okveds_str = "; ".join(sorted(company["matched_okveds"]))

    return [
        full_name,
        company["short_name"],
        company["address"],
        company["ogrn"],
        company["status_date"],
        surname,
        first_name,
        patronymic,
        position,
        revenue,
        inn,
        okveds_str,
        okveds_str,
        "; ".join(l["number"] for l in fl),
        "; ".join(l["issue_date"] for l in fl),
        "; ".join(l["issue_date"] for l in fl),
        "; ".join(l["activity"] for l in fl),
    ]


def write_excel(filepath, rows, title="Компании по ОКВЭД"):
    wb = Workbook()
    ws = wb.active
    ws.title = title

    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    for col_idx, header in enumerate(EXCEL_HEADERS, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = thin_border

    for row_idx, values in enumerate(rows, 2):
        for col_idx, value in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    widths = [40, 30, 50, 15, 14, 18, 14, 18, 25, 18, 14, 25, 50, 20, 14, 14, 50]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"

    wb.save(filepath)


def main():
    log.info("Загружаем данные...")
    existing = load_existing_data()
    fstec = load_fstec_licenses()

    session = requests.Session()
    session.headers.update(HEADERS)
    session.cookies.update(COOKIES)

    log.info(f"Загружаем компании из bo.nalog.gov.ru ({len(OKVED_CODES)} кодов ОКВЭД)...")
    companies = fetch_all_companies(session)

    new_inns = set(companies.keys())
    existing_inns = set(existing.keys())

    kept = new_inns & existing_inns
    added = new_inns - existing_inns
    removed = existing_inns - new_inns

    log.info(f"Обновлено (сохраняем ФИО): {len(kept)}")
    log.info(f"Новые компании: {len(added)}")
    log.info(f"Не найдены в bo.nalog: {len(removed)}")

    rows = []
    for inn in tqdm(sorted(new_inns), desc="Сборка строк"):
        ex = existing.get(inn)
        rows.append(build_row(inn, companies[inn], fstec, ex))

    write_excel(OUTPUT_FILE, rows)
    log.info(f"Сохранено {len(rows)} компаний в {OUTPUT_FILE}")

    if removed:
        inactive_rows = [existing[inn] for inn in sorted(removed)]
        write_excel(INACTIVE_FILE, inactive_rows, title="Не найдены в bo.nalog")
        log.info(f"Сохранено {len(inactive_rows)} не найденных в {INACTIVE_FILE}")

    with_fstec = sum(1 for inn in new_inns if inn in fstec)
    with_revenue = sum(1 for c in companies.values() if c["revenue"])
    with_fio = sum(1 for inn in new_inns if existing.get(inn, [""] * 17)[5])
    log.info(f"С выручкой: {with_revenue}")
    log.info(f"С лицензиями ФСТЭК: {with_fstec}")
    log.info(f"С ФИО (из прошлых запусков): {with_fio}")


if __name__ == "__main__":
    main()
