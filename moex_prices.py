import os
import re
import shutil
import requests
import zipfile

from pathlib import Path
from datetime import datetime
from urllib.parse import quote

try:
    from lxml import etree as LET
    HAS_LXML = True
    ET = LET          # используем lxml для всего
except ImportError:
    HAS_LXML = False
    LET = None
    import xml.etree.ElementTree as ET


# ============================================================
# НАСТРОЙКИ
# ============================================================

MOEX_URL = "https://iss.moex.com/iss"
COINGECKO_URL = "https://api.coingecko.com/api/v3"

SHEET_NAME = "Data"
DASHBOARD_SHEET_NAME = "Dashboard"
PROTECTED_SHEET_NAME = "Analisys"

TARGET_FILE_NAME = "Investments.xlsx"
SCRIPT_DIR = Path(os.environ.get("SCRIPT_DIR", ".")).resolve()

INSTRUMENT_COLUMN = 1
PRICE_COLUMN = 4

USD_RATE_CELL = "C6"
UPDATE_DATE_CELL = "C1"

UPDATE_DATE_FORMAT = "%d.%m.%Y %H:%M:%S"

REQUEST_TIMEOUT = 30
CREATE_BACKUP = False
CRYPTO_CURRENCY = "rub"


# ============================================================
# SSL И HTTP-СЕССИИ
# ============================================================

MOEX_CERTIFICATE = Path.home() / "moex_bundle_2024.pem"
os.environ["REQUESTS_CA_BUNDLE"] = str(MOEX_CERTIFICATE)

if not MOEX_CERTIFICATE.is_file():
    raise FileNotFoundError(
        f"Не найден файл сертификатов MOEX:\n{MOEX_CERTIFICATE}\n"
        "Проверь расположение файла."
    )

print(f"Сертификат MOEX: {MOEX_CERTIFICATE}")

moex_session = requests.Session()
moex_session.verify = str(MOEX_CERTIFICATE)
moex_session.headers.update({"User-Agent": "InvestmentPortfolioUpdater/5.0"})

session = requests.Session()
session.headers.update({"User-Agent": "InvestmentPortfolioUpdater/5.0"})


# ============================================================
# СПРАВОЧНИКИ
# ============================================================

KNOWN_OFZ = {"26253": "SU26253RMFS3"}

CRYPTO_ALIASES = {
    "TON": "the-open-network", "TONCOIN": "the-open-network",
    "BITCOIN": "bitcoin", "BTC": "bitcoin",
    "ETHEREUM": "ethereum", "ETH": "ethereum",
    "SOLANA": "solana", "SOL": "solana",
    "XRP": "ripple", "RIPPLE": "ripple",
    "BNB": "binancecoin",
    "DOGE": "dogecoin", "DOGECOIN": "dogecoin",
    "ADA": "cardano", "CARDANO": "cardano",
    "TRX": "tron", "TRON": "tron",
    "LTC": "litecoin", "DOT": "polkadot",
    "AVAX": "avalanche-2", "LINK": "chainlink",
    "SHIB": "shiba-inu", "XLM": "stellar",
    "BCH": "bitcoin-cash", "ETC": "ethereum-classic",
    "NEAR": "near", "SUI": "sui", "APT": "aptos", "NOT": "notcoin",
    "USDT": "tether", "TETHER": "tether",
    "USDC": "usd-coin", "DAI": "dai",
    "ATOM": "cosmos", "UNI": "uniswap", "FIL": "filecoin",
    "ICP": "internet-computer", "HBAR": "hedera",
    "MATIC": "matic-network", "POL": "polygon-ecosystem-token",
    "AAVE": "aave", "PEPE": "pepe", "FLOKI": "floki",
    "OP": "optimism", "ARB": "arbitrum", "INJ": "injective-protocol",
    "SEI": "sei-network", "KAS": "kaspa",
    "WIF": "dogwifcoin", "BONK": "bonk",
}

crypto_cache = {}


# ============================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ============================================================

def normalize_name(name):
    return re.sub(r"[^A-Z0-9]", "", str(name).upper().strip())


def get_json(url, params=None, http_session=None):
    client = http_session or session
    response = client.get(url, params=params, timeout=REQUEST_TIMEOUT)
    response.raise_for_status()
    return response.json()


def find_excel_file():
    target = SCRIPT_DIR / TARGET_FILE_NAME
    if target.exists() and target.is_file():
        return target
    try:
        for candidate in SCRIPT_DIR.iterdir():
            if (candidate.is_file()
                    and candidate.suffix.lower() == ".xlsx"
                    and candidate.name.lower() == TARGET_FILE_NAME.lower()):
                return candidate
    except Exception:
        pass
    return None


# ============================================================
# КРИПТОВАЛЮТЫ
# ============================================================

def get_crypto_id(name):
    name = str(name).strip()
    if name.upper().startswith("CRYPTO:"):
        name = name[7:].strip()
    normalized = normalize_name(name)
    if normalized in crypto_cache:
        return crypto_cache[normalized]
    if normalized in CRYPTO_ALIASES:
        crypto_cache[normalized] = CRYPTO_ALIASES[normalized]
        return crypto_cache[normalized]

    data = get_json(f"{COINGECKO_URL}/search", params={"query": name})
    coins = data.get("coins", [])
    if not coins:
        return None

    exact_name = [c for c in coins
                  if normalize_name(c.get("name", "")) == normalized]
    exact_symbol = [c for c in coins
                    if normalize_name(c.get("symbol", "")) == normalized]
    candidates = exact_name or exact_symbol
    if not candidates:
        return None

    candidates.sort(key=lambda c: (
        c.get("market_cap_rank") is None,
        c.get("market_cap_rank") or 999999
    ))
    crypto_cache[normalized] = candidates[0]["id"]
    return crypto_cache[normalized]


def get_crypto_price(name):
    crypto_id = get_crypto_id(name)
    if not crypto_id:
        print(f"[КРИПТО] {name}: монета не найдена")
        return None
    data = get_json(
        f"{COINGECKO_URL}/simple/price",
        params={"ids": crypto_id, "vs_currencies": CRYPTO_CURRENCY,
                "precision": "full"}
    )
    coin_data = data.get(crypto_id)
    if not coin_data:
        return None
    price_rub = coin_data.get("rub")
    if price_rub is None:
        return None
    price_rub = float(price_rub)
    if price_rub <= 0:
        return None
    return price_rub


# ============================================================
# АКЦИИ MOEX
# ============================================================

def get_stock_price(ticker):
    ticker = ticker.strip().upper()
    url = (f"{MOEX_URL}/engines/stock/markets/shares/"
           f"boards/TQBR/securities/{quote(ticker)}.json")
    data = get_json(
        url,
        params={"iss.meta": "off", "iss.only": "marketdata",
                "marketdata.columns": "SECID,LAST"},
        http_session=moex_session
    )
    marketdata = data.get("marketdata", {})
    if not marketdata.get("data"):
        return None
    row = dict(zip(marketdata["columns"], marketdata["data"][0]))
    price = row.get("LAST")
    if price is None:
        return None
    return float(price)


# ============================================================
# ОФЗ
# ============================================================

def search_ofz(name):
    name = str(name).strip().upper()
    if re.fullmatch(r"SU[A-Z0-9]+", name):
        return name
    number = re.search(r"\b\d{5}\b", name)
    if not number:
        print(f"[ОФЗ] Не найден номер выпуска: {name}")
        return None
    bond_number = number.group(0)
    fallback = KNOWN_OFZ.get(bond_number)

    data = get_json(
        f"{MOEX_URL}/securities.json",
        params={"q": bond_number, "iss.meta": "off",
                "iss.only": "securities"},
        http_session=moex_session
    )
    block = data.get("securities", {})
    columns = block.get("columns", [])
    rows = block.get("data", [])
    candidates = []
    for row in rows:
        security = dict(zip(columns, row))
        secid = str(security.get("SECID") or "").upper()
        shortname = str(security.get("SHORTNAME") or "").upper()
        fullname = str(security.get("NAME") or "").upper()
        description = shortname + " " + fullname
        if not secid.startswith("SU"):
            continue
        if bond_number not in description and bond_number not in secid:
            continue
        candidates.append(secid)
    candidates = list(set(candidates))
    if len(candidates) == 1:
        return candidates[0]
    if fallback:
        print(f"[ОФЗ] Резервный тикер: {fallback}")
        return fallback
    if len(candidates) > 1:
        print(f"[ОФЗ] Несколько вариантов: {candidates}")
    else:
        print(f"[ОФЗ] Выпуск не найден: {name}")
    return None


def get_ofz_price(name):
    ticker = search_ofz(name)
    if not ticker:
        return None
    url = (f"{MOEX_URL}/engines/stock/markets/bonds/"
           f"boards/TQOB/securities/{quote(ticker)}.json")
    data = get_json(
        url,
        params={"iss.meta": "off", "iss.only": "marketdata,securities",
                "marketdata.columns": "LAST",
                "securities.columns": "FACEVALUE"},
        http_session=moex_session
    )
    marketdata = data.get("marketdata", {})
    securities = data.get("securities", {})
    if not marketdata.get("data"):
        print(f"[ОФЗ] Нет котировки: {name}")
        return None
    market = dict(zip(marketdata["columns"], marketdata["data"][0]))
    security = {}
    if securities.get("data"):
        security = dict(zip(securities["columns"], securities["data"][0]))
    price_percent = market.get("LAST")
    facevalue = security.get("FACEVALUE")
    if price_percent is None or facevalue is None:
        print(f"[ОФЗ] Недостаточно данных: {name}")
        return None
    price_rub = float(price_percent) * float(facevalue) / 100
    return round(price_rub, 2)


# ============================================================
# ТИП ИНСТРУМЕНТА
# ============================================================

def is_ofz(instrument):
    name = instrument.upper()
    return ("ОФЗ" in name
            or bool(re.search(r"\bSU[A-Z0-9]+\b", name)))


def is_crypto(instrument):
    name = instrument.strip()
    if name.upper().startswith("CRYPTO:"):
        return True
    return normalize_name(name) in CRYPTO_ALIASES


# ============================================================
# КУРС USD
# ============================================================

def get_usd_rate():
    url = "https://www.cbr-xml-daily.ru/daily_json.js"
    try:
        data = get_json(url)
        usd = data.get("Valute", {}).get("USD")
        if not usd:
            print("[КУРС USD] В ответе API нет данных по USD")
            return None
        value = usd.get("Value")
        if value is None:
            print("[КУРС USD] Не удалось извлечь курс")
            return None
        return float(value)
    except Exception as error:
        print(f"[КУРС USD] Ошибка получения курса: {error}")
        return None


# ============================================================
# РЕЗЕРВНАЯ КОПИЯ
# ============================================================

def create_backup(path):
    path = Path(path).resolve()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = path.with_name(
        f"{path.stem}_backup_{timestamp}{path.suffix}"
    )
    shutil.copy2(path, backup_path)
    return backup_path


# ============================================================
# XML: NAMESPACE-СОХРАНЯЮЩАЯ СЕРИАЛИЗАЦИЯ
# ============================================================

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"


def parse_sheet_xml(xml_bytes):
    m = re.match(rb"^\s*(<\?xml[^?]*\?>)", xml_bytes)
    declaration = m.group(1) if m else (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    )
    if HAS_LXML:
        parser = LET.XMLParser(
            remove_blank_text=False,
            resolve_entities=False,
            huge_tree=True
        )
        root = LET.fromstring(xml_bytes, parser)
        nsmap = dict(root.nsmap)
        return root, nsmap, declaration
    else:
        root = ET.fromstring(xml_bytes)
        nsmap = extract_nsmap_from_bytes(xml_bytes)
        return root, nsmap, declaration


def extract_nsmap_from_bytes(xml_bytes):
    text = xml_bytes.decode("utf-8", errors="replace")
    m = re.search(r"<([A-Za-z0-9_:\-]+)([^>]*)>", text)
    if not m:
        return {}
    attrs = m.group(2)
    nsmap = {}
    for am in re.finditer(
        r'xmlns:([A-Za-z0-9_\-]+)\s*=\s*"([^"]*)"', attrs
    ):
        nsmap[am.group(1)] = am.group(2)
    dm = re.search(r'xmlns\s*=\s*"([^"]*)"', attrs)
    if dm:
        nsmap[""] = dm.group(1)
    return nsmap


def _inject_missing_xmlns(body_text, original_nsmap):
    missing = []
    for prefix, uri in original_nsmap.items():
        if prefix == "":
            continue
        if f'xmlns:{prefix}=' not in body_text:
            missing.append((prefix, uri))
    if not missing:
        return body_text
    insert = "".join(f' xmlns:{p}="{u}"' for p, u in missing)
    return re.sub(
        r"(<[A-Za-z0-9_:\-]+)([^>]*?)(/?>)",
        lambda mm: mm.group(1) + mm.group(2) + insert + mm.group(3),
        body_text,
        count=1
    )


def serialize_sheet_xml(root, original_nsmap, declaration):
    if HAS_LXML:
        body = LET.tostring(root, encoding="utf-8",
                            xml_declaration=False)
        body_text = body.decode("utf-8", errors="replace")
        body_text = _inject_missing_xmlns(body_text, original_nsmap)
        return declaration + b"\n" + body_text.encode("utf-8")
    else:
        for prefix, uri in original_nsmap.items():
            if prefix == "":
                try:
                    ET.register_namespace("", uri)
                except Exception:
                    pass
            else:
                try:
                    ET.register_namespace(prefix, uri)
                except Exception:
                    pass
        body = ET.tostring(root, encoding="utf-8",
                           xml_declaration=False)
        body_text = body.decode("utf-8", errors="replace")
        body_text = _inject_missing_xmlns(body_text, original_nsmap)
        return declaration + b"\n" + body_text.encode("utf-8")


# ============================================================
# ПОИСК XML ЛИСТА
# ============================================================

def get_sheet_xml_path(xlsx_path, sheet_name):
    ns = {"main": NS_MAIN, "rel": NS_REL, "pkg": NS_PKG}
    with zipfile.ZipFile(xlsx_path, "r") as archive:
        workbook_xml = ET.fromstring(archive.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        relationships = {}
        for rel in rels_xml.findall("pkg:Relationship", ns):
            relationships[rel.attrib["Id"]] = rel.attrib["Target"]
        for sheet in workbook_xml.findall("main:sheets/main:sheet", ns):
            if sheet.attrib.get("name") != sheet_name:
                continue
            rel_id = sheet.attrib[f"{{{NS_REL}}}id"]
            target = relationships.get(rel_id)
            if not target:
                raise RuntimeError("Не удалось определить XML листа.")
            if target.startswith("/"):
                return target.lstrip("/")
            return str(Path("xl") / target).replace("\\", "/")
    return None


# ============================================================
# SHARED STRINGS
# ============================================================

def load_shared_strings(xlsx_path):
    with zipfile.ZipFile(xlsx_path, "r") as archive:
        if "xl/sharedStrings.xml" not in archive.namelist():
            return []
        root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    strings = []
    for si in root.findall(f"{{{NS_MAIN}}}si"):
        parts = []
        for t in si.iter(f"{{{NS_MAIN}}}t"):
            if t.text:
                parts.append(t.text)
        strings.append("".join(parts))
    return strings


# ============================================================
# СТИЛИ: текстовый формат @ (numFmtId=49)
# ============================================================

def ensure_text_style(xlsx_path):
    with zipfile.ZipFile(xlsx_path, "r") as archive:
        if "xl/styles.xml" not in archive.namelist():
            return 0, None
        styles_bytes = archive.read("xl/styles.xml")

    root = ET.fromstring(styles_bytes)

    cell_xfs = root.find(f"{{{NS_MAIN}}}cellXfs")
    if cell_xfs is None:
        return 0, None

    xf_list = cell_xfs.findall(f"{{{NS_MAIN}}}xf")

    for idx, xf in enumerate(xf_list):
        if xf.attrib.get("numFmtId") == "49":
            print(f"[СТИЛЬ] Найден текстовый стиль: s={idx}")
            return idx, None

    new_xf = ET.SubElement(cell_xfs, f"{{{NS_MAIN}}}xf")
    new_xf.attrib["numFmtId"] = "49"
    new_xf.attrib["fontId"] = "0"
    new_xf.attrib["fillId"] = "0"
    new_xf.attrib["borderId"] = "0"
    new_xf.attrib["xfId"] = "0"
    new_xf.attrib["applyNumberFormat"] = "1"

    new_idx = len(xf_list)
    cell_xfs.attrib["count"] = str(new_idx + 1)

    if HAS_LXML:
        styles_bytes_new = LET.tostring(
            root,
            encoding="utf-8",
            xml_declaration=True
        )
    else:
        styles_bytes_new = ET.tostring(
            root,
            encoding="utf-8",
            xml_declaration=True
        )

    print(f"[СТИЛЬ] Создан текстовый стиль: s={new_idx}")

    return new_idx, styles_bytes_new


# ============================================================
# ЧТЕНИЕ / ЗАПИСЬ ЯЧЕЕК
# ============================================================

def parse_cell_ref(ref):
    m = re.match(r"([A-Z]+)(\d+)", ref)
    if not m:
        return None, None
    return m.group(1), int(m.group(2))


def _find_sheet_data(root):
    return root.find(f"{{{NS_MAIN}}}sheetData")


def _ensure_row(sheet_data, row_idx):
    for row in sheet_data.findall(f"{{{NS_MAIN}}}row"):
        if int(row.attrib.get("r", "0")) == row_idx:
            return row
    return ET.SubElement(sheet_data, f"{{{NS_MAIN}}}row",
                         {"r": str(row_idx)})


def _ensure_cell(row, ref):
    for c in row.findall(f"{{{NS_MAIN}}}c"):
        if c.attrib.get("r") == ref:
            return c
    return ET.SubElement(row, f"{{{NS_MAIN}}}c", {"r": ref})


def get_cell_value(root, row_idx, col_letter, shared_strings):
    sheet_data = _find_sheet_data(root)
    if sheet_data is None:
        return None
    for row in sheet_data.findall(f"{{{NS_MAIN}}}row"):
        if int(row.attrib.get("r", "0")) != row_idx:
            continue
        for c in row.findall(f"{{{NS_MAIN}}}c"):
            col, rr = parse_cell_ref(c.attrib.get("r", ""))
            if col != col_letter or rr != row_idx:
                continue
            t = c.attrib.get("t")
            v = c.find(f"{{{NS_MAIN}}}v")
            if t == "s" and v is not None and v.text is not None:
                idx = int(v.text)
                if 0 <= idx < len(shared_strings):
                    return shared_strings[idx]
                return None
            if t == "inlineStr":
                is_el = c.find(f"{{{NS_MAIN}}}is")
                if is_el is not None:
                    parts = []
                    for tt in is_el.iter(f"{{{NS_MAIN}}}t"):
                        if tt.text:
                            parts.append(tt.text)
                    return "".join(parts)
                return None
            if v is not None and v.text is not None:
                return v.text
            return None
    return None


def set_cell_number(root, row_idx, col_letter, value, style_id=None):
    sheet_data = _find_sheet_data(root)
    if sheet_data is None:
        sheet_data = ET.SubElement(root, f"{{{NS_MAIN}}}sheetData")
    row = _ensure_row(sheet_data, row_idx)
    ref = f"{col_letter}{row_idx}"
    cell = _ensure_cell(row, ref)
    if style_id is None:
        existing_s = cell.attrib.get("s")
        if existing_s is not None:
            style_id = int(existing_s)
    if style_id is not None:
        cell.attrib["s"] = str(style_id)
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop("t", None)
    v = ET.SubElement(cell, f"{{{NS_MAIN}}}v")
    if isinstance(value, float):
        v.text = repr(value)
    else:
        v.text = str(value)


def set_cell_string(root, row_idx, col_letter, value,
                    style_id=None):
    sheet_data = _find_sheet_data(root)
    if sheet_data is None:
        sheet_data = ET.SubElement(root, f"{{{NS_MAIN}}}sheetData")
    row = _ensure_row(sheet_data, row_idx)
    ref = f"{col_letter}{row_idx}"
    cell = _ensure_cell(row, ref)

    if style_id is not None:
        cell.attrib["s"] = str(style_id)
    else:
        existing_s = cell.attrib.get("s")
        if existing_s is not None:
            cell.attrib["s"] = existing_s

    for child in list(cell):
        cell.remove(child)

    cell.attrib["t"] = "inlineStr"

    is_el = ET.SubElement(cell, f"{{{NS_MAIN}}}is")
    t = ET.SubElement(is_el, f"{{{NS_MAIN}}}t")
    t.text = str(value)


# ============================================================
# ПРЯМАЯ ПРАВКА XLSX
# ============================================================

def update_xlsx_direct(xlsx_path, data_prices,
                       dashboard_usd, dashboard_date):
    data_xml = get_sheet_xml_path(xlsx_path, SHEET_NAME)
    if not data_xml:
        raise RuntimeError(f"Лист {SHEET_NAME} не найден.")
    dash_xml = get_sheet_xml_path(xlsx_path, DASHBOARD_SHEET_NAME)
    if not dash_xml:
        raise RuntimeError(f"Лист {DASHBOARD_SHEET_NAME} не найден.")

    with zipfile.ZipFile(xlsx_path, "r") as archive:
        data_bytes_orig = archive.read(data_xml)
        dash_bytes_orig = archive.read(dash_xml)

    # Data
    data_root, data_nsmap, data_decl = parse_sheet_xml(data_bytes_orig)
    for row_idx, price in data_prices.items():
        set_cell_number(data_root, row_idx, "D", price)
    data_bytes_new = serialize_sheet_xml(data_root, data_nsmap, data_decl)

    # Dashboard
    dash_root, dash_nsmap, dash_decl = parse_sheet_xml(dash_bytes_orig)

    if dashboard_usd is not None:
        set_cell_number(dash_root, 6, "C", dashboard_usd)

    print(f"[DEBUG] dashboard_date = {dashboard_date!r}")

    text_style_idx, styles_bytes_new = ensure_text_style(xlsx_path)

    set_cell_string(
        dash_root,
        1,
        "C",
        dashboard_date,
        style_id=text_style_idx
    )

    dash_bytes_new = serialize_sheet_xml(dash_root, dash_nsmap, dash_decl)

    tmp_path = Path(xlsx_path).with_name(
        Path(xlsx_path).stem + "_tmp.xlsx"
    )
    with zipfile.ZipFile(xlsx_path, "r") as src, \
         zipfile.ZipFile(tmp_path, "w",
                         compression=zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            if item.filename == data_xml:
                dst.writestr(item, data_bytes_new)
            elif item.filename == dash_xml:
                dst.writestr(item, dash_bytes_new)
            elif (styles_bytes_new is not None
                  and item.filename == "xl/styles.xml"):
                dst.writestr(item, styles_bytes_new)
            else:
                dst.writestr(item, src.read(item.filename))
    shutil.move(str(tmp_path), str(xlsx_path))


# ============================================================
# ПРОВЕРКА C1
# ============================================================

def verify_c1(xlsx_path):
    try:
        dash_xml = get_sheet_xml_path(
            xlsx_path, DASHBOARD_SHEET_NAME
        )
        with zipfile.ZipFile(xlsx_path, "r") as archive:
            dash_root = ET.fromstring(archive.read(dash_xml))
        shared = load_shared_strings(xlsx_path)
        val = get_cell_value(dash_root, 1, "C", shared)
        print(f"[ПРОВЕРКА] C1 после записи = {val!r}")
    except Exception as error:
        print(f"[ПРОВЕРКА] Ошибка: {error}")


# ============================================================
# ОСНОВНАЯ ПРОГРАММА
# ============================================================

def main():
    print("\n======================================")
    print(" ОБНОВЛЕНИЕ ИНВЕСТИЦИОННОГО ПОРТФЕЛЯ")
    print("======================================")
    print(f"Папка скрипта: {SCRIPT_DIR}")
    print(f"Ищем файл:     {TARGET_FILE_NAME}")
    print(f"Защищённый лист: {PROTECTED_SHEET_NAME}")
    print(f"XML-движок:    "
          f"{'lxml' if HAS_LXML else 'ElementTree (fallback)'}")
    print(f"Формат даты:   {UPDATE_DATE_FORMAT}")
    print(f"Сейчас:        {datetime.now().strftime(UPDATE_DATE_FORMAT)}")
    print("======================================\n")

    path = find_excel_file()
    if not path:
        print(f"ОШИБКА: файл {TARGET_FILE_NAME} "
              f"не найден в папке {SCRIPT_DIR}")
        return

    original_path = path.resolve()
    print(f"Файл найден: {original_path}\n")

    try:
        if CREATE_BACKUP:
            backup = create_backup(original_path)
            print(f"Резервная копия: {backup}\n")

        data_xml = get_sheet_xml_path(original_path, SHEET_NAME)
        if not data_xml:
            print(f"Ошибка: лист {SHEET_NAME} не найден.")
            return

        shared_strings = load_shared_strings(original_path)

        with zipfile.ZipFile(original_path, "r") as archive:
            data_root = ET.fromstring(archive.read(data_xml))

        sheet_data = data_root.find(f"{{{NS_MAIN}}}sheetData")
        instruments = {}
        if sheet_data is not None:
            for row in sheet_data.findall(f"{{{NS_MAIN}}}row"):
                r = int(row.attrib.get("r", "0"))
                if r < 2:
                    continue
                value = get_cell_value(data_root, r, "A", shared_strings)
                if value and str(value).strip():
                    instruments[r] = str(value).strip()

    except Exception as error:
        print(f"Ошибка чтения файла: {error}")
        return

    updated_stocks = updated_ofz = updated_crypto = failed = 0
    data_prices = {}

    print("Начинаем обновление котировок...\n")

    for row_idx, instrument in instruments.items():
        try:
            if is_ofz(instrument):
                price = get_ofz_price(instrument)
                if price is None:
                    failed += 1
                    continue
                updated_ofz += 1
                print(f"[ОФЗ] {instrument}: {price:.2f} RUB")
            elif is_crypto(instrument):
                price = get_crypto_price(instrument)
                if price is None:
                    failed += 1
                    continue
                updated_crypto += 1
                print(f"[КРИПТО] {instrument}: {price:,.4f} RUB")
            else:
                price = get_stock_price(instrument)
                if price is None:
                    print(f"[АКЦИЯ] {instrument}: котировка отсутствует")
                    failed += 1
                    continue
                updated_stocks += 1
                print(f"[АКЦИЯ] {instrument}: {price:.4f} RUB")
            data_prices[row_idx] = price
        except requests.RequestException as error:
            print(f"[ИНТЕРНЕТ] {instrument}: {error}")
            failed += 1
        except Exception as error:
            print(f"[ОШИБКА] {instrument}: {error}")
            failed += 1

    usd_rate = get_usd_rate()
    if usd_rate is not None:
        print(f"\n[КУРС USD] {usd_rate:.2f} RUB")
    else:
        print("\n[КУРС USD] Не удалось получить курс. "
              "Ячейка не обновлена.")

    update_date = datetime.now().strftime("%d.%m.%Y %H:%M:%S")

    try:
        update_xlsx_direct(
            original_path, data_prices, usd_rate, update_date
        )
        print("\n[EXCEL] Книга успешно обновлена.")
    except PermissionError:
        print("\nОШИБКА: Закрой Excel и попробуй ещё раз.")
        return
    except Exception as error:
        print(f"\nОшибка сохранения: {error}")
        return

    verify_c1(original_path)

    total = updated_stocks + updated_ofz + updated_crypto
    print("\n======================================")
    print("              РЕЗУЛЬТАТ")
    print("======================================")
    print(f"Акции:             {updated_stocks}")
    print(f"ОФЗ:               {updated_ofz}")
    print(f"Криптовалюты:      {updated_crypto}")
    print("--------------------------------------")
    print(f"Всего обновлено:   {total}")
    print(f"Ошибок:            {failed}")
    print("--------------------------------------")
    print("Лист Data обновлён.")
    print("Лист Dashboard обновлён.")
    print(f"Лист {PROTECTED_SHEET_NAME} НЕ ТРОГАЛСЯ.")
    print("--------------------------------------")
    print(f"Файл: {original_path}")
    print("======================================\n")


# ============================================================
# ЗАПУСК
# ============================================================

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nОбновление прервано пользователем.")
    finally:
        moex_session.close()
        session.close()
