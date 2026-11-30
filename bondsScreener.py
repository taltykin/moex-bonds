"""
Профессиональный скринер облигаций Московской Биржи (ISS MOEX API + Открытые рейтинги АКРА/Эксперт РА) v16.
Архитектура фильтрации от общего к частному:
- Уровень 1 (База): Эмитент, Тип купона, Срок, Оферта и Амортизация (всегда активны).
- Уровень 2 (Качество): Кредитный рейтинг (АКРА/Эксперт РА/НКР/НРА) и Ликвидность.
- Уровень 3 (Тонкая настройка): Модульный блок `use_advanced_filters` (YTM, купон, ТКД, цена, частота выплат).
"""

import sys
import re
import math
import argparse
import requests
import pandas as pd
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ==============================================================================
# 🎯 НАСТРОЙКИ СКРИНЕРА (ОТ ОБЩЕГО К ЧАСТНОМУ)
# ==============================================================================
CONFIG = {
    # === ВЫВОД И СОРТИРОВКА ===
    "output_mode": "terminal",              # "terminal", "file", "both"
    "output_filename": "screened_bonds.xlsx",
    "sort_by": "ytm",                   # "ytm", "tkd", "coupon_rate", "rating", "maturity", "price", "volume", "smart"
    "sort_order": "desc",               # "desc" (по убыванию), "asc" (по возрастанию)
    "show_funnel": True,                # Показывать воронку отсева после каждого уровня

    # === УРОВЕНЬ 1: БАЗОВЫЕ ПАРАМЕТРЫ ВЫПУСКА (Всегда активны) ===
    "issuer_type": "corporate",               # "all", "corporate", "ofz", "municipal"
    "coupon_type": "fixed",             # "all", "fixed", "floater"
    "min_days_to_mat": 280,             # Мин. дней до погашения (None = без ограничения)
    "max_days_to_mat": 400,           # Макс. дней до погашения (None = без ограничения)
    "has_offer": "no",                  # "no" (без оферты), "yes" (с офертой), "any" (не важно)
    "has_amortization": "no",           # "no" (без амортизации), "yes" (с амортизацией), "any" (не важно)

    # === УРОВЕНЬ 2: НАДЁЖНОСТЬ И ЛИКВИДНОСТЬ (Всегда активны) ===
    "min_rating": "all",                # "AAA", "AA+", ..., "BB-", "B-" или "all" / None
    "max_rating": "BBB",                # Верхняя граница рейтинга или "all" / None
    "allow_unrated": True,              # True = оставлять бумаги без опубликованного рейтинга; False = исключать
    "min_volume_rub": 0,           # Мин. дневной оборот в ₽ (0 = не фильтровать по обороту)

    # === УРОВЕНЬ 3: МОДУЛЬ ТОНКОЙ НАСТРОЙКИ (Доходность, цена, частота купона) ===
    "use_advanced_filters": True,      # <-- True = включить блок ниже; False = пропустить весь блок
    "advanced_filters": {
        "coupon_freq": ["monthly", "quarterly"],  # "all" или список: ["monthly", "quarterly", "semi", "annual"]
        "min_price_pct": 99.0,          # Мин. чистая цена (% от номинала) или None
        "max_price_pct": 101.0,         # Макс. чистая цена (% от номинала) или None
        "min_ytm": 16.0,                # Мин. YTM (% годовых, для fixed) или None
        "max_ytm": 35.0,                # Макс. YTM (% годовых, для fixed) или None
        "min_coupon_rate": 15.0,        # Мин. ставка купона к номиналу (%) или None
        "max_coupon_rate": 21.0,        # Макс. ставка купона к номиналу (%) или None
        "min_current_coupon_yield": 15.0,  # Мин. текущая купонная доходность к цене (ТКД, %) или None
        "max_current_coupon_yield": 25.0,  # Макс. текущая купонная доходность к цене (ТКД, %) или None
    },

    # === СЕТЕВЫЕ НАСТРОЙКИ ===
    "proxy": None,                      # Например: "socks5h://127.0.0.1:1080" или None
}
# ==============================================================================


BOARDS_MAPPING = {
    "TQOB": "ОФЗ",
    "TQCB": "Корпоративная",
    "TQIR": "Муниципальная",
    "TQOD": "Муниципальная",
    "TQOY": "Корпоративная (ВДО/Квал)"
}

RATING_SCALE = [
    "D", "SD", "RD", "C", "CC", "CCC-", "CCC", "CCC+",
    "B-", "B", "B+",
    "BB-", "BB", "BB+",
    "BBB-", "BBB", "BBB+",
    "A-", "A", "A+",
    "AA-", "AA", "AA+",
    "AAA"
]
RATING_SCORE_MAP = {r: idx + 1 for idx, r in enumerate(RATING_SCALE)}

SORT_OPTIONS_MAP = {
    "ytm": ("YIELD", "Доходность к погашению (YTM, %)"),
    "tkd": ("CURRENT_COUPON_YIELD", "Текущая купонная доходность к цене (ТКД, %)"),
    "coupon_rate": ("COUPONPERCENT", "Ставка купона к номиналу (%)"),
    "coupon_rub": ("COUPONVALUE", "Сумма купонной выплаты (₽)"),
    "maturity": ("DAYS_TO_MAT", "Срок до погашения (дней)"),
    "price": ("CLEAN_PRICE_PCT", "Чистая цена (% от номинала)"),
    "volume": ("VALTODAY", "Объем торгов за день (₽)"),
    "nkd": ("ACCRUEDINT", "Накопленный купонный доход (НКД, ₽)"),
    "freq": ("PAYMENTS_PER_YEAR", "Периодичность выплат купона"),
    "rating": ("RATING_SCORE", "Кредитный рейтинг (AAA -> D)"),
    "smart": ("SMART_SCORE", "Умный рейтинг (Доходность + Ликвидность + Рейтинг)"),
}


def normalize_rating_code(raw_rating):
    if raw_rating is None or (isinstance(raw_rating, float) and pd.isna(raw_rating)):
        return None
    s = str(raw_rating).upper().strip()
    if not s or s in ["NONE", "NAN", "NULL", "—", "-", "Н/Д", "N/A"]:
        return None
    s = re.sub(r"\(RU\)|\|RU\||\.RU |^RU", "", s)
    s = s.replace(" ", "")
    match = re.search(r"(AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|B[+-]?|CCC[+-]?|CC|C|SD|RD|D)", s)
    if match:
        code = match.group(1)
        if code in RATING_SCORE_MAP:
            return code
    return None


def build_session(proxy=None, max_retries=1, pool_maxsize=25):
    import urllib3
    from requests.adapters import HTTPAdapter
    from urllib3.util.retry import Retry

    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    session = requests.Session()
    session.verify = False
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7",
        "Connection": "keep-alive"
    })
    retries = Retry(
        total=max_retries,
        backoff_factor=0.3,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"]
    )
    adapter = HTTPAdapter(max_retries=retries, pool_connections=pool_maxsize, pool_maxsize=pool_maxsize)
    session.mount("https://", adapter)
    session.mount("http://", adapter)

    if proxy:
        session.proxies.update({"http": proxy, "https": proxy})
    return session


def fetch_moex_bonds_data(proxy=None):
    all_rows = []
    errors = []
    session = build_session(proxy=proxy)

    for board in BOARDS_MAPPING.keys():
        url = (
            f"https://iss.moex.com/iss/engines/stock/markets/bonds/boards/{board}/securities.json"
            f"?iss.meta=off&iss.only=securities,marketdata"
        )
        try:
            r = session.get(url, timeout=25)
            if r.status_code != 200:
                errors.append(f"{board}: HTTP {r.status_code}")
                continue
            data = r.json()
            sec_block = data.get("securities", {})
            md_block = data.get("marketdata", {})
            if not sec_block.get("data") or not md_block.get("data"):
                continue
            sec_df = pd.DataFrame(sec_block["data"], columns=sec_block["columns"])
            md_df = pd.DataFrame(md_block["data"], columns=md_block["columns"])
            merged = pd.merge(sec_df, md_df, on="SECID", suffixes=("", "_md"))
            all_rows.append(merged)
        except Exception as e:
            errors.append(f"{board}: {type(e).__name__} ({e})")
            continue

    if not all_rows:
        if errors:
            print("Диагностика сетевой ошибки MOEX:")
            for err in errors:
                print(f"  - {err}")
        return pd.DataFrame()

    combined = pd.concat(all_rows, ignore_index=True)
    return combined.drop_duplicates(subset=["SECID"], keep="first")


def fetch_public_ratings_map(proxy=None):
    session = build_session(proxy=proxy, max_retries=0, pool_maxsize=6)
    ratings_map = {}

    urls = [
        "https://smart-lab.ru/q/bonds/",
        "https://smart-lab.ru/q/bonds/order_by_val_to_day/desc/page1/",
        "https://smart-lab.ru/q/bonds/order_by_val_to_day/desc/page2/",
        "https://smart-lab.ru/q/subfed/",
        "https://www.dohod.ru/analytic/bonds",
    ]

    def fetch_one_page(url):
        local_map = {}
        try:
            r = session.get(url, timeout=(3, 5))
            if r.status_code != 200 or not r.text:
                return local_map
            tr_blocks = re.findall(r"<tr[^>]*>(.*?)</tr>", r.text, flags=re.S | re.I)
            for tr in tr_blocks:
                sec_match = re.search(r"/q/(?:bonds|ofz|subfed)/([A-Z0-9]{10,14})", tr, flags=re.I)
                if not sec_match:
                    sec_match = re.search(r"\b((?:RU000|SU2|XS0)[A-Z0-9]{7,10})\b", tr, flags=re.I)
                if not sec_match:
                    continue
                secid = sec_match.group(1).upper()
                tds = re.findall(r"<td[^>]*>(.*?)</td>", tr, flags=re.S | re.I)
                for td in tds:
                    c_clean = re.sub(r"<[^>]+>", " ", td).strip()
                    if 1 <= len(c_clean) <= 14:
                        if re.fullmatch(r"(?:ru|RU)?\s*(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|B[+-]?|CCC[+-]?|CC|C|SD|RD|D)\s*(?:\(RU\)|\.ru)?", c_clean, flags=re.I):
                            norm = normalize_rating_code(c_clean)
                            if norm:
                                score = RATING_SCORE_MAP[norm]
                                if secid not in local_map or score > local_map[secid]["score"]:
                                    local_map[secid] = {"rating": norm, "label": norm, "score": score}
                                break
        except Exception:
            pass
        return local_map

    with ThreadPoolExecutor(max_workers=5) as ex:
        for res in ex.map(fetch_one_page, urls):
            for k, v in res.items():
                if k not in ratings_map or v["score"] > ratings_map[k]["score"]:
                    ratings_map[k] = v

    return ratings_map


def check_bond_schedule_details(secid, session):
    """
    Быстрая проверка графика купонов (с пагинацией до погашения), амортизации и оферты
    через единую переиспользуемую HTTP-сессию (1 запрос для 95% бумаг).
    """
    has_amort = False
    has_offer = False
    is_floater = False
    today_str = datetime.now().strftime("%Y-%m-%d")

    try:
        start = 0
        all_future_coupons = []
        c_cols_saved = []

        while True:
            url = (
                f"https://iss.moex.com/iss/statistics/engines/stock/markets/bonds/bondization/{secid}.json"
                f"?iss.meta=off&limit=100&start={start}"
            )
            r = session.get(url, timeout=(3, 6))
            if r.status_code != 200:
                break
            data = r.json()

            if start == 0:
                amort_block = data.get("amortizations", {})
                amort_rows = amort_block.get("data", [])
                amort_cols = amort_block.get("columns", [])
                if len(amort_rows) > 1:
                    has_amort = True
                elif len(amort_rows) == 1 and amort_cols:
                    row_dict = dict(zip(amort_cols, amort_rows[0]))
                    prc = row_dict.get("valueprc")
                    if prc is not None and float(prc) < 100.0:
                        has_amort = True

                offers_block = data.get("offers", {})
                offers_rows = offers_block.get("data", [])
                offers_cols = offers_block.get("columns", [])
                if offers_rows and offers_cols:
                    date_idx = offers_cols.index("offerdate") if "offerdate" in offers_cols else -1
                    for o_row in offers_rows:
                        if date_idx != -1 and o_row[date_idx] and str(o_row[date_idx]) >= today_str:
                            has_offer = True
                            break

            coupons_block = data.get("coupons", {})
            c_rows = coupons_block.get("data", [])
            c_cols = coupons_block.get("columns", [])
            if not c_rows or not c_cols:
                break
            c_cols_saved = c_cols
            cdate_idx = c_cols.index("coupondate") if "coupondate" in c_cols else -1
            for row in c_rows:
                if cdate_idx != -1 and row[cdate_idx] and str(row[cdate_idx]) > today_str:
                    all_future_coupons.append(row)

            cursor_block = data.get("coupons.cursor", {})
            cur_rows = cursor_block.get("data", [])
            cur_cols = cursor_block.get("columns", [])
            if cur_rows and cur_cols and "TOTAL" in cur_cols and "PAGESIZE" in cur_cols:
                total = cur_rows[0][cur_cols.index("TOTAL")]
                page_size = cur_rows[0][cur_cols.index("PAGESIZE")]
                start += page_size
                if start >= total:
                    break
            else:
                if len(c_rows) < 100:
                    break
                start += len(c_rows)

        if len(all_future_coupons) >= 2 and c_cols_saved:
            vrub_idx = c_cols_saved.index("value_rub") if "value_rub" in c_cols_saved else -1
            vprc_idx = c_cols_saved.index("valueprc") if "valueprc" in c_cols_saved else -1
            unknown_count = 0
            for fc in all_future_coupons[1:]:
                v_rub = fc[vrub_idx] if vrub_idx != -1 else None
                v_prc = fc[vprc_idx] if vprc_idx != -1 else None
                if (v_rub is None or float(v_rub) == 0.0) and (v_prc is None or float(v_prc) == 0.0):
                    unknown_count += 1
            if unknown_count >= 1:
                is_floater = True

    except Exception:
        pass

    return secid, has_amort, has_offer, is_floater


def normalize_freq_list(freq_arg):
    if freq_arg is None or freq_arg == "all":
        return None

    if isinstance(freq_arg, str):
        items = [x.strip().lower() for x in freq_arg.replace(",", " ").replace(";", " ").split() if x.strip()]
    elif isinstance(freq_arg, (list, tuple, set)):
        items = [str(x).strip().lower() for x in freq_arg]
    else:
        items = [str(freq_arg).strip().lower()]

    valid_counts = set()
    for item in items:
        if item in ["monthly", "12", "месячные", "ежемесячно", "ежемесячные", "месяц"]:
            valid_counts.add(12)
        elif item in ["quarterly", "4", "квартальные", "квартал", "раз в квартал"]:
            valid_counts.add(4)
        elif item in ["semi", "2", "полугодовые", "полгода", "раз в полгода", "полугодие"]:
            valid_counts.add(2)
        elif item in ["annual", "1", "годовые", "раз в год", "год"]:
            valid_counts.add(1)
        elif item.isdigit():
            valid_counts.add(int(item))
        elif item == "all":
            return None

    return valid_counts if valid_counts else None


def detect_coupon_type(row):
    ctype_raw = str(row.get("COUPONTYPE", "")).lower()
    if any(k in ctype_raw for k in ["плавающ", "перемен", "float", "var"]):
        return "Плавающий"

    name = str(row.get("SHORTNAME", "")).upper()
    secid = str(row.get("SECID", "")).upper()
    full_name = str(row.get("NAME", "")).upper()

    markers = ["ПК", "-ПК", " ПК", "ФЛ", "-ФЛ", "ФЛОАТ", "FLOAT", "RUONIA", "КС+", "КС +", "КС-", "KEYRATE"]
    if any(m in name or m in full_name for m in markers) or secid.startswith("SU29"):
        return "Плавающий"

    cp = row.get("COUPONPERCENT")
    yld = row.get("YIELD")
    days = row.get("DAYS_TO_MAT")

    if pd.notnull(days) and days > 14:
        if pd.notnull(cp) and cp > 0:
            if pd.isna(yld) or yld == 0:
                return "Плавающий"
        elif pd.isna(cp) or cp == 0:
            if pd.isna(yld) or yld == 0:
                return "Плавающий"

    return "Постоянный / Фиксированный"


def apply_sorting(df, sort_by, sort_order):
    if df.empty:
        return df

    sb = str(sort_by).lower().strip()
    so = str(sort_order).lower().strip()
    ascending = so in ["asc", "up", "по возрастанию", "возрастание"]

    def calc_smart_score(row):
        y = row["YIELD"] if pd.notnull(row["YIELD"]) and row["YIELD"] > 0 else (row["CURRENT_COUPON_YIELD"] if pd.notnull(row["CURRENT_COUPON_YIELD"]) else 0.0)
        vol = max(float(row["VALTODAY"]) if pd.notnull(row["VALTODAY"]) else 1.0, 1.0)
        r_score = float(row["RATING_SCORE"]) if pd.notnull(row["RATING_SCORE"]) else 0.0
        return y * 0.70 + math.log10(vol) * 1.15 + r_score * 0.15

    df["SMART_SCORE"] = df.apply(calc_smart_score, axis=1)

    col_name, _ = SORT_OPTIONS_MAP.get(sb, ("YIELD", "Доходность к погашению (YTM, %)"))
    secondary_col = "YIELD" if col_name == "RATING_SCORE" else ("VALTODAY" if col_name != "VALTODAY" else "CURRENT_COUPON_YIELD")

    return df.sort_values(
        by=[col_name, secondary_col],
        ascending=[ascending, False],
        na_position="last"
    )


def screen_moex_bonds(cfg=None):
    c = CONFIG.copy()
    if cfg:
        c.update(cfg)

    output_mode = str(c["output_mode"]).lower()
    show_terminal = output_mode in ["terminal", "both"]
    save_file = output_mode in ["file", "both"]
    show_funnel = bool(c.get("show_funnel", True))
    proxy = c.get("proxy")

    ct = str(c["coupon_type"]).lower()
    is_floater_search = ct in ["floater", "плавающий", "флоатер"]

    effective_sort_by = str(c["sort_by"]).lower()
    if is_floater_search and effective_sort_by == "ytm":
        effective_sort_by = "tkd"

    _, sort_desc = SORT_OPTIONS_MAP.get(effective_sort_by, ("YIELD", "Доходность к погашению (YTM, %)"))
    order_desc = "по возрастанию" if str(c["sort_order"]).lower() == "asc" else "по убыванию"
    use_adv = bool(c.get("use_advanced_filters", False))
    adv = c.get("advanced_filters", {})

    if show_terminal:
        print("=" * 88)
        print("🔍 СКРИНЕР ОБЛИГАЦИЙ МОСБИРЖИ (ISS MOEX API) v16")
        print(f" • Сортировка:            {sort_desc} ({order_desc})")
        print(f" • Уровень 1 (База):      Эмитент={c['issuer_type']} | Купон={c['coupon_type']} | Срок={c['min_days_to_mat']}..{c['max_days_to_mat']} дн. | Оферта={c['has_offer']} | Аморт={c['has_amortization']}")
        print(f" • Уровень 2 (Качество):  Рейтинг={c['min_rating']}..{c['max_rating']} (без рейтинга: {c['allow_unrated']}) | Мин. оборот={c['min_volume_rub']:,.0f} ₽")
        print(f" • Уровень 3 (Доп. блок): {'ВКЛЮЧЕН' if use_adv else 'ВЫКЛЮЧЕН (обзорный режим)'}")
        print("=" * 88)

    raw_df = fetch_moex_bonds_data(proxy=proxy)
    if raw_df.empty:
        if show_terminal:
            print("Не удалось получить данные с Мосбиржи. Проверьте интернет-соединение.")
        return pd.DataFrame()

    need_ratings = (
        str(c["min_rating"]).lower() not in ["all", "none", ""]
        or str(c["max_rating"]).lower() not in ["all", "none", ""]
        or (not c["allow_unrated"])
        or effective_sort_by in ["rating", "smart"]
    )
    if need_ratings:
        print("Загружаем кредитные рейтинги (АКРА / Эксперт РА / НКР / НРА)...")
        public_ratings = fetch_public_ratings_map(proxy=proxy)
    else:
        public_ratings = {}

    df = raw_df.copy()
    num_cols = [
        "YIELD", "VALTODAY", "PREVPRICE", "ACCRUEDINT", "LAST",
        "COUPONPERCENT", "COUPONVALUE", "COUPONPERIOD", "INITIALFACEVALUE", "FACEVALUE", "LOTVALUE"
    ]
    for col in num_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    df["VALTODAY"] = df["VALTODAY"].fillna(0)
    df["ISSUER_TYPE"] = df["BOARDID"].map(BOARDS_MAPPING).fillna("Корпоративная")
    df["MATDATE"] = pd.to_datetime(df["MATDATE"], errors="coerce")
    today = pd.Timestamp.today()
    df["DAYS_TO_MAT"] = (df["MATDATE"] - today).dt.days
    df["CLEAN_PRICE_PCT"] = df["LAST"].combine_first(df["PREVPRICE"])
    df["CURRENT_COUPON_YIELD"] = (df["COUPONPERCENT"] / df["CLEAN_PRICE_PCT"]) * 100.0

    def resolve_rating(row):
        secid = str(row.get("SECID", "")).strip().upper()
        isin = str(row.get("ISIN", "")).strip().upper() if "ISIN" in row and pd.notnull(row["ISIN"]) else ""
        if row.get("ISSUER_TYPE") == "ОФЗ":
            return "AAA", "AAA (РФ)", RATING_SCORE_MAP["AAA"]
        for k in [secid, isin]:
            if k and k in public_ratings:
                info = public_ratings[k]
                return info["rating"], info["label"], info["score"]
        return None, "Нет рейтинга", 0

    rat_tuples = df.apply(resolve_rating, axis=1)
    df["RATING_CODE"] = [t[0] for t in rat_tuples]
    df["RATING_LABEL"] = [t[1] for t in rat_tuples]
    df["RATING_SCORE"] = [t[2] for t in rat_tuples]

    def calc_freq(period):
        if pd.isna(period) or period <= 0:
            return "—", 0
        freq = round(365 / period)
        if freq >= 11:
            return "12 (ежемес.)", 12
        elif freq == 4:
            return "4 (квартал)", 4
        elif freq == 2:
            return "2 (полугод.)", 2
        elif freq == 1:
            return "1 (годовой)", 1
        return f"{freq} раз/год", freq

    freq_tuples = df["COUPONPERIOD"].apply(calc_freq)
    df["FREQ_STR"] = [t[0] for t in freq_tuples]
    df["PAYMENTS_PER_YEAR"] = [t[1] for t in freq_tuples]

    def check_initial_amort(row):
        init_fv = row.get("INITIALFACEVALUE")
        curr_fv = row.get("FACEVALUE")
        if pd.notnull(init_fv) and pd.notnull(curr_fv) and curr_fv < init_fv:
            return True
        name = str(row.get("SHORTNAME", "")).upper()
        return ("АМОРТ" in name) or ("-АМ" in name)

    df["HAS_AMORT"] = df.apply(check_initial_amort, axis=1)

    offer_cols = [c_name for c_name in ["OFFERDATE", "BUYBACKDATE"] if c_name in df.columns]
    if offer_cols:
        df["HAS_OFFER"] = df[offer_cols[0]].notna() & (df[offer_cols[0]] != "") & (df[offer_cols[0]] != "0000-00-00")
    else:
        df["HAS_OFFER"] = False

    df["COUPON_TYPE_NAME"] = df.apply(detect_coupon_type, axis=1)

    def format_term(days):
        if pd.isna(days) or days < 0:
            return "—"
        years = int(days // 365)
        months = int((days % 365) // 30)
        return f"{years} г. {months} мес." if years > 0 else f"{months} мес."

    df["TERM_STR"] = df["DAYS_TO_MAT"].apply(format_term)
    funnel = [f"Всего на бирже: {len(df)}"]

    # ==========================================================================
    # УРОВЕНЬ 1: БАЗОВЫЕ ПАРАМЕТРЫ ВЫПУСКА (Эмитент, Купон, Срок, Первичная Оферта/Аморт)
    # ==========================================================================
    mask_l1 = pd.Series(True, index=df.index)

    it = str(c["issuer_type"]).lower()
    if it == "ofz":
        mask_l1 &= (df["ISSUER_TYPE"] == "ОФЗ")
    elif it in ["municipal", "mun", "муниципальные", "муниципальная"]:
        mask_l1 &= (df["ISSUER_TYPE"] == "Муниципальная")
    elif it in ["corporate", "corp", "корпоративные", "корпоративная"]:
        mask_l1 &= df["ISSUER_TYPE"].str.startswith("Корпоративная")

    if ct in ["fixed", "постоянный", "фиксированный"]:
        mask_l1 &= (df["COUPON_TYPE_NAME"] == "Постоянный / Фиксированный")
    elif is_floater_search:
        mask_l1 &= (df["COUPON_TYPE_NAME"] == "Плавающий")

    if c["min_days_to_mat"] is not None:
        mask_l1 &= (df["DAYS_TO_MAT"] >= c["min_days_to_mat"])
    if c["max_days_to_mat"] is not None:
        mask_l1 &= (df["DAYS_TO_MAT"] <= c["max_days_to_mat"])

    ha = str(c["has_amortization"]).lower()
    ho = str(c["has_offer"]).lower()
    if ha in ["no", "false", "нет", "без"]:
        mask_l1 &= (~df["HAS_AMORT"])
    elif ha in ["yes", "true", "да", "с"]:
        mask_l1 &= df["HAS_AMORT"]

    if ho in ["no", "false", "нет", "без"]:
        mask_l1 &= (~df["HAS_OFFER"])
    elif ho in ["yes", "true", "да", "с"]:
        mask_l1 &= df["HAS_OFFER"]

    df_l1 = df[mask_l1].copy()
    funnel.append(f"Уровень 1 (База): {len(df_l1)}")

    # ==========================================================================
    # УРОВЕНЬ 2: КАЧЕСТВО (РЕЙТИНГ) И ЛИКВИДНОСТЬ
    # ==========================================================================
    mask_l2 = pd.Series(True, index=df_l1.index)

    if c["min_volume_rub"] is not None and c["min_volume_rub"] > 0:
        mask_l2 &= (df_l1["VALTODAY"] >= c["min_volume_rub"])

    min_rat_norm = None if (not c["min_rating"] or str(c["min_rating"]).lower() == "all") else normalize_rating_code(c["min_rating"])
    max_rat_norm = None if (not c["max_rating"] or str(c["max_rating"]).lower() == "all") else normalize_rating_code(c["max_rating"])
    min_rat_score = RATING_SCORE_MAP[min_rat_norm] if min_rat_norm else None
    max_rat_score = RATING_SCORE_MAP[max_rat_norm] if max_rat_norm else None
    rating_filter_active = (min_rat_score is not None) or (max_rat_score is not None) or (not c["allow_unrated"])

    if rating_filter_active and not df_l1.empty:
        if len(public_ratings) == 0 and it != "ofz":
            if show_terminal:
                print("⚠️ Внешний источник рейтингов недоступен — фильтр по рейтингу пропущен.")
        else:
            has_rat = df_l1["RATING_SCORE"] > 0
            rat_cond = pd.Series(True, index=df_l1.index)
            if min_rat_score is not None:
                rat_cond &= (df_l1["RATING_SCORE"] >= min_rat_score)
            if max_rat_score is not None:
                rat_cond &= (df_l1["RATING_SCORE"] <= max_rat_score)
            mask_l2 &= (~has_rat | rat_cond) if c["allow_unrated"] else (has_rat & rat_cond)

    df_l2 = df_l1[mask_l2].copy()
    funnel.append(f"Уровень 2 (Рейтинг/Объём): {len(df_l2)}")

    # ==========================================================================
    # УРОВЕНЬ 3: МОДУЛЬ ТОНКОЙ НАСТРОЙКИ (Если use_advanced_filters == True)
    # ==========================================================================
    if use_adv and not df_l2.empty:
        mask_l3 = pd.Series(True, index=df_l2.index)

        freq_counts = normalize_freq_list(adv.get("coupon_freq", "all"))
        if freq_counts is not None:
            mask_l3 &= df_l2["PAYMENTS_PER_YEAR"].isin(freq_counts)

        if adv.get("min_price_pct") is not None:
            mask_l3 &= (df_l2["CLEAN_PRICE_PCT"] >= adv["min_price_pct"])
        if adv.get("max_price_pct") is not None:
            mask_l3 &= (df_l2["CLEAN_PRICE_PCT"] <= adv["max_price_pct"])

        is_floater_row = df_l2["COUPON_TYPE_NAME"] == "Плавающий"
        if not is_floater_search:
            if adv.get("min_ytm") is not None:
                cond_min = (df_l2["YIELD"] >= adv["min_ytm"])
                mask_l3 &= (cond_min | is_floater_row) if ct == "all" else cond_min
            if adv.get("max_ytm") is not None:
                cond_max = (df_l2["YIELD"] <= adv["max_ytm"])
                mask_l3 &= (cond_max | is_floater_row) if ct == "all" else cond_max

        has_known_coupon = df_l2["COUPONPERCENT"].notna() & (df_l2["COUPONPERCENT"] > 0)
        if adv.get("min_coupon_rate") is not None:
            c_min = (df_l2["COUPONPERCENT"] >= adv["min_coupon_rate"])
            mask_l3 &= (~has_known_coupon | c_min) if (is_floater_search or ct == "all") else c_min
        if adv.get("max_coupon_rate") is not None:
            c_max = (df_l2["COUPONPERCENT"] <= adv["max_coupon_rate"])
            mask_l3 &= (~has_known_coupon | c_max) if (is_floater_search or ct == "all") else c_max

        if adv.get("min_current_coupon_yield") is not None:
            tkd_min = (df_l2["CURRENT_COUPON_YIELD"] >= adv["min_current_coupon_yield"])
            mask_l3 &= (~has_known_coupon | tkd_min) if (is_floater_search or ct == "all") else tkd_min
        if adv.get("max_current_coupon_yield") is not None:
            tkd_max = (df_l2["CURRENT_COUPON_YIELD"] <= adv["max_current_coupon_yield"])
            mask_l3 &= (~has_known_coupon | tkd_max) if (is_floater_search or ct == "all") else tkd_max

        candidates = df_l2[mask_l3].copy()
        funnel.append(f"Уровень 3 (Доходность/Цена): {len(candidates)}")
    else:
        candidates = df_l2.copy()

    # ==========================================================================
    # ГЛУБОКАЯ ПРОВЕРКА ГРАФИКА (bondization): ОФЕРТА, АМОРТИЗАЦИЯ И СКРЫТЫЕ ФЛОАТЕРЫ
    # ==========================================================================
    need_schedule_check = (ha != "any") or (ho != "any") or (ct != "all")
    if not candidates.empty and need_schedule_check:
        secids = candidates["SECID"].unique().tolist()
        total_cands = len(secids)
        print(f"Сверяем официальный график купонов, амортизации и оферт по {total_cands} кандидатам...")
        schedule_map = {}
        shared_session = build_session(proxy=proxy, max_retries=1, pool_maxsize=24)
        done_cnt = 0
        with ThreadPoolExecutor(max_workers=20) as executor:
            futures = {executor.submit(check_bond_schedule_details, s, shared_session): s for s in secids}
            for future in as_completed(futures):
                s_id, fut_amort, fut_offer, fut_floater = future.result()
                schedule_map[s_id] = (fut_amort, fut_offer, fut_floater)
                done_cnt += 1
                if done_cnt % 50 == 0 or done_cnt == total_cands:
                    print(f"   Проверено графиков: {done_cnt} / {total_cands}")

        for idx, row in candidates.iterrows():
            s_id = row["SECID"]
            if s_id in schedule_map:
                fut_amort, fut_offer, fut_floater = schedule_map[s_id]
                if fut_amort:
                    candidates.at[idx, "HAS_AMORT"] = True
                if fut_offer:
                    candidates.at[idx, "HAS_OFFER"] = True
                if fut_floater:
                    candidates.at[idx, "COUPON_TYPE_NAME"] = "Плавающий"

        sched_mask = pd.Series(True, index=candidates.index)
        if ha in ["no", "false", "нет", "без"]:
            sched_mask &= (~candidates["HAS_AMORT"])
        elif ha in ["yes", "true", "да", "с"]:
            sched_mask &= candidates["HAS_AMORT"]

        if ho in ["no", "false", "нет", "без"]:
            sched_mask &= (~candidates["HAS_OFFER"])
        elif ho in ["yes", "true", "да", "с"]:
            sched_mask &= candidates["HAS_OFFER"]

        if ct in ["fixed", "постоянный", "фиксированный"]:
            sched_mask &= (candidates["COUPON_TYPE_NAME"] == "Постоянный / Фиксированный")
        elif is_floater_search:
            sched_mask &= (candidates["COUPON_TYPE_NAME"] == "Плавающий")

        filtered = candidates[sched_mask].copy()
        funnel.append(f"Сверка графика (Итог): {len(filtered)}")
    else:
        filtered = candidates.copy()

    filtered = apply_sorting(filtered, effective_sort_by, c["sort_order"])

    if show_terminal:
        if show_funnel:
            print("📊 Воронка отбора: " + "  →  ".join(funnel))
        print(f"\nНайдено подходящих облигаций: {len(filtered)}\n" + "-" * 88)
        if filtered.empty:
            print("По заданным критериям ничего не найдено. Ослабьте шаг воронки, на котором список обнулился.")
        else:
            for _, row in filtered.iterrows():
                icon = "🏛️" if row["ISSUER_TYPE"] == "ОФЗ" else ("🏙️" if row["ISSUER_TYPE"] == "Муниципальная" else "🏢")
                amort_tag = " [Аморт: ДА]" if row["HAS_AMORT"] else ""
                offer_tag = " [Оферта: ДА]" if row["HAS_OFFER"] else ""

                ytm_str = f"{row['YIELD']:>5.2f} %" if pd.notnull(row['YIELD']) and row['YIELD'] > 0 else "—"
                cp_str = f"{row['COUPONPERCENT']:>5.2f}%" if pd.notnull(row['COUPONPERCENT']) and row['COUPONPERCENT'] > 0 else "—"
                tkd_str = f"{row['CURRENT_COUPON_YIELD']:>5.2f}%" if pd.notnull(row['CURRENT_COUPON_YIELD']) and row['CURRENT_COUPON_YIELD'] > 0 else "—"
                val_str = f"{row['COUPONVALUE']:>6.2f} ₽" if pd.notnull(row['COUPONVALUE']) and row['COUPONVALUE'] > 0 else "—"
                price_str = f"{row['CLEAN_PRICE_PCT']:>6.2f} %" if pd.notnull(row['CLEAN_PRICE_PCT']) else "   —  "
                rat_str = row.get("RATING_LABEL", "Нет рейтинга")

                print(f"{icon} {str(row['SHORTNAME']):<24} Рейтинг: {rat_str:<14} Цена: {price_str}   YTM: {ytm_str}")
                mat_d = row['MATDATE'].strftime('%d.%m.%Y') if pd.notnull(row['MATDATE']) else '—'
                print(f"   {row['SECID']:<24} Срок: {row['TERM_STR']:<12} Погашение: {mat_d:<10} Объем: {row['VALTODAY']:>10,.0f} ₽")
                print(f"   Ставка купона: {cp_str} | ТКД: {tkd_str} | Выплата: {val_str} | Выплат: {row['FREQ_STR']} | НКД: {row['ACCRUEDINT'] if pd.notnull(row['ACCRUEDINT']) else 0:.2f} ₽{amort_tag}{offer_tag}")
                print("-" * 88)

    if save_file and not HAS_OPENPYXL:
        print("⚠️ Библиотека openpyxl не установлена (pip3 install openpyxl). Сохранение в Excel пропущено.")
        save_file = False

    if save_file:
        export_cols = {
            "ISSUER_TYPE": "Тип эмитента",
            "RATING_LABEL": "Кредитный рейтинг",
            "SECID": "ISIN / Код",
            "SHORTNAME": "Наименование",
            "CLEAN_PRICE_PCT": "Цена, % от ном.",
            "ACCRUEDINT": "НКД, ₽",
            "COUPONPERCENT": "Ставка купона (ном.), %",
            "CURRENT_COUPON_YIELD": "Текущая купон. дох-ть (ТКД), %",
            "COUPONVALUE": "Сумма купона, ₽",
            "FREQ_STR": "Периодичность",
            "COUPON_TYPE_NAME": "Тип купона",
            "HAS_AMORT": "Амортизация",
            "HAS_OFFER": "Оферта",
            "YIELD": "YTM (к пог.), %",
            "DAYS_TO_MAT": "Дней до пог.",
            "TERM_STR": "Срок",
            "MATDATE": "Дата погашения",
            "VALTODAY": "Объем торгов, ₽"
        }

        final_df = filtered[list(export_cols.keys())].rename(columns=export_cols)
        final_df["Амортизация"] = final_df["Амортизация"].apply(lambda x: "Да" if x else "Нет")
        final_df["Оферта"] = final_df["Оферта"].apply(lambda x: "Да" if x else "Нет")

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Отобранные облигации"
        ws.views.sheetView[0].showGridLines = True

        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        reg_font = Font(name="Calibri", size=10)
        thin_border = Border(
            left=Side(style='thin', color="D9D9D9"), right=Side(style='thin', color="D9D9D9"),
            top=Side(style='thin', color="D9D9D9"), bottom=Side(style='thin', color="D9D9D9")
        )
        zebra_fill = PatternFill(start_color="F2F5F8", end_color="F2F5F8", fill_type="solid")

        headers = list(final_df.columns)
        ws.append(headers)
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
        ws.row_dimensions[1].height = 28

        for r_idx, row in enumerate(final_df.itertuples(index=False), start=2):
            row_vals = list(row)
            if pd.notnull(row_vals[16]) and hasattr(row_vals[16], 'strftime'):
                row_vals[16] = row_vals[16].strftime("%d.%m.%Y")
            else:
                row_vals[16] = str(row_vals[16]) if row_vals[16] else "—"
            ws.append(row_vals)
            is_even = (r_idx % 2 == 0)

            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.font = reg_font
                cell.border = thin_border
                if is_even:
                    cell.fill = zebra_fill
                val = cell.value

                if c_idx in [5, 7, 8, 14]:
                    if isinstance(val, (int, float)):
                        cell.number_format = '0.00'
                        cell.alignment = Alignment(horizontal="right")
                elif c_idx in [6, 9, 18]:
                    if isinstance(val, (int, float)):
                        cell.number_format = '#,##0.00' if c_idx != 18 else '#,##0'
                        cell.alignment = Alignment(horizontal="right")
                elif c_idx == 15:
                    if isinstance(val, (int, float)):
                        cell.number_format = '#,##0'
                        cell.alignment = Alignment(horizontal="right")
                elif c_idx in [1, 2, 3, 10, 11, 12, 13, 16, 17]:
                    cell.alignment = Alignment(horizontal="center")
                else:
                    cell.alignment = Alignment(horizontal="left")

        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = max(len(str(cell.value or '')) for cell in col[:150])
            ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

        wb.save(c["output_filename"])
        print(f"Таблица сохранена в файл: {c['output_filename']}")

    return filtered


def parse_cli_args():
    parser = argparse.ArgumentParser(description="Скринер облигаций Мосбиржи v16")
    parser.add_argument("-o", "--output", choices=["terminal", "file", "both"], default=CONFIG["output_mode"], help="Режим вывода")
    parser.add_argument("-s", "--sort", choices=list(SORT_OPTIONS_MAP.keys()), default=CONFIG["sort_by"], help="Поле сортировки")
    parser.add_argument("--order", choices=["desc", "asc"], default=CONFIG["sort_order"], help="Направление сортировки")
    parser.add_argument("--adv", action="store_true", default=CONFIG["use_advanced_filters"], help="Активировать блок тонких фильтров (Уровень 3)")
    parser.add_argument("--filename", type=str, default=CONFIG["output_filename"], help="Имя выходного Excel файла")
    args = parser.parse_args()

    screen_moex_bonds({
        "output_mode": args.output,
        "sort_by": args.sort,
        "sort_order": args.order,
        "use_advanced_filters": args.adv,
        "output_filename": args.filename
    })


if __name__ == "__main__":
    if len(sys.argv) > 1:
        parse_cli_args()
    else:
        screen_moex_bonds()
