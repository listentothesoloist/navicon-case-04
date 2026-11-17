#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Ядро ИИ-ассистента сверки счетов «Северная ягода: Smart 3-Way Match» (Кейс 04 Navicon AI Fest 2026).

Сочетает:
1. NLP-парсер входящих писем и счетов (извлечение сущностей, нормализация синонимов номенклатуры,
   распознавание фасовки и пересчёт единиц измерения по П-7).
2. Детерминированный движок проверки всех 9 регламентных правил бухгалтерии (П-1 … П-9)
   на основе выгрузок 1С:ERP («Заказы и приёмка») и Directum RX («Согласования»).
3. Автоматическую маршрутизацию вопросов и генерацию черновиков писем по П-9.
"""

from __future__ import annotations

import json
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from datetime import date, datetime
from decimal import Decimal
from difflib import SequenceMatcher
from typing import Any, Callable, Dict, List, NamedTuple, Optional, Tuple


# ---------------------------------------------------------------------------
# 1. Чтение .xlsx без внешних зависимостей (стандартная библиотека Python)
# ---------------------------------------------------------------------------

NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _col_ref_to_idx(ref: str) -> Optional[int]:
    """Преобразует координату ячейки Excel (напр. 'C12') в 0-based индекс столбца."""
    m = re.match(r"^([A-Za-z]+)\d+$", (ref or "").strip())
    if not m:
        return None
    idx = 0
    for ch in m.group(1).upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def read_xlsx_sheets(xlsx_path: Any) -> Dict[str, List[List[str]]]:
    """Читает все листы Excel-файла (.xlsx) и возвращает словарь {имя_листа: строки}."""
    sheets_data: Dict[str, List[List[str]]] = {}
    with zipfile.ZipFile(xlsx_path, "r") as z:
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_root.findall(f"{NS_MAIN}si"):
                texts = [t.text or "" for t in si.iter(f"{NS_MAIN}t")]
                shared_strings.append("".join(texts))

        wb_root = ET.fromstring(z.read("xl/workbook.xml"))
        rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rel_map = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root}

        for sh in wb_root.iter(f"{NS_MAIN}sheet"):
            name = sh.attrib.get("name", "")
            rid = sh.attrib.get(f"{NS_REL}id", "")
            target = rel_map.get(rid, "").lstrip("/")
            if not target:
                continue
            if not target.startswith("xl/"):
                target = "xl/" + target
            if target not in z.namelist():
                continue
            sroot = ET.fromstring(z.read(target))
            rows: List[List[str]] = []
            for row in sroot.iter(f"{NS_MAIN}row"):
                vals: List[str] = []
                for c in row:
                    col_idx = _col_ref_to_idx(c.attrib.get("r", ""))
                    t = c.attrib.get("t")
                    v = c.find(f"{NS_MAIN}v")
                    is_el = c.find(f"{NS_MAIN}is")
                    if t == "s" and v is not None and v.text is not None:
                        cell_val = shared_strings[int(v.text)].strip()
                    elif t == "inlineStr" and is_el is not None:
                        texts = [x.text or "" for x in is_el.iter(f"{NS_MAIN}t")]
                        cell_val = "".join(texts).strip()
                    elif v is not None and v.text is not None:
                        cell_val = v.text.strip()
                    else:
                        cell_val = ""
                    if col_idx is not None:
                        while len(vals) < col_idx:
                            vals.append("")
                        if col_idx < len(vals):
                            vals[col_idx] = cell_val
                        else:
                            vals.append(cell_val)
                    else:
                        vals.append(cell_val)
                if any(vals):
                    rows.append(vals)
            sheets_data[name] = rows
    return sheets_data


# ---------------------------------------------------------------------------
# 2. Структуры данных предметной области «Северная ягода»
# ---------------------------------------------------------------------------

def parse_float(val: str) -> float:
    if not val:
        return 0.0
    cleaned = val.replace("\xa0", "").replace(" ", "").replace(",", ".")
    cleaned = re.sub(r"[^\d.\-]", "", cleaned)
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def format_amount(value: float) -> str:
    return f"{value:,.2f}".replace(",", " ").replace(".", ",")


def parse_date_ddmm(date_str: str) -> Optional[Tuple[int, int]]:
    """Извлекает (день, месяц) из строки вида '13.11.2026' или '09.11 15:40'."""
    m = re.search(r"\b(\d{2})\.(\d{2})(?:\.2026)?\b", date_str or "")
    if m:
        return int(m.group(1)), int(m.group(2))
    return None


def parse_case_date(value: str) -> Optional[date]:
    """Use the year of the case only for dates supplied without a year."""
    match = re.fullmatch(r"(\d{2})\.(\d{2})(?:\.(\d{4}))?", value.strip())
    if not match:
        return None
    day, month, year = match.groups()
    try:
        return date(int(year or "2026"), int(month), int(day))
    except ValueError:
        return None


def clean_company_name(raw: str) -> str:
    """Нормализует название компании для сравнения (убирает кавычки и лишние пробелы)."""
    s = raw.strip()
    m = re.search(r"«([^»]+)»", s)
    if m:
        return m.group(1).strip().lower()
    s = re.sub(r'["«»]', "", s).split(",")[0].strip().lower()
    s = re.sub(r"^(ооо|ао|зао|ип)\s+", "", s)
    return s


MATERIAL_SYNONYMS = [
    ("короб", ["короб", "гофрокороб", "ящик"]),
    ("пакет 1 кг", ["пакет для ягод 1 кг", "пакет 1 кг"]),
    ("пакет 300 г", ["пакет для ягод 300 г", "пакет 300 г"]),
    ("пакет 500 г", ["пакет для ягод 500 г", "пакет 500 г"]),
    ("пакет-вкладыш", ["пакет-вкладыш", "вкладыш"]),
    ("плёнка пэ", ["плёнка пэ", "пленка пэ", "полиэтиленовая пленка", "полиэтиленовая плёнка"]),
    ("плёнка стрейч", ["стрейч", "стретч", "stretch"]),
    ("этикетка морозостойкая", ["этикетка морозостойкая"]),
    ("этикетка термо", ["термоэтикетка", "этикетка термо"]),
    ("лента клейкая", ["лента клейкая", "клейкая лента", "скотч"]),
    ("лента термотрансферная", ["риббон", "лента термотрансферная"]),
    ("поддон", ["поддон", "паллет", "палета", "паллета"]),
    ("прокладка картонная", ["прокладка картонная", "картонная прокладка", "прокладка"]),
]


_LENGTH_IN_MM = {"мм": 1, "см": 10, "м": 1000}
_DIMENSION_AXIS = r"(\d+(?:[.,]\d+)?)(?:\s*(мм|см|м)\b)?"
_DIMENSION_GROUP = re.compile(rf"(?<![\d.,]){_DIMENSION_AXIS}(?:\s*[xх×]\s*{_DIMENSION_AXIS}){{1,2}}", re.I)


def extract_dimensions(text: str) -> set:
    dimensions = set()
    for group in _DIMENSION_GROUP.finditer(text.lower()):
        axes = re.findall(_DIMENSION_AXIS, group.group())
        common_unit = axes[-1][1] if all(not unit for _, unit in axes[:-1]) else ""
        dimensions.add(tuple((Decimal(value.replace(",", ".")), unit or common_unit) for value, unit in axes))
    return dimensions


def _dimensions_agree(first, second) -> bool:
    if len(first) != len(second):
        return False
    return all(
        value_a * _LENGTH_IN_MM[unit_a] == value_b * _LENGTH_IN_MM[unit_b] if unit_a and unit_b else value_a == value_b
        for (value_a, unit_a), (value_b, unit_b) in zip(first, second)
    )


_SPEC_UNITS = {
    "кг": ("масса", 1000), "г": ("масса", 1),
    "л": ("объём", 1_000_000), "мл": ("объём", 1000), "мкл": ("объём", 1),
    "мкм": ("толщина", 1),
}


def _extract_unit_specs(text: str) -> Dict[str, set]:
    """Сравнивает явно указанные вес, объём и толщину в общих единицах."""
    specs: Dict[str, set] = {}
    for value, unit in re.findall(r"(\d+(?:[.,]\d+)?)\s*(кг|г|мкм|мкл|мл|л|литр\w*)\b", text.lower()):
        kind, scale = _SPEC_UNITS["л" if unit.startswith("литр") else unit]
        specs.setdefault(kind, set()).add(Decimal(value.replace(",", ".")) * scale)
    return specs


def _ru_stem(word: str) -> str:
    """Лёгкая нормализация русских окончаний для сопоставления произвольных материалов."""
    w = word.lower().replace("ё", "е")
    if len(w) <= 4:
        return w
    stripped = re.sub(
        r"(?:ами|ями|ого|его|ому|ему|ыми|ими|ою|ею|ов|ев|ей|ий|ый|ая|яя|ое|ее|ые|ие|ам|ям|ах|ях|ом|ем|ок|ек|[аяоеиыуюь])$",
        "",
        w,
    )
    if stripped.endswith("к") and len(stripped) >= 4 and w.endswith(("ка", "ки", "ку", "ке", "ко", "кой")):
        stripped = stripped[:-1]
    return stripped if len(stripped) >= 3 else w


_MATERIAL_STOPWORDS = {
    "счет", "счёт", "заказ", "заказа", "заказу", "партия", "первая", "вторая",
    "итого", "всего", "цена", "руб", "рублей", "основание", "поставка", "товар",
    "материал", "исправленный", "новый", "новая", "новые", "остаток", "шт",
}


def is_one_letter_typo(actual: str, expected: str, min_length: int = 5) -> bool:
    if min(len(actual), len(expected)) < min_length or abs(len(actual) - len(expected)) > 1:
        return False
    if len(actual) == len(expected):
        different = [i for i, (a, b) in enumerate(zip(actual, expected)) if a != b]
        if len(different) == 1:
            return True
        if len(different) == 2:
            left, right = different
            return right == left + 1 and actual[left] == expected[right] and actual[right] == expected[left]
        return False
    shorter, longer = sorted((actual, expected), key=len)
    first_difference = next((i for i, (a, b) in enumerate(zip(shorter, longer)) if a != b), len(shorter))
    return shorter[first_difference:] == longer[first_difference + 1:]


def _material_words(text: str) -> List[str]:
    return [w for w in re.findall(r"[а-яa-z]{4,}", text) if w not in _MATERIAL_STOPWORDS]


def _material_typo(actual_words: List[str], order_words: List[str], specs_match: bool) -> Optional[Tuple[str, str]]:
    actual_stems = [_ru_stem(word) for word in actual_words]
    missing = []
    for word in order_words:
        stem = _ru_stem(word)
        if stem in actual_stems:
            i = actual_stems.index(stem)
            actual_stems.pop(i)
            actual_words.pop(i)
        else:
            missing.append(word)
    exact = len(order_words) - len(missing)
    if (not exact and not specs_match) or (exact + 1) * 3 < len(order_words) * 2:
        return None
    candidates = {(actual, expected) for expected in missing for actual in actual_words if is_one_letter_typo(actual, expected)}
    return next(iter(candidates)) if len(candidates) == 1 else None


class MaterialMatch(NamedTuple):
    score: float
    note: str
    words: Optional[Tuple[str, str]] = None
    conflict: bool = False


def match_material_similarity(text_a: str, text_b: str) -> MaterialMatch:
    """Оценивает семантическую близость названия материала в счёте и в ERP (П-7)."""
    a, b = text_a.lower().replace("ё", "е"), text_b.lower().replace("ё", "е")
    dims_a = set(extract_dimensions(a))
    dims_b = set(extract_dimensions(b))
    dim_match = bool(dims_a and dims_b and all(
        any(_dimensions_agree(a_dim, b_dim) for b_dim in dims_b) for a_dim in dims_a
    ) and all(
        any(_dimensions_agree(a_dim, b_dim) for a_dim in dims_a) for b_dim in dims_b
    ))
    if dims_a and dims_b and not dim_match:
        return MaterialMatch(0.0, "Несовпадение габаритов/размеров", conflict=True)

    specs_a, specs_b = _extract_unit_specs(a), _extract_unit_specs(b)
    if any(specs_a[kind].isdisjoint(specs_b[kind]) for kind in specs_a.keys() & specs_b.keys()):
        return MaterialMatch(0.0, "Несовпадение характеристик материала (вес/объём/толщина)", conflict=True)

    tokens_a = re.findall(r"[а-яa-z0-9]{5,}", a)
    erp_matched_known_group = False
    for canonical, variants in MATERIAL_SYNONYMS:
        variants_norm = [v.replace("ё", "е") for v in variants]
        phrase_a = next((v for v in variants_norm if re.search(rf"(?<!\w){re.escape(v)}(?!\w)", a)), None)
        phrase_b = next((v for v in variants_norm if re.search(rf"(?<!\w){re.escape(v)}(?!\w)", b)), None)
        # Keep established morphology for aliases such as «поддоны».
        in_a = any(v in a for v in variants_norm)
        in_b = any(v in b for v in variants_norm)
        if in_b:
            erp_matched_known_group = True
        if in_a and in_b:
            note = f"Синоним распознан («{canonical}»)" if a != b else "Точное совпадение"
            words = (phrase_a, phrase_b) if phrase_a and phrase_b and phrase_a != phrase_b else None
            return MaterialMatch(1.0 if dim_match or not dims_b else 0.9, note, words)
        if in_b:
            for v in variants_norm:
                if " " in v or len(v) < 5:
                    continue
                for tok in tokens_a:
                    if tok[0] == v[0] and abs(len(tok) - len(v)) <= 1:
                        if SequenceMatcher(None, tok, v).ratio() >= 0.82:
                            note = f"Распознан вариант написания («{tok}» ≈ «{canonical}»)"
                            return MaterialMatch(0.95 if dim_match or not dims_b else 0.88, note, (tok, phrase_b) if phrase_b else None)

    # Используем наименование из загруженного заказа, включая новые позиции.
    words_a, words_b = _material_words(a), _material_words(b)
    scalar_specs_match = bool(specs_b) and all(values <= specs_a.get(kind, set()) for kind, values in specs_b.items())
    if (not dims_b or dim_match) and (not specs_b or scalar_specs_match):
        typo = _material_typo(words_a.copy(), words_b, dim_match or scalar_specs_match)
        if typo:
            actual, expected = typo
            return MaterialMatch(0.9, f"Распознана опечатка «{actual}» → «{expected}» по наименованию в заказе", typo)

    if not erp_matched_known_group:
        if words_a and words_b:
            stems_a = [_ru_stem(w) for w in words_a]
            matched_b = 0
            approximations = []
            for word in words_b:
                stem = _ru_stem(word)
                if stem in stems_a:
                    matched_b += 1
                    continue
                candidates = {
                    actual for actual, actual_stem in zip(words_a, stems_a)
                    if actual_stem[0] == stem[0] and SequenceMatcher(None, actual_stem, stem).ratio() >= 0.80
                }
                if candidates:
                    matched_b += 1
                    approximations.append((next(iter(candidates)), word) if len(candidates) == 1 else None)
            coverage = matched_b / len(words_b)
            if coverage >= 2 / 3:
                score = 0.95 if (coverage >= 0.99 or dim_match) else 0.88
                words = approximations[0] if len(approximations) == 1 else None
                return MaterialMatch(score, f"Совпадение по наименованию материала ({matched_b}/{len(words_b)} ключевых слов)", words)

    return MaterialMatch(0.0, "Материал не распознан")


# ---------------------------------------------------------------------------
# 3. Загрузка справочников из 4 листов Excel
# ---------------------------------------------------------------------------

def load_case_database(xlsx_path: Any, fallback_xlsx_path: Optional[str] = None) -> Dict[str, Any]:
    try:
        sheets = read_xlsx_sheets(xlsx_path)
    except (zipfile.BadZipFile, ET.ParseError, KeyError) as exc:
        raise ValueError("Файл не является корректной книгой Excel (.xlsx)") from exc

    # 1. Счета и письма (поддержка как штатного листа «Счета и письма», так и произвольного первого листа)
    raw_emails = sheets.get("Счета и письма")
    if raw_emails is None:
        ref_names = {"Заказы и приёмка", "Согласования", "Правила"}
        for sname, srows in sheets.items():
            if sname not in ref_names:
                raw_emails = srows
                break
    raw_emails = raw_emails or []

    emails: List[Dict[str, str]] = []
    for row in raw_emails:
        if len(row) >= 4 and row[0].startswith("В-"):
            emails.append({
                "id": row[0],
                "received_at": row[1],
                "sender": row[2],
                "text": row[3],
            })

    # Если пользователь загрузил свой Excel с произвольной нумерацией строк (не только «В-01»)
    if not emails and raw_emails:
        header_tokens = {"№", "id", "номер", "код", "письмо", "счет", "счёт", "получено", "дата"}
        for idx, row in enumerate(raw_emails, 1):
            non_empty = [c for c in row if c.strip()]
            if len(non_empty) < 3:
                continue
            first_low = row[0].strip().lower()
            second_low = (row[1] if len(row) > 1 else "").strip().lower()
            if first_low in header_tokens or second_low in {"получено", "дата", "отправитель"}:
                continue
            if len(row) >= 4 and row[3].strip():
                row_id = row[0].strip() or f"В-{len(emails) + 1:02d}"
                emails.append({
                    "id": row_id,
                    "received_at": row[1].strip() or "16.11 12:00",
                    "sender": row[2].strip() or "Поставщик",
                    "text": row[3].strip(),
                })
            elif len(row) >= 3 and row[2].strip():
                emails.append({
                    "id": f"В-{len(emails) + 1:02d}",
                    "received_at": row[0].strip() or "16.11 12:00",
                    "sender": row[1].strip() or "Поставщик",
                    "text": row[2].strip(),
                })

    # 2. Заказы и приёмка
    raw_orders = sheets.get("Заказы и приёмка", [])
    orders: Dict[str, Dict[str, Any]] = {}
    for row in raw_orders:
        if len(row) >= 10 and row[0].startswith("ЗП-"):
            orders[row[0]] = {
                "order_id": row[0],
                "order_date": row[1],
                "supplier": row[2],
                "supplier_clean": clean_company_name(row[2]),
                "buyer": row[3],
                "material": row[4],
                "unit": row[5],
                "ordered_qty": parse_float(row[6]),
                "accepted_qty": parse_float(row[7]),
                "last_acceptance_date": row[8] if len(row) > 8 else "",
                "order_price": parse_float(row[9]),
                "approval_id": row[10] if len(row) > 10 else "",
            }

    # 3. Согласования (Directum RX)
    raw_approvals = sheets.get("Согласования", [])
    approvals: Dict[str, Dict[str, Any]] = {}
    for row in raw_approvals:
        if len(row) >= 5 and row[0].startswith("СГ-"):
            approvals[row[0]] = {
                "approval_id": row[0],
                "date": row[1],
                "order_id": row[2],
                "change_summary": row[3],
                "status": row[4],
                "signed_by": row[5] if len(row) > 5 else "",
            }

    # 4. Правила
    raw_rules = sheets.get("Правила", [])
    rules: Dict[str, Dict[str, str]] = {}
    for row in raw_rules:
        if len(row) >= 3 and row[0].startswith("П-"):
            rules[row[0]] = {
                "rule_id": row[0],
                "topic": row[1],
                "text": row[2],
            }

    # Книга только с письмами использует справочники кейса. Книга со своими
    # справочниками может содержать пустой лист, например при отсутствии заказов.
    case_references = not (sheets.keys() & {"Заказы и приёмка", "Согласования", "Правила"})
    if fallback_xlsx_path and (case_references or not rules):
        base_db = load_case_database(fallback_xlsx_path, fallback_xlsx_path=None)
        if case_references:
            orders = base_db["orders"]
            approvals = base_db["approvals"]
        if not rules:
            rules = base_db["rules"]

    return {
        "emails": emails,
        "orders": orders,
        "approvals": approvals,
        "rules": rules,
    }


# ---------------------------------------------------------------------------
# 4. NLP-парсер текста письма/счёта (Извлечение сущностей + фасовка П-7)
# ---------------------------------------------------------------------------

def normalize_invoice_number(raw_num: str) -> Tuple[str, List[str]]:
    """
    По правилу П-3:
    'Повторно присланный счёт — копия уже полученного документа, даже если номер записан иначе:
    с нулями впереди или с дробью.'
    Возвращает (канонический_номер, список_особенностей_номера).
    """
    notes: List[str] = []
    s = (raw_num or "").strip()
    if "/" in s:
        base = s.split("/")[0].strip()
        notes.append(f"дробный суффикс в номере «{s}» → базовый счёт № {base}")
        s = base
    if re.match(r"^0+\d+$", s):
        stripped = s.lstrip("0") or "0"
        notes.append(f"ведущие нули в номере «{raw_num}» → базовый счёт № {stripped}")
        s = stripped
    return s, notes


_ITEM_UNITS = r"штук(?:ами|ах|ам|ой|а|и|у|е)?|шт\.?"


def normalize_unit(unit: str) -> str:
    unit = unit.strip().lower().rstrip(".")
    if re.fullmatch(_ITEM_UNITS, unit):
        return "шт"
    if re.fullmatch(r"рул(?:он\w*)?", unit):
        return "рул"
    return unit


_QUOTE_HEADER = re.compile(
    r"^\s*(?:(?:цитата(?:\s+из[^:\n]*)?|старая версия из цитаты)\s*:|"
    r"-{2,}\s*(?:original message|forwarded message|исходное сообщение|пересылаемое сообщение))",
    re.I,
)
_ORDER_REFERENCE = re.compile(r"\bЗП[-–—‑](\d+)\b", re.I)


def active_invoice_text(text: str) -> str:
    """Отделяет тело письма от явно отмеченной истории переписки."""
    current = []
    for line in text.splitlines():
        if _QUOTE_HEADER.match(line):
            break
        if not line.lstrip().startswith(">"):
            current.append(line)
    return "\n".join(current).strip()


def parse_email_entities(email_item: Dict[str, str]) -> Dict[str, Any]:
    """
    Извлекает из неструктурированного текста письма все реквизиты счёта, заказа,
    фасовки, цен и особых маркеров.
    """
    sender = email_item.get("sender", "")
    text = active_invoice_text(email_item.get("text", ""))
    received_at = email_item.get("received_at", "")

    # Определяем отправителя (поставщик или внутренний сотрудник)
    is_internal_buyer = "закупщик" in sender.lower() or "sev-yagoda" in sender.lower()
    sender_company_Match = re.search(r"«([^»]+)»", sender)
    sender_company = f"«{sender_company_Match.group(1)}»" if sender_company_Match else sender.split(",")[0].strip()
    sender_company_clean = clean_company_name(sender_company)
    sender_email_m = re.search(r"[\w.\-]+@[\w.\-]+", sender)
    sender_email = sender_email_m.group(0) if sender_email_m else ""

    # Номер заказа (явный)
    order_ids = {f"ЗП-{number}" for number in _ORDER_REFERENCE.findall(text)}
    explicit_order_id = next(iter(order_ids)) if len(order_ids) == 1 else None

    # Дата заказа в тексте (например, "ваш заказ от 05.11")
    order_date_ref_m = re.search(r"заказ\w*\s+от\s+(\d{2}\.\d{2}(?:\.\d{4})?)", text, re.I)
    referenced_order_date = order_date_ref_m.group(1) if order_date_ref_m else None

    # Тип письма и номер счёта
    is_corrected = bool(re.search(r"исправленн\w+\s+сч[её]т", text, re.I))
    is_resend_mention = bool(re.search(r"пересылаем\s+повторно|повторно\s+сч[её]т", text, re.I))
    is_requisites_change = bool(re.search(
        r"смен\w*\s+банк|нов\w+\s+расч[её]тн\w+\s+сч[её]т|нов\w+\s+реквизит|от\s+другой\s+фирмы|"
        r"получател\w*\s+(?:платежа|денег|средств)|финансов\w+\s+агент|факторинг|"
        r"реквизит\w*\s+нов\w*|(?:р\s*/\s*с|расч[её]тн\w+\s+сч[её]т)\s*[:№]?\s*\d|\b\d{20}\b",
        text,
        re.I,
    ))

    # Ищем номер счёта
    inv_m = re.search(r"сч[её]т[уа]?\s*(?:№\s*)?(\d+(?:/\d+)?)", text, re.I)
    raw_invoice_no = inv_m.group(1) if inv_m else None
    canonical_inv_no, inv_norm_notes = normalize_invoice_number(raw_invoice_no) if raw_invoice_no else (None, [])

    # Проверяем, является ли письмо чисто информационным (без выставления счёта в теле)
    has_total = bool(re.search(r"(?:итого|всего|на\s+сумму)\s+[\d\s]+(?:,\d+)?\s*(?:руб|₽)", text, re.I) or
                     re.search(r"сч[её]т\s+\d+.*на\s+[\d\s]+\s*руб", text, re.I))
    is_info_about_invoice = bool(re.search(r"^по\s+сч[её]ту\s+\d+|^по\s+ЗП-\d+", text.strip(), re.I)) and not has_total

    # Сумма счёта (Итого / Всего / на X руб.)
    totals = re.findall(r"(?:итого|всего)\s*:?\s*([\d\s]+(?:[.,]\d+)?)\s*(?:руб|₽)", text, re.I)
    if not totals:
        totals = re.findall(r"на\s+([\d\s]+(?:[.,]\d+)?)\s*(?:руб|₽)", text, re.I)
    unique_totals = {parse_float(total) for total in totals}
    total_amount = next(iter(unique_totals)) if len(unique_totals) == 1 else None
    ambiguous_data = len(unique_totals) > 1

    # Извлечение фасовки, количества и цены
    # Паттерн 1: Составная фасовка (П-7), напр.:
    # "10 мешков по 20 кг, цена мешка 3600 руб." или "10 рулонов по 1000 шт., цена рулона 1500 руб."
    pack_matches = list(re.finditer(
        rf"(-?\d+(?:[.,]\d+)?)\s*(мешк\w*|рулон\w*|пач\w*|короб\w*)\s+по\s+(-?\d+(?:[.,]\d+)?)\s*(кг|{_ITEM_UNITS}|рул\.?|м)(?!\w)"
        r".*?(?:цена\s+\S+\s+|по\s+)(\d[\d\s]*(?:[.,]\d+)?)\s*(?:руб|₽)",
        text,
        re.I,
    ))
    pack_m = pack_matches[0] if pack_matches else None

    raw_qty: Optional[float] = None
    raw_unit: str = ""
    raw_price: Optional[float] = None
    pack_multiplier: float = 1.0
    converted_qty: Optional[float] = None
    converted_unit: str = ""
    converted_unit_price: Optional[float] = None
    conversion_formula: Optional[str] = None
    line_start = len(text)

    # Товарные строки указывают количество, единицу и цену за единицу.
    std_matches = [
        match for match in re.finditer(
            rf"(-?\d[\d\s]*(?:[.,]\d+)?)\s*({_ITEM_UNITS}|кг|рул(?:он\w*)?\.?|мешк\w*)\s*(?:,\s*цена|по)\s*(-?\d[\d\s]*(?:[.,]\d+)?)\s*(?:руб|₽)",
            text, re.I,
        )
        if all(match.end() <= pack.start() or match.start() >= pack.end() for pack in pack_matches)
    ]
    ambiguous_data = ambiguous_data or len(std_matches) + len(pack_matches) > 1

    if pack_m:
        line_start = pack_m.start()
        raw_qty = parse_float(pack_m.group(1))
        raw_unit = pack_m.group(2)
        pack_multiplier = parse_float(pack_m.group(3))
        converted_unit = normalize_unit(pack_m.group(4))
        raw_price = parse_float(pack_m.group(5))
        converted_qty = raw_qty * pack_multiplier
        converted_unit_price = raw_price / pack_multiplier if pack_multiplier else raw_price
        conversion_formula = (
            f"{int(raw_qty)} {raw_unit} × {int(pack_multiplier)} {converted_unit} = "
            f"{int(converted_qty)} {converted_unit}; "
            f"{raw_price:,.0f} ₽ / {int(pack_multiplier)} = {converted_unit_price:,.2f} ₽/{converted_unit}".replace(",", " ")
        )
    elif std_matches:
        m = std_matches[0]
        line_start = m.start()
        raw_qty = parse_float(m.group(1))
        raw_unit = normalize_unit(m.group(2))
        raw_price = parse_float(m.group(3))
        converted_qty = raw_qty
        converted_unit = raw_unit
        converted_unit_price = raw_price

    # Извлекаем описание материала из текста
    material_snippet = re.split(r"итого|всего|основание\s*:|в прошлой версии", text[:line_start], maxsplit=1, flags=re.I)[0]
    colon_m = re.search(r":\s*(.+)", material_snippet, re.S)
    if colon_m:
        material_snippet = colon_m.group(1).strip()

    # Партия (первая / вторая / оставшиеся)
    batch_info = None
    if re.search(r"первая\s+партия", text, re.I):
        batch_info = "Первая партия"
    elif re.search(r"вторая\s+партия", text, re.I):
        batch_info = "Вторая партия"
    elif re.search(r"оставшиеся", text, re.I):
        batch_info = "Остаток по заказу"

    return {
        "is_internal_buyer": is_internal_buyer,
        "sender_company": sender_company,
        "sender_company_clean": sender_company_clean,
        "sender_email": sender_email,
        "explicit_order_id": explicit_order_id,
        "ambiguous_order": len(order_ids) > 1,
        "ambiguous_invoice_data": ambiguous_data,
        "active_text": text,
        "referenced_order_date": referenced_order_date,
        "raw_invoice_no": raw_invoice_no,
        "canonical_invoice_no": canonical_inv_no,
        "invoice_norm_notes": inv_norm_notes,
        "is_corrected": is_corrected,
        "is_resend_mention": is_resend_mention,
        "is_requisites_change": is_requisites_change,
        "is_info_only": is_info_about_invoice or is_internal_buyer,
        "raw_qty": raw_qty,
        "raw_unit": raw_unit,
        "raw_price": raw_price,
        "pack_multiplier": pack_multiplier,
        "converted_qty": converted_qty,
        "converted_unit": converted_unit,
        "converted_unit_price": converted_unit_price,
        "conversion_formula": conversion_formula,
        "total_amount": total_amount,
        "material_snippet": material_snippet,
        "batch_info": batch_info,
        "received_ddmm": parse_date_ddmm(received_at),
    }


# ---------------------------------------------------------------------------
# 5. Детерминированный движок правил П-1 … П-9
# ---------------------------------------------------------------------------

def resolve_order_p1(
    parsed: Dict[str, Any],
    email_text: str,
    orders: Dict[str, Dict[str, Any]],
    earlier_invoices_by_supplier_num: Dict[Tuple[str, str], str],
) -> Tuple[Optional[Dict[str, Any]], float, str]:
    """
    Правило П-1:
    'Номер счёта уникален только у одного поставщика. Счёт ищут по поставщику и номеру.
    К заказу его привязывают по номеру заказа, а если номера нет — по поставщику, материалу,
    количеству и дате заказа.'
    """
    # 1. Если номер заказа указан явно (например, ЗП-06)
    exp_id = parsed.get("explicit_order_id")
    if exp_id:
        if exp_id in orders:
            return orders[exp_id], 1.0, f"Прямая привязка по номеру заказа {exp_id} в тексте письма (П-1)"
        return None, 0.0, f"Заказ {exp_id} не найден в выгрузке 1С:ERP; автоматическая подмена другим заказом запрещена"

    # 2. Если это письмо по ранее полученному счёту того же поставщика (например, В-19 по счёту 88 или В-25 по счёту 205)
    sup_clean = parsed.get("sender_company_clean", "")
    inv_no = parsed.get("canonical_invoice_no")
    if sup_clean and inv_no and (sup_clean, inv_no) in earlier_invoices_by_supplier_num:
        linked_zp = earlier_invoices_by_supplier_num[(sup_clean, inv_no)]
        if linked_zp in orders:
            return (
                orders[linked_zp],
                0.98,
                f"Привязка к {linked_zp} через ранее зарегистрированный счёт № {inv_no} поставщика {parsed['sender_company']} (П-1)",
            )

    # 3. Если поставщик изменил название юрлица (например, «Гофроцентр Волхов Плюс», счёт 116)
    if inv_no:
        for (known_sup, known_inv), linked_zp in earlier_invoices_by_supplier_num.items():
            if known_inv == inv_no and (known_sup in sup_clean or sup_clean in known_sup):
                if linked_zp in orders:
                    return (
                        orders[linked_zp],
                        0.92,
                        f"Привязка к {linked_zp} по совпадению базового поставщика, номера счёта № {inv_no}, материала и объёма (П-1, П-2)",
                    )

    # 4. Многофакторный поиск по (Поставщик + Материал/габариты + Количество + Дата заказа) (П-1)
    best_order = None
    best_score = 0.0
    second_score = 0.0
    best_reasons: List[str] = []

    ref_ddmm = parse_date_ddmm(parsed.get("referenced_order_date") or "")
    conv_qty = parsed.get("converted_qty")

    for zp_id, ord_obj in orders.items():
        score = 0.0
        reasons: List[str] = []

        # Поставщик
        ord_sup = ord_obj["supplier_clean"]
        if sup_clean and (sup_clean == ord_sup or ord_sup in sup_clean or sup_clean in ord_sup):
            score += 0.35
            reasons.append(f"поставщик {ord_obj['supplier']}")

        # Материал и габариты
        match = match_material_similarity(email_text, ord_obj["material"])
        if match.score > 0:
            score += 0.35 * match.score
            reasons.append(f"материал «{ord_obj['material']}» ({match.note})")

        # Количество
        if conv_qty is not None and abs(conv_qty - ord_obj["ordered_qty"]) < 1e-6:
            score += 0.15
            reasons.append(f"количество {int(conv_qty)} {ord_obj['unit']}")

        # Дата заказа
        ord_ddmm = parse_date_ddmm(ord_obj["order_date"])
        if ref_ddmm and ord_ddmm and ref_ddmm == ord_ddmm:
            score += 0.15
            reasons.append(f"дата заказа {ord_obj['order_date']}")

        if score > best_score:
            second_score = best_score
            best_score = score
            best_order = ord_obj
            best_reasons = reasons
        elif score > second_score:
            second_score = score

    if best_order and best_score >= 0.55:
        if best_score - second_score < 0.05:
            return None, 0.0, "Найдено несколько похожих заказов; требуется явный номер заказа"
        explanation = f"Автопривязка без номера заказа к {best_order['order_id']} по атрибутам (П-1): " + ", ".join(best_reasons)
        return best_order, round(best_score, 2), explanation

    return None, 0.0, "Заказ не найден в выгрузке 1С:ERP"


def parse_approval_effects(approval: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    """Извлекает параметры согласования из Directum RX для проверки П-6."""
    if not approval:
        return {"exists": False}

    summary = approval.get("change_summary", "")
    status = approval.get("status", "")
    is_signed = status.strip().lower() == "подписано" and bool(approval.get("signed_by", "").strip())

    # Проверяем новую цену в согласовании (напр. "5,50 ₽ за штуку вместо 5,00 ₽" или "225 ₽ за кг вместо 210 ₽")
    price_m = re.search(r"(\d+(?:[.,]\d+)?)\s*₽.*вместо\s*(\d+(?:[.,]\d+)?)\s*₽", summary)
    new_price = parse_float(price_m.group(1)) if price_m else None

    # Проверяем новое количество (напр. "Количество увеличено с 40 до 50 рулонов")
    qty_m = re.search(r"увеличено\s+с\s+\d+\s+до\s+(\d+)", summary, re.I)
    new_qty = parse_float(qty_m.group(1)) if qty_m else None

    # Проверяем дату вступления в силу ("для поставок с 18.11.2026")
    eff_m = re.search(r"(?:для\s+поставок|действу[ею]т)\s+с\s+(\d{2}\.\d{2}\.\d{4})", summary, re.I)
    effective_from_str = eff_m.group(1) if eff_m else None
    effective_from_ddmm = parse_date_ddmm(effective_from_str) if effective_from_str else None

    # Проверяем партионность ("Поставка двумя партиями: 360 рулонов до 10.11, 240 рулонов до 15.11")
    is_split_batches = "партиями" in summary.lower()
    batches = [parse_float(x) for x in re.findall(r"(\d+)\s*(?:рулон\w*|шт|кг)", summary, re.I)] if is_split_batches else []

    # Проверяем перенос срока допоставки ("Оставшиеся 200 коробов поставщик привезёт до 20.11.2026")
    is_delayed_rest = "оставшиеся" in summary.lower() and "привезёт" in summary.lower()

    return {
        "exists": True,
        "approval_id": approval["approval_id"],
        "order_id": approval["order_id"],
        "date": approval["date"],
        "summary": summary,
        "status": status,
        "signed_by": approval.get("signed_by", ""),
        "is_signed": is_signed,
        "new_price": new_price,
        "new_qty": new_qty,
        "effective_from_str": effective_from_str,
        "effective_from_ddmm": effective_from_ddmm,
        "is_split_batches": is_split_batches,
        "batches": batches,
        "is_delayed_rest": is_delayed_rest,
    }


def _received_key(email: Dict[str, str]) -> datetime:
    """Порядок версий задаётся временем получения, а не порядком строк Excel."""
    value = email.get("received_at", "").strip()
    if re.fullmatch(r"\d{2}\.\d{2}\s+\d{2}:\d{2}", value):
        value = value[:5] + ".2026" + value[5:]
    for fmt in ("%d.%m.%Y %H:%M",):
        try:
            parsed = datetime.strptime(value, fmt)
            return parsed
        except ValueError:
            pass
    raise ValueError("Дата получения должна иметь вид ДД.ММ ЧЧ:ММ или ДД.ММ.ГГГГ ЧЧ:ММ")


def apply_confirmed_extraction(parsed: Dict[str, Any], fields: Dict[str, str]) -> None:
    """Fill only parser gaps with the operator-confirmed, source-checked fields."""
    if not parsed["raw_invoice_no"] and "invoice" in fields:
        parsed["raw_invoice_no"] = fields["invoice"]
        parsed["canonical_invoice_no"], parsed["invoice_norm_notes"] = normalize_invoice_number(fields["invoice"])
    if parsed["total_amount"] is None and "total" in fields:
        parsed["total_amount"] = float(fields["total"])
    if parsed["raw_qty"] is None and {"quantity", "unit", "price", "material"} <= fields.keys():
        quantity, price = float(fields["quantity"]), float(fields["price"])
        parsed.update(
            raw_qty=quantity, raw_unit=fields["unit"], raw_price=price,
            converted_qty=quantity, converted_unit=fields["unit"], converted_unit_price=price,
            material_snippet=fields["material"],
        )
        unit_source = fields.get("unit_source")
        if unit_source and normalize_unit(unit_source) != fields["unit"]:
            parsed["unit_mapping"] = {"source": unit_source, "target": fields["unit"], "method": "ai"}


MaterialAdvisor = Callable[[str, str], Optional[Tuple[str, str]]]
BatchMaterialAdvisor = Callable[[str, str, str], Optional[Tuple[str, str]]]


def analyze_all_emails(
    db: Dict[str, Any], confirmed_ai: Optional[Dict[str, Dict[str, str]]] = None,
    material_advice: Optional[BatchMaterialAdvisor] = None,
) -> Dict[str, Any]:
    """Сверка активных версий: непроверенные данные никогда не дают готовность."""
    emails = sorted(db["emails"], key=_received_key)
    orders, approvals, rules_ref = db["orders"], db["approvals"], db["rules"]
    earlier_inv_map = {}
    parsed_list = []
    corrections = {}
    for index, em in enumerate(emails):
        p = parse_email_entities(em)
        if confirmed_ai and em["id"] in confirmed_ai and not p["ambiguous_invoice_data"]:
            apply_confirmed_extraction(p, confirmed_ai[em["id"]])
        if p["ambiguous_order"]:
            order, confidence, reason = None, 0.0, "В письме указано несколько заказов. Уточните, к какому относится счёт."
        else:
            order, confidence, reason = resolve_order_p1(p, p["active_text"], orders, earlier_inv_map)
        p.update(matched_order=order, match_confidence=confidence, p1_reason=reason)
        key = (p["sender_company_clean"], p["canonical_invoice_no"])
        if order and all(key) and not p["is_info_only"] and not p["ambiguous_invoice_data"]:
            earlier_inv_map.setdefault(key, order["order_id"])
            # Письмо о другом получателе не может подменить действующий счёт.
            if p["is_corrected"] and not p["is_requisites_change"] and key[0] == order["supplier_clean"]:
                corrections[key] = (index, em["id"])
        parsed_list.append(p)

    seen = {}
    billed = {}  # Только активные счета с проверенными товарной строкой, суммой и условиями заказа.
    results = []
    for index, (em, p) in enumerate(zip(emails, parsed_list)):
        order = p["matched_order"]
        oid = order["order_id"] if order else "—"
        inv = p["raw_invoice_no"] or "не указан"
        supplier = p["sender_company"]
        key = (p["sender_company_clean"], p["canonical_invoice_no"])
        amount = p["total_amount"] or 0.0
        approval_raw = approvals.get(order.get("approval_id")) if order else None
        app_eff = parse_approval_effects(approval_raw)
        checks = [{"rule": "П-1 (Поиск и привязка)", "status": "ok" if order else "error", "detail": p["p1_reason"]}]
        triggered = ["П-1"]

        def check(rule, status, detail):
            triggered.extend(re.findall(r"П-\d", rule))
            checks.append({"rule": rule, "status": status, "detail": detail})

        def finish(code, label, color, reason, next_step, category="none", risk=0.0,
                   role=None, recipient=None, request=None):
            actions = []
            if role:
                triggered.append("П-9")
                actions.append({
                    "recipient_role": role,
                    "recipient_name": recipient or (order["buyer"] if order else "Ответственный за заказ"),
                    "rule_ref": ", ".join(dict.fromkeys(triggered)),
                    "subject": f"{label}: счёт № {inv}, заказ {oid}",
                    "body": f"Коллеги, добрый день!\n\nПисьмо {em['id']} от {supplier}, получено {em['received_at']}.\n"
                            f"Счёт № {inv}, заказ {oid}.\n{reason}\n\n{request or next_step}",
                })
            results.append(_build_item_result(
                em, p, order, app_eff, code, label, color, category, amount,
                amount if code == "READY_TO_PAY" else 0.0, max(0.0, round(risk, 2)),
                triggered, checks, reason, next_step, actions,
            ))

        def review(reason, rule="П-1 (Полнота данных)"):
            check(rule, "warn", reason)
            finish("NEEDS_REVIEW", "Нужна ручная проверка", "slate", reason,
                   "Уточнить недостающие данные и повторить сверку. До уточнения не включать в реестр.",
                   role="Закупщик / Поставщик", recipient=order["buyer"] if order else "Ответственный за заказ")

        if not order:
            review(p["p1_reason"])
            continue

        if p["is_info_only"] and not p["is_requisites_change"]:
            if app_eff.get("exists"):
                detail = f"Согласование {app_eff['approval_id']}: {app_eff['status']}. Переписка не меняет условия заказа."
            else:
                detail = "Подписанных изменений по заказу в выгрузке нет. Переписка не подтверждает приёмку."
            check("П-6 (Условия заказа)", "ok", detail)
            finish("INFO_LETTER", "Информация по заказу", "slate",
                   f"Информационное письмо по {oid}. Новый счёт к оплате не сформирован. {detail}",
                   f"Сохранить письмо в истории {oid}; уточнить сведения у закупщика {order['buyer']}.")
            continue

        if p["sender_company_clean"] != order["supplier_clean"] or p["is_requisites_change"]:
            if not amount:
                linked = next((r for r in reversed(results) if r["order_id"] == oid and r["canonical_invoice_no"] == key[1] and r["stated_amount"]), None)
                amount = linked["stated_amount"] if linked else 0.0
            reason = (f"В заказе {oid} поставщик {order['supplier']}; в письме отправитель {supplier}. "
                      "Получателя платежа и банковские реквизиты из письма нельзя подтвердить по предоставленным данным. "
                      "Подписанное согласование их изменения в выгрузке не найдено (П-2).")
            check("П-2 (Поставщик и реквизиты)", "error", reason)
            finish("CRITICAL_REQUISITES", "Проверить получателя и реквизиты", "rose", reason,
                   "Приостановить подготовку платежа; сверить договор и подписанное ДС в Directum RX.",
                   "requisites", amount, "Закупщик и Финансовый директор", f"{order['buyer']} / Финансовый директор")
            continue
        check("П-2 (Поставщик)", "ok", f"Поставщик совпадает с {order['supplier']}. Для платежа использовать проверенные реквизиты договора.")

        if p["ambiguous_invoice_data"]:
            review("В письме найдено несколько товарных строк или разные итоговые суммы. Уточните актуальные данные счёта.", "П-8 (Арифметика)")
            continue

        replacement = corrections.get(key)
        if replacement and index < replacement[0]:
            reason = f"Версия счёта № {inv} заменена более поздним исправленным документом {replacement[1]} (П-3)."
            check("П-3 (Версии счёта)", "error", reason)
            finish("DUPLICATE_OR_REPLACED", f"Заменён исправленным ({replacement[1]})", "amber", reason,
                   f"Архивировать эту версию. Проверять актуальную версию {replacement[1]} отдельно.", "duplicate", amount)
            continue
        if all(key) and key in seen:
            original = seen[key]
            reason = f"Счёт № {inv} с нормализованным номером {key[1]} повторяет документ {original} того же поставщика (П-3)."
            check("П-3 (Дубликаты)", "error", reason)
            finish("DUPLICATE_OR_REPLACED", f"Дубликат счёта ({original})", "amber", reason,
                   f"Не включать повтор в реестр. Уточнить оплату документа {original} по выписке.",
                   "duplicate", amount, "Казначей", "Казначейство")
            continue
        if all(key):
            seen[key] = em["id"]
        check("П-3 (Активная версия)", "ok", "Проверяется единственная активная версия счёта у поставщика.")

        missing = []
        for field, label in (("raw_invoice_no", "номер счёта"), ("raw_qty", "количество"),
                             ("raw_price", "цена"), ("total_amount", "итоговая сумма"),
                             ("converted_qty", "количество в единице заказа"), ("converted_unit", "единица измерения")):
            if p.get(field) in (None, ""):
                missing.append(label)
        if missing:
            p["missing_extraction"] = [
                key for key, field in (("invoice", "raw_invoice_no"), ("quantity", "raw_qty"),
                                       ("price", "raw_price"), ("total", "total_amount"), ("unit", "converted_unit"))
                if p.get(field) in (None, "")
            ]
            review("Не удалось извлечь обязательные поля: " + ", ".join(missing) + ". Значения заказа не подставляются вместо данных счёта.")
            continue
        if any(p[field] <= 0 for field in ("raw_qty", "raw_price", "total_amount", "converted_qty", "converted_unit_price")):
            review("Количество, цена, фасовка и сумма должны быть положительными. Требуется проверка исходного счёта.")
            continue

        snippet = p["material_snippet"]
        match = match_material_similarity(snippet, order["material"])
        unit = normalize_unit(order["unit"])
        units_match = normalize_unit(p["converted_unit"]) == unit
        method = "rules"
        if (
            match.score < 0.85 and not match.conflict and units_match
            and material_advice is not None
        ):
            advice = material_advice(em["id"], snippet, order["material"])
            if advice:
                source, target = advice
                pattern = rf"(?<!\w){re.escape(source)}(?!\w)"
                adjusted = re.sub(pattern, lambda _: target, snippet, flags=re.I)
                verified = match_material_similarity(adjusted, order["material"])
                if adjusted != snippet and verified.score >= 0.85:
                    match = MaterialMatch(verified.score, f"ИИ сопоставил «{source}» → «{target}» по заказу {oid}", advice)
                    method = "ai"
        if match.score < 0.85 or not units_match:
            review(f"Материал или единица счёта не подтверждены: {match.note}; единица после пересчёта «{p['converted_unit']}», "
                   f"в заказе «{order['material']}», {unit}. Уточните номенклатуру и фасовку.", "П-7 (Материал и единицы)")
            continue
        if match.words:
            source, target = match.words
            original = re.search(rf"(?<!\w){re.escape(source)}(?!\w)", snippet, re.I)
            if original:
                p["material_mapping"] = {"source": original.group(), "target": target, "method": method}
        check("П-7 (Материал и единицы)", "ok", f"{match.note}. {p['conversion_formula'] or 'Единица счёта совпадает с единицей заказа: ' + unit}.")

        expected = round(p["raw_qty"] * p["raw_price"], 2)
        difference = round(amount - expected, 2)
        if abs(difference) >= 0.01:
            reason = f"В счёте № {inv}: {p['raw_qty']:g} × {p['raw_price']:g} = {format_amount(expected)} ₽; указано {format_amount(amount)} ₽. Расхождение {difference:+,.2f} ₽."
            check("П-8 (Сумма счёта)", "error", reason)
            finish("MATH_ERROR", "Ошибка в сумме счёта", "purple", reason,
                   f"Запросить у поставщика исправленный счёт № {inv} на {format_amount(expected)} ₽.",
                   "math_error", abs(difference), "Поставщик", supplier)
            continue
        check("П-8 (Сумма счёта)", "ok", f"{p['raw_qty']:g} × {p['raw_price']:g} = {format_amount(expected)} ₽.")

        price = order["order_price"]
        max_qty = order["ordered_qty"]
        approval_note = "Действуют условия заказа ERP."
        if app_eff.get("exists"):
            if app_eff.get("order_id") != oid:
                review("Указанное согласование относится к другому заказу. Уточните привязку в Directum RX.", "П-6 (Границы согласования)")
                continue
            approval_note = f"{app_eff['approval_id']}: {app_eff['status']}."
            if app_eff["is_signed"]:
                applicable = True
                if app_eff["effective_from_str"]:
                    effective_date = parse_case_date(app_eff["effective_from_str"])
                    accepted_date = parse_case_date(order["last_acceptance_date"])
                    if not effective_date:
                        review("В согласовании указана некорректная дата вступления в силу.", "П-6 (Дата действия)")
                        continue
                    if not accepted_date:
                        review("Для применения согласования нужна дата фактической приёмки. Проверьте дату в выгрузке.", "П-6 (Дата действия)")
                        continue
                    applicable = accepted_date >= effective_date
                    approval_note += f" Действует с {app_eff['effective_from_str']}; приёмка {order['last_acceptance_date']}."
                if applicable:
                    if app_eff["new_price"] is not None:
                        price = app_eff["new_price"]
                    if app_eff["new_qty"] is not None:
                        max_qty = app_eff["new_qty"]
                else:
                    approval_note += " Для этой поставки действуют прежние условия ERP."
        qty, inv_price = p["converted_qty"], p["converted_unit_price"]
        if abs(inv_price - price) > 1e-4:
            reason = f"Цена счёта {inv_price:g} ₽/{unit} отличается от действующей {price:g} ₽/{unit}. {approval_note}"
            check("П-6 (Действующая цена)", "error", reason)
            finish("PRICE_OR_QTY_UNAPPROVED", "Цена не согласована", "orange", reason,
                   f"Уточнить у закупщика {order['buyer']} основание цены; запросить исправление на {format_amount(qty * price)} ₽ либо подписанное согласование.",
                   "unapproved_change", max(0, qty * (inv_price - price)), "Закупщик", order["buyer"])
            continue
        if qty > max_qty:
            excess = qty - max_qty
            reason = (f"Счёт № {inv} на {qty:g} {unit} ({format_amount(amount)} ₽), согласовано {max_qty:g} {unit} ({format_amount(max_qty * price)} ₽). "
                      f"Принято {order['accepted_qty']:g} {unit}; приёмка не заменяет согласование излишка {excess:g} {unit}. {approval_note}")
            check("П-6 (Количество заказа)", "error", reason)
            finish("PRICE_OR_QTY_UNAPPROVED", "Превышен объём заказа", "orange", reason,
                   f"Запросить согласование излишка {excess:g} {unit} у закупщика и основание приёмки у склада, либо исправленный счёт на {format_amount(max_qty * price)} ₽.",
                   "unapproved_change", excess * price, "Закупщик и Начальник склада", f"{order['buyer']} / Начальник склада")
            continue
        check("П-6 (Цена и количество)", "ok", f"Цена {price:g} ₽/{unit}, лимит заказа {max_qty:g} {unit}. {approval_note}")

        prior_qty, prior_ids = billed.get(oid, (0.0, []))
        if prior_qty + qty > max_qty + 1e-6:
            reason = (f"По {oid} уже выставлено {prior_qty:g} {unit} в активных счетах {', '.join(prior_ids)}. "
                      f"Новый счёт № {inv} добавляет {qty:g} {unit}: всего {prior_qty + qty:g} при согласованных {max_qty:g} {unit}.")
            check("П-3 (Повторное выставление объёма)", "error", reason)
            finish("DUPLICATE_OR_REPLACED", "Повторно выставлен объём заказа", "amber", reason,
                   "Уточнить у поставщика, какие счета заменяются и к каким партиям они относятся; повторно объём в реестр не включать.",
                   "duplicate", amount, "Поставщик и Закупщик", f"{supplier} / {order['buyer']}")
            continue
        billed[oid] = (prior_qty + qty, prior_ids + [em["id"]])
        available = max(0.0, order["accepted_qty"] - prior_qty)
        p["available_accepted_qty"] = available
        if qty > available + 1e-6:
            shortage = qty - available
            reason = (f"Принято по {oid}: {order['accepted_qty']:g} {unit}; ранее выставлено в активных счетах {prior_qty:g} {unit}. "
                      f"Для счёта № {inv} доступно {available:g} из {qty:g} {unit}. Не обеспечено приёмкой {shortage:g} {unit} ({format_amount(shortage * price)} ₽). "
                      "Условия предоплаты отсутствуют в выгрузке: без них нельзя готовить оплату или окончательный отказ (П-4, П-5).")
            check("П-4, П-5 (Приёмка и предоплата)", "warn", reason)
            finish("NOT_ACCEPTED_YET", "Недостаточно подтверждённой приёмки", "blue", reason,
                   "Запросить у закупщика условия предоплаты и у склада сведения о партии. "
                   + (f"Если оплата после приёмки — уточнить счёт на доступные {available:g} {unit} ({format_amount(available * price)} ₽)."
                      if available > 0 else "Если предоплата не предусмотрена, дождаться проведения приёмки новой партии."),
                   "unaccepted_goods", shortage * price, "Закупщик и Начальник склада", f"{order['buyer']} / Начальник склада")
            continue
        check("П-4, П-5 (Приёмка)", "ok", f"Для этого счёта доступно {available:g} {unit}, требуется {qty:g}; ранее выставлено {prior_qty:g}. Предоплата не требуется.")
        check("П-9 (Контроль оплаты)", "warn", "Банковской выписки нет в выгрузке; нужна явная сверка казначея перед подготовкой платежа.")
        finish("READY_TO_PAY", "Готов в проект реестра", "emerald",
               f"Заказ, поставщик, активная версия, материал, единицы, арифметика, действующая цена и доступная приёмка проверены. Сумма {format_amount(amount)} ₽. Требуется сверка выписки и реквизитов договора.",
               "Запросить у казначея подтверждение, что счёт не оплачен. После сверки включить в реестр на утверждение финансовому директору.",
               role="Казначей и Финансовый директор", recipient="Казначейство / Финансовый директор")

    # API возвращает документы в порядке исходного набора, расчёт при этом хронологический.
    by_id = {result["id"]: result for result in results}
    results = [by_id[em["id"]] for em in db["emails"]]
    return {"items": results, "summary": _compute_summary_metrics(results, orders, approvals, rules_ref),
            "orders": list(orders.values()), "approvals": list(approvals.values()), "rules": list(rules_ref.values())}


def _build_item_result(
    em: Dict[str, str],
    p: Dict[str, Any],
    order: Optional[Dict[str, Any]],
    app_eff: Dict[str, Any],
    status_code: str,
    status_label: str,
    status_color: str,
    risk_category: str,
    stated_amount: float,
    payable_amount: float,
    prevented_risk: float,
    triggered_rules: List[str],
    rule_checks: List[Dict[str, str]],
    primary_reason: str,
    next_step: str,
    actions: List[Dict[str, str]],
) -> Dict[str, Any]:
    dedup_rules = []
    for r in triggered_rules:
        if r not in dedup_rules:
            dedup_rules.append(r)

    return {
        "id": em["id"],
        "received_at": em["received_at"],
        "sender": em["sender"],
        "text": em["text"],
        "supplier_name": p["sender_company"],
        "raw_invoice_no": p["raw_invoice_no"] or "—",
        "canonical_invoice_no": p["canonical_invoice_no"] or "—",
        "order_id": order["order_id"] if order else "—",
        "order": order,
        "approval": app_eff if app_eff.get("exists") else None,
        "match_confidence": p["match_confidence"],
        "p1_reason": p["p1_reason"],
        "raw_qty": p["raw_qty"],
        "raw_unit": p["raw_unit"],
        "raw_price": p["raw_price"],
        "converted_qty": p["converted_qty"],
        "converted_unit": p["converted_unit"],
        "converted_unit_price": p["converted_unit_price"],
        "conversion_formula": p["conversion_formula"],
        "material_mapping": p.get("material_mapping"),
        "unit_mapping": p.get("unit_mapping") if order and normalize_unit(p["converted_unit"]) == normalize_unit(order["unit"]) else None,
        "missing_extraction": p.get("missing_extraction", []),
        "available_accepted_qty": p.get("available_accepted_qty"),
        "stated_amount": stated_amount,
        "payable_amount": payable_amount,
        "prevented_risk": prevented_risk,
        "status_code": status_code,
        "status_label": status_label,
        "status_color": status_color,
        "risk_category": risk_category,
        "triggered_rules": dedup_rules,
        "rule_checks": rule_checks,
        "primary_reason": primary_reason,
        "next_step": next_step,
        "actions": actions,
    }


def _compute_summary_metrics(
    results: List[Dict[str, Any]],
    orders: Dict[str, Dict[str, Any]],
    approvals: Dict[str, Dict[str, Any]],
    rules_ref: Dict[str, Dict[str, str]],
) -> Dict[str, Any]:
    ready_items = [r for r in results if r["status_code"] == "READY_TO_PAY"]
    blocked_items = [r for r in results if r["status_code"] not in ("READY_TO_PAY", "INFO_LETTER")]
    info_items = [r for r in results if r["status_code"] == "INFO_LETTER"]

    total_payable = sum(r["payable_amount"] for r in ready_items)
    total_prevented = sum(r["prevented_risk"] for r in results)

    by_category = {
        "duplicate": sum(r["prevented_risk"] for r in results if r["risk_category"] == "duplicate"),
        "requisites": sum(r["prevented_risk"] for r in results if r["risk_category"] == "requisites"),
        "math_error": sum(r["prevented_risk"] for r in results if r["risk_category"] == "math_error"),
        "unapproved_change": sum(r["prevented_risk"] for r in results if r["risk_category"] == "unapproved_change"),
        "unaccepted_goods": sum(r["prevented_risk"] for r in results if r["risk_category"] == "unaccepted_goods"),
    }

    counts_by_status: Dict[str, int] = {}
    for r in results:
        counts_by_status[r["status_code"]] = counts_by_status.get(r["status_code"], 0) + 1

    return {
        "total_emails": len(results),
        "ready_to_pay_count": len(ready_items),
        "blocked_or_disputed_count": len(blocked_items),
        "info_letters_count": len(info_items),
        "total_payable_rub": round(total_payable, 2),
        "total_prevented_risk_rub": round(total_prevented, 2),
        "risk_breakdown_rub": by_category,
        "counts_by_status": counts_by_status,
        "orders_count": len(orders),
        "approvals_count": len(approvals),
        "rules_count": len(rules_ref),
    }


def analyze_single_custom_email(
    xlsx_path: Any,
    sender: str,
    text: str,
    received_at: str = "16.11 14:00",
    fallback_xlsx_path: Optional[str] = None,
    ai_fields: Optional[Dict[str, str]] = None,
    material_advisor: Optional[MaterialAdvisor] = None,
) -> Dict[str, Any]:
    db = load_case_database(xlsx_path, fallback_xlsx_path=fallback_xlsx_path)
    return analyze_new_email(db, sender, text, received_at, ai_fields, material_advisor)


def analyze_new_email(
    db: Dict[str, Any],
    sender: str,
    text: str,
    received_at: str,
    ai_fields: Optional[Dict[str, str]] = None,
    material_advisor: Optional[MaterialAdvisor] = None,
    workbook_fields: Optional[Dict[str, Dict[str, str]]] = None,
    workbook_advisor: Optional[BatchMaterialAdvisor] = None,
) -> Dict[str, Any]:
    """Сверяет новое письмо в контексте очереди без изменения её данных."""
    existing_ids = {email["id"] for email in db["emails"]}
    index = len(existing_ids) + 1
    while f"ЖЮРИ-{index:02d}" in existing_ids:
        index += 1
    custom_id = f"ЖЮРИ-{index:02d}"
    new_email = {
        "id": custom_id,
        "received_at": received_at,
        "sender": sender,
        "text": text,
    }
    confirmed = dict(workbook_fields or {})
    if ai_fields is not None:
        confirmed[custom_id] = ai_fields

    def advise(email_id, invoice_material, order_material):
        if email_id == custom_id:
            return material_advisor(invoice_material, order_material) if material_advisor else None
        if workbook_advisor:
            return workbook_advisor(email_id, invoice_material, order_material)
        return None

    full_run = analyze_all_emails(
        {**db, "emails": [*db["emails"], new_email]},
        confirmed_ai=confirmed,
        material_advice=advise if material_advisor or workbook_advisor else None,
    )
    return full_run["items"][-1]


if __name__ == "__main__":
    default_xlsx = os.path.join(os.path.dirname(__file__), "data", "case04.xlsx")
    db_data = load_case_database(default_xlsx)
    analysis = analyze_all_emails(db_data)
    print(f"Проверено писем: {analysis['summary']['total_emails']}")
    print(f"Готово к оплате: {analysis['summary']['ready_to_pay_count']} шт. на сумму {analysis['summary']['total_payable_rub']:,.0f} ₽")
    print(f"Предотвращено рисков/переплат: {analysis['summary']['total_prevented_risk_rub']:,.0f} ₽")
    print("Детализация рисков:", json.dumps(analysis["summary"]["risk_breakdown_rub"], ensure_ascii=False))
    print("-" * 100)
    for item in analysis["items"]:
        print(
            f"{item['id']} | Заказ: {item['order_id']:5s} | Счёт: {item['raw_invoice_no']:6s} | "
            f"{item['status_label']:38s} | Сумма: {item['stated_amount']:8.0f} ₽ | "
            f"К оплате: {item['payable_amount']:8.0f} ₽ | Риск: {item['prevented_risk']:8.0f} ₽ | "
            f"Правила: {','.join(item['triggered_rules'])}"
        )
