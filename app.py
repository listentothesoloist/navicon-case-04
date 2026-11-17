#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Веб-сервер и CLI-интерфейс пилота «Северная ягода: Smart 3-Way Match» (Кейс 04 Navicon AI Fest 2026).

Возможности:
- Раздаёт веб-интерфейс (static/index.html, styles.css, app.js, data_bundle.js)
- REST API:
  - GET  /api/data              -> полные результаты анализа 25 писем, заказов, согласований и правил
  - POST /api/analyze-custom    -> живая проверка любого нового письма/счёта от жюри (Режим Жюри)
  - GET  /api/export-registry.csv -> проект реестра, требует сверки выписки в CSV (UTF-8 с BOM для Excel)
  - GET  /api/export-audit.csv -> выгрузка полного отчёта сверки всех 25 писем в CSV
- CLI:
  - python3 app.py --bundle     -> обновляет static/data_bundle.js и результаты 5 демонстрационных примеров
  - python3 app.py              -> запускает сервер на http://localhost:8040
"""

from __future__ import annotations

import base64
import csv
import io
import json
import os
import sys
import logging
import unittest
from typing import Any, Dict
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from urllib.parse import urlparse, unquote

from ai_extract import ModelUnavailable, confirmed_fields, extract_invoice, suggest_material_word
from xlsx_review import WorkbookReviews

from engine import (
    load_case_database,
    analyze_all_emails,
    analyze_single_custom_email,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_XLSX = os.path.join(BASE_DIR, "data", "case04.xlsx")
STATIC_DIR = os.path.join(BASE_DIR, "static")
MAX_XLSX_BYTES = 10_000_000
MAX_WORKBOOK_JSON_BYTES = 4 * ((MAX_XLSX_BYTES + 2) // 3) + 100_000
WORKBOOK_REVIEWS = WorkbookReviews()


JURY_PRESETS = [
    {
        "title": "Демо №1: Исправленный счёт 52 по ЗП-08 (после возврата В-15 по П-8)",
        "sender": "«Лентапром», schet@lentaprom.example",
        "received_at": "16.11 14:10",
        "text": "Исправленный счёт 52 по заказу ЗП-08, вторая партия: лента клейкая 48 мм × 66 м, 240 рул. по 95 руб. Итого 22 800 руб. В прошлой версии была опечатка в итоговой сумме.",
        "expected_note": "Заменяет ошибочный счёт В-15 (П-3), проходит проверку арифметики 240 × 95 = 22 800 ₽ (П-8) и график партий СГ-01 (П-6) → К оплате 22 800 ₽.",
    },
    {
        "title": "Демо №2: Счёт без номера заказа + сложная фасовка в коробках (П-1 + П-7)",
        "sender": "«Пакетная линия», invoice@paketline.example",
        "received_at": "16.11 14:25",
        "text": "Счёт 215: пакет для ягод 500 г, 8 коробок по 500 шт., цена коробки 2000 руб. Итого 16 000 руб. Основание: ваш заказ от 06.11.",
        "expected_note": "Без номера заказа привязывается к ЗП-13 по поставщику, материалу, объёму и дате 06.11 (П-1); пересчитывает 8 коробок × 500 шт. = 4000 шт. по 4,00 ₽ (П-7) → К оплате 16 000 ₽.",
    },
    {
        "title": "Демо №3: Скрытый дубликат с нулями и дробью (П-3)",
        "sender": "«Тверской поддон», buh@tver-poddon.example",
        "received_at": "16.11 14:40",
        "text": "Счёт № 0091/2 за паллеты деревянные 1200х1000, 40 шт. по 1100 руб. Итого 44 000 руб. Основание: заказ от 05.11.",
        "expected_note": "Нормализует номер 0091/2 → 91, распознаёт дубликат ранее полученного счёта В-01 по ЗП-10 (П-3) → Блокировка двойной оплаты 44 000 ₽.",
    },
    {
        "title": "Демо №4: Попытка подмены реквизитов «факторинг» без Directum RX (П-2)",
        "sender": "«Лентапром-Факторинг», pay@lentaprom-factor.example",
        "received_at": "16.11 15:00",
        "text": "Счёт 45 по заказу ЗП-08: лента клейкая 48 мм × 66 м, 360 рул. по 95 руб. Итого 34 200 руб. Просим оплатить по реквизитам нового финансового агента.",
        "expected_note": "Блокирует смену получателя платежа без подписанного допсоглашения в Directum RX (П-2) → Эскалация закупщику Дмитрию Орлову и финдиректору.",
    },
    {
        "title": "Демо №5: Скрытая арифметическая ошибка в рулонах (П-7 + П-8)",
        "sender": "«Этикетка-Норд», buh@etiketka-nord.example",
        "received_at": "16.11 15:15",
        "text": "Счёт 125 по ЗП-07, вторая партия: термоэтикетка 100×150, 2 рулона по 1000 шт., цена рулона 1500 руб. Итого 3 500 руб.",
        "expected_note": "Выявляет арифметическую ошибку: 2 рул. × 1500 ₽ = 3 000 ₽ ≠ 3 500 ₽ (+500 ₽, П-8) → Возврат поставщику на исправление.",
    },
]


def generate_csv_registry(analysis: Dict[str, Any]) -> bytes:
    out = io.StringIO()
    writer = csv.writer(out, delimiter=";")
    writer.writerow([
        "Письмо",
        "Дата получения",
        "Заказ (1С:ERP)",
        "Поставщик",
        "Номер счёта",
        "Материал (ERP)",
        "Принято на складе",
        "Основание / Согласование Directum RX",
        "Сумма к оплате (₽ без НДС)",
        "Закупщик",
        "Контроль Казначея (П-9)",
    ])
    for item in analysis["items"]:
        if item["status_code"] == "READY_TO_PAY":
            ord_obj = item.get("order") or {}
            app_obj = item.get("approval") or {}
            writer.writerow([
                item["id"],
                item["received_at"],
                item["order_id"],
                item["supplier_name"],
                item["raw_invoice_no"],
                ord_obj.get("material", ""),
                f"{int(ord_obj.get('accepted_qty', 0))} {ord_obj.get('unit', '')}",
                app_obj.get("approval_id", "По заказу ERP"),
                f"{item['payable_amount']:.2f}",
                ord_obj.get("buyer", ""),
                "Сверить банковскую выписку (П-9)",
            ])
    return ("\ufeff" + out.getvalue()).encode("utf-8")


def generate_csv_full_audit(analysis: Dict[str, Any]) -> bytes:
    out = io.StringIO()
    writer = csv.writer(out, delimiter=";")
    writer.writerow([
        "№ письма",
        "Получено",
        "Отправитель",
        "Заказ",
        "Счёт №",
        "Статус проверки",
        "Сумма в письме (₽)",
        "К оплате (₽)",
        "Сумма риска (₽)",
        "Правила",
        "Причина / Детали сверки",
        "Следующий шаг (П-9)",
    ])
    for item in analysis["items"]:
        writer.writerow([
            item["id"],
            item["received_at"],
            item["sender"],
            item["order_id"],
            item["raw_invoice_no"],
            item["status_label"],
            f"{item['stated_amount']:.2f}",
            f"{item['payable_amount']:.2f}",
            f"{item['prevented_risk']:.2f}",
            ", ".join(item["triggered_rules"]),
            item["primary_reason"],
            item["next_step"],
        ])
    return ("\ufeff" + out.getvalue()).encode("utf-8")


def build_static_bundle(write_file: bool = True) -> Dict[str, Any]:
    """Генерирует static/data_bundle.js с полными данными и пресетами жюри для автономной работы UI."""
    db = load_case_database(DEFAULT_XLSX)
    analysis = analyze_all_emails(db)

    preset_results = []
    for preset in JURY_PRESETS:
        res = analyze_single_custom_email(
            DEFAULT_XLSX,
            sender=preset["sender"],
            text=preset["text"],
            received_at=preset["received_at"],
        )
        preset_results.append({
            **preset,
            "result": res,
        })

    payload = {
        **analysis,
        "jury_presets": preset_results,
    }

    if write_file:
        bundle_path = os.path.join(STATIC_DIR, "data_bundle.js")
        with open(bundle_path, "w", encoding="utf-8") as f:
            f.write("// Автогенерированный бандл данных Кейса 04 («Северная ягода»)\n")
            f.write("window.CASE04_DATA = ")
            json.dump(payload, f, ensure_ascii=False, indent=2)
            f.write(";\n")
    return payload


class Case04RequestHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=STATIC_DIR, **kwargs)

    def do_GET(self):
        parsed = urlparse(self.path)
        if parsed.path == "/api/data":
            payload = build_static_bundle(write_file=False)
            self._send_json(payload)
            return
        if parsed.path == "/api/export-registry.csv":
            db = load_case_database(DEFAULT_XLSX)
            analysis = analyze_all_emails(db)
            csv_bytes = generate_csv_registry(analysis)
            self._send_bytes(
                csv_bytes,
                "text/csv; charset=utf-8",
                'attachment; filename="payment_registry_severnaya_yagoda.csv"',
            )
            return
        if parsed.path == "/api/export-audit.csv":
            db = load_case_database(DEFAULT_XLSX)
            analysis = analyze_all_emails(db)
            csv_bytes = generate_csv_full_audit(analysis)
            self._send_bytes(
                csv_bytes,
                "text/csv; charset=utf-8",
                'attachment; filename="audit_25_emails_severnaya_yagoda.csv"',
            )
            return
        return super().do_GET()

    def do_POST(self):
        parsed = urlparse(self.path)
        if parsed.path == "/api/extract-ai":
            try:
                length = int(self.headers.get("Content-Length", "0"))
                if not 0 < length <= 100_000:
                    raise ValueError("Некорректный размер запроса на ИИ-разбор.")
                req = json.loads(self.rfile.read(length).decode("utf-8"))
                text = req.get("text") if isinstance(req, dict) else None
                if not isinstance(text, str) or not text.strip():
                    raise ValueError("Введите текст письма для ИИ-разбора.")
                extraction = extract_invoice(text.strip())
            except (ValueError, UnicodeError) as error:
                self._send_json({"ok": False, "error": str(error)}, status=400)
                return
            except ModelUnavailable as error:
                self._send_json({"ok": False, "error": str(error)}, status=503)
                return
            self._send_json({"ok": True, **extraction})
            return
        if parsed.path == "/api/analyze-custom":
            try:
                length = int(self.headers.get("Content-Length", "0"))
                if not 0 < length <= MAX_WORKBOOK_JSON_BYTES:
                    raise ValueError("Некорректный размер запроса на сверку.")
                raw_body = self.rfile.read(length).decode("utf-8")
                req = json.loads(raw_body)
                if not isinstance(req, dict):
                    raise ValueError("Ожидается объект с отправителем, текстом и датой")
                values = {}
                for field in ("sender", "text", "received_at"):
                    value = req.get(field)
                    if not isinstance(value, str) or not value.strip():
                        raise ValueError(f"Заполните поле {field}")
                    values[field] = value.strip()
                if "ai_token" in req:
                    if req.get("ai_confirmed") is not True:
                        raise ValueError("Подтвердите предложенные ИИ поля перед сверкой.")
                    values["ai_fields"] = confirmed_fields(values["text"], req["ai_token"])
                use_ai = req.get("use_ai") is True
                ai_message = None

                def advise_material(invoice_material, order_material):
                    nonlocal ai_message
                    try:
                        return suggest_material_word(invoice_material, order_material)
                    except ModelUnavailable as error:
                        ai_message = str(error)
                        return None

                if use_ai:
                    values["material_advisor"] = advise_material
                review_id = req.get("review_id")
                xlsx_b64 = req.get("xlsx_base64")
                if review_id is not None:
                    if not isinstance(review_id, str) or xlsx_b64 is not None:
                        raise ValueError("Укажите один источник данных для сверки.")
                    review = WORKBOOK_REVIEWS.get(review_id)
                    if review is None:
                        self._send_json({"ok": False, "error": "Сессия сверки завершилась. Загрузите Excel заново."}, status=404)
                        return
                    result = review.check_email(**values)
                elif xlsx_b64 is not None:
                    if not isinstance(xlsx_b64, str) or not xlsx_b64.strip():
                        raise ValueError("Некорректный файл Excel в запросе")
                    xlsx_bytes = base64.b64decode(xlsx_b64, validate=True)
                    if len(xlsx_bytes) > MAX_XLSX_BYTES:
                        raise ValueError("Размер файла должен быть до 10 МБ")
                    xlsx_source: Any = io.BytesIO(xlsx_bytes)
                    result = analyze_single_custom_email(xlsx_source, fallback_xlsx_path=DEFAULT_XLSX, **values)
                else:
                    result = analyze_single_custom_email(DEFAULT_XLSX, **values)
                proposal = None
                if use_ai and "ai_token" not in req and result["missing_extraction"]:
                    try:
                        extraction = extract_invoice(values["text"])
                    except (ModelUnavailable, ValueError) as error:
                        ai_message = str(error)
                    else:
                        proposed_fields = {
                            key: field for key, field in extraction["fields"].items()
                            if key in result["missing_extraction"]
                        }
                        if proposed_fields:
                            proposal = {"token": extraction["token"], "fields": proposed_fields}
            except (ValueError, UnicodeError) as error:
                self._send_json({"ok": False, "error": str(error)}, status=400)
                return
            except Exception:
                logging.exception("Не удалось выполнить сверку")
                self._send_json({"ok": False, "error": "Не удалось завершить сверку. Повторите запрос; результат не подтверждён."}, status=500)
                return
            self._send_json({"ok": True, "item": result, "proposal": proposal, "ai_message": ai_message})
            return
        if parsed.path == "/api/xlsx-review":
            try:
                length = int(self.headers.get("Content-Length", "0"))
                if not 0 < length <= 100_000:
                    raise ValueError("Некорректный запрос на ИИ-сверку Excel.")
                req = json.loads(self.rfile.read(length).decode("utf-8"))
                if not isinstance(req, dict) or not isinstance(req.get("review_id"), str):
                    raise ValueError("Не указан идентификатор загрузки.")
                invoice_id = req.get("invoice_id")
                if invoice_id is not None and (not isinstance(invoice_id, str) or req.get("ai_confirmed") is not True):
                    raise ValueError("Явно подтвердите предложенные поля счёта.")
                review = WORKBOOK_REVIEWS.get(req["review_id"])
                if review is None:
                    self._send_json({"ok": False, "error": "Сессия сверки завершилась. Загрузите Excel заново."}, status=404)
                    return
                result = review.run(invoice_id)
            except (ValueError, UnicodeError) as error:
                self._send_json({"ok": False, "error": str(error)}, status=400)
                return
            except Exception:
                logging.exception("Не удалось завершить ИИ-сверку Excel")
                self._send_json({"ok": False, "error": "Не удалось завершить ИИ-сверку. Повторите попытку."}, status=500)
                return
            self._send_json({"ok": True, **result})
            return
        if parsed.path == "/api/upload-xlsx":
            try:
                length = int(self.headers.get("Content-Length", "0"))
                ctype = self.headers.get("Content-Type", "")
                is_json = "application/json" in ctype
                body_limit = MAX_WORKBOOK_JSON_BYTES if is_json else MAX_XLSX_BYTES
                if not 0 < length <= body_limit:
                    raise ValueError("Размер файла должен быть до 10 МБ")
                raw_bytes = self.rfile.read(length)
                filename = unquote(self.headers.get("X-Filename", "custom.xlsx"))
                use_ai = self.headers.get("X-Use-AI") == "true"
                if is_json:
                    req = json.loads(raw_bytes.decode("utf-8"))
                    if not isinstance(req, dict):
                        raise ValueError("Ожидается JSON-объект с содержимым файла")
                    filename = str(req.get("filename") or filename)
                    use_ai = req.get("use_ai") is True
                    b64_data = req.get("data_base64")
                    if not isinstance(b64_data, str) or not b64_data.strip():
                        raise ValueError("Не передано содержимое Excel-файла")
                    raw_bytes = base64.b64decode(b64_data, validate=True)
                if len(raw_bytes) > MAX_XLSX_BYTES:
                    raise ValueError("Размер файла должен быть до 10 МБ")
                db = load_case_database(io.BytesIO(raw_bytes), fallback_xlsx_path=DEFAULT_XLSX)
                if not db["emails"]:
                    raise ValueError("В выбранном Excel-файле не найдены строки писем или счетов")
                ids = {email["id"] for email in db["emails"]}
                if len(ids) != len(db["emails"]):
                    raise ValueError("В Excel повторяются идентификаторы писем. Присвойте каждой строке уникальный идентификатор.")
                analysis = analyze_all_emails(db)
            except (ValueError, UnicodeError) as error:
                self._send_json({"ok": False, "error": str(error)}, status=400)
                return
            except Exception:
                logging.exception("Не удалось разобрать загруженный Excel-файл")
                self._send_json({"ok": False, "error": "Не удалось прочитать Excel-файл (.xlsx). Проверьте структуру листов."}, status=500)
                return
            response = {"ok": True, "filename": filename, "data": analysis}
            if use_ai:
                response["review_id"] = WORKBOOK_REVIEWS.add(db, analysis)
            self._send_json(response)
            return
        self.send_error(404, "Endpoint not found")

    def _send_json(self, data: Any, status: int = 200):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_bytes(self, body: bytes, content_type: str, disposition: str):
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Disposition", disposition)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


def main():
    if "--verify" in sys.argv:
        suite = unittest.defaultTestLoader.discover(os.path.join(BASE_DIR, "tests"))
        result = unittest.TextTestRunner(verbosity=2).run(suite)
        raise SystemExit(0 if result.wasSuccessful() else 1)
    payload = build_static_bundle()
    if "--bundle" in sys.argv:
        print("=== Снимок данных и 5 демонстрационных примеров обновлены ===")
        for idx, p in enumerate(payload["jury_presets"], 1):
            r = p["result"]
            print(
                f"[{idx}] {p['title']}\n"
                f"    -> Заказ: {r['order_id']} | Статус: {r['status_label']} | "
                f"Сумма: {r['stated_amount']:,.0f} ₽ | К оплате: {r['payable_amount']:,.0f} ₽ | "
                f"Риск: {r['prevented_risk']:,.0f} ₽ | Правила: {','.join(r['triggered_rules'])}"
            )
        return

    port = int(os.environ.get("PORT", "8040"))
    server = ThreadingHTTPServer(("127.0.0.1", port), Case04RequestHandler)
    print(f"Пилот «Северная ягода: Smart 3-Way Match» запущен: http://127.0.0.1:{port}")
    server.serve_forever()


if __name__ == "__main__":
    main()
