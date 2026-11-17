import copy
import io
import json
import zipfile
from pathlib import Path
import unittest
from unittest.mock import patch

from engine import analyze_all_emails, analyze_single_custom_email, load_case_database
from app import DEFAULT_XLSX, JURY_PRESETS

FIXTURES = json.loads((Path(__file__).parent / 'fixtures/audit_cases.json').read_text())


class EngineTests(unittest.TestCase):
    def setUp(self):
        self.db = load_case_database(DEFAULT_XLSX)

    def custom(self, sender, text, received_at='16.11 14:30'):
        return analyze_single_custom_email(DEFAULT_XLSX, sender, text, received_at)

    def run_db(self, db=None):
        return analyze_all_emails(db or self.db)

    def test_source_documents_status_amounts_and_risks(self):
        groups = {
            'READY_TO_PAY': [1, 2, 4, 5, 6, 8, 9, 12],
            'DUPLICATE_OR_REPLACED': [3, 14, 18, 22, 23],
            'CRITICAL_REQUISITES': [16, 25],
            'PRICE_OR_QTY_UNAPPROVED': [10, 13, 21, 24],
            'MATH_ERROR': [15], 'NOT_ACCEPTED_YET': [7, 17], 'INFO_LETTER': [11, 19, 20],
        }
        statuses = {f'В-{n:02}': status for status, numbers in groups.items() for n in numbers}
        payable = {1:44000, 2:15000, 4:34200, 5:14000, 6:36000, 8:55000, 9:32500, 12:15000}
        risks = {3:36000, 7:8000, 10:1200, 13:4500, 14:15000, 15:1000, 16:40000,
                 17:72000, 18:40000, 21:1600, 22:32500, 23:8000, 24:480, 25:14000}
        result = self.run_db()
        self.assertEqual(len(result['items']), 25)
        for item in result['items']:
            with self.subTest(document=item['id']):
                n = int(item['id'][2:])
                self.assertEqual(item['status_code'], statuses[item['id']])
                self.assertEqual(item['payable_amount'], payable.get(n, 0))
                self.assertEqual(item['prevented_risk'], risks.get(n, 0))
        self.assertEqual(result['summary']['total_payable_rub'], 245700)
        self.assertEqual(result['summary']['total_prevented_risk_rub'], 274280)

    def test_demo_examples(self):
        for example, status in zip(JURY_PRESETS, ['READY_TO_PAY', 'READY_TO_PAY', 'DUPLICATE_OR_REPLACED', 'CRITICAL_REQUISITES', 'MATH_ERROR']):
            with self.subTest(example=example['title']):
                result = self.custom(example['sender'], example['text'], example['received_at'])
                self.assertEqual(result['status_code'], status)

    def test_audit_regressions(self):
        for case in FIXTURES:
            with self.subTest(case=case['id']):
                result = self.custom(case['sender'], case['text'], case['received_at'])
                self.assertEqual(result['status_code'], case['expected_status'])
                self.assertEqual(result['payable_amount'], case['expected_payable'])

    def test_only_latest_corrected_version_is_active_even_when_rows_shuffled(self):
        self.db['emails'].append(dict(self.db['emails'][5], id='LATEST', received_at='16.11 14:30'))
        self.db['emails'].reverse()
        results = {r['id']:r for r in self.run_db()['items']}
        self.assertEqual(results['LATEST']['payable_amount'], 36000)
        for previous in ('В-03','В-06'):
            self.assertEqual(results[previous]['status_code'], 'DUPLICATE_OR_REPLACED')
            self.assertEqual(results[previous]['payable_amount'], 0)
        self.assertEqual(sum(r['payable_amount'] for r in results.values() if r['order_id']=='ЗП-03'), 36000)

    def test_correction_does_not_consume_receipt_twice(self):
        example = JURY_PRESETS[0]
        self.db['emails'].append(dict(id='FIRST', sender=example['sender'], text=example['text'], received_at='16.11 14:30'))
        self.db['emails'].append(dict(id='LATEST', sender=example['sender'], text=example['text'], received_at='16.11 15:30'))
        result = self.run_db()
        ready = [r for r in result['items'] if r['order_id']=='ЗП-08' and r['status_code']=='READY_TO_PAY']
        self.assertEqual({r['id'] for r in ready}, {'В-04','LATEST'})
        self.assertEqual(sum(r['payable_amount'] for r in ready), 57000)

    def test_new_corrected_number_cannot_bypass_order_limit(self):
        r = self.custom('«Этикетка-Норд», buh@etiketka-nord.example', 'Исправленный счёт 999 по ЗП-12: риббон 110 мм × 300 м, 50 рул. по 650 руб. Итого 32 500 руб.')
        self.assertEqual(r['status_code'], 'DUPLICATE_OR_REPLACED')
        self.assertEqual(r['payable_amount'], 0)

    def test_signed_price_replaces_old_erp_price(self):
        example = FIXTURES[4]
        r = self.custom(example['sender'], example['text'].replace('по 6 руб.', 'по 5 руб.').replace('60 000','50 000'))
        self.assertEqual(r['status_code'], 'PRICE_OR_QTY_UNAPPROVED')
        self.assertIn('5.5', r['primary_reason'])
        self.assertEqual(r['payable_amount'], 0)
        self.assertEqual(r['prevented_risk'], 0)

    def test_quantity_only_approval_does_not_authorize_other_price(self):
        r = self.custom('«Этикетка-Норд»', 'Исправленный счёт 117 по ЗП-12: риббон 110 мм × 300 м, 50 рул. по 700 руб. Итого 35 000 руб.')
        self.assertEqual(r['status_code'], 'PRICE_OR_QTY_UNAPPROVED')

    def test_approval_effective_date_uses_the_year_of_the_receipt(self):
        order = self.db["orders"]["ЗП-09"]
        order["last_acceptance_date"] = "13.11.2027"
        email = next(row for row in self.db["emails"] if row["id"] == "В-13")
        email["received_at"] = "16.11.2027 10:00"
        result = self.run_db()
        item = next(row for row in result["items"] if row["id"] == "В-13")
        self.assertEqual(item["status_code"], "READY_TO_PAY")
        self.assertEqual(item["payable_amount"], 67500)
        self.assertTrue(any("225 ₽/кг" in check["detail"] for check in item["rule_checks"]))

    def test_empty_order_sheet_does_not_import_sample_orders_into_the_book(self):
        sheets = {
            "Счета и письма": [[
                "В-01", "16.11 10:00", "«Пакетная линия»",
                "Счёт 901 по заказу ЗП-06: пакет 300 г, 5000 шт. по 3,00 руб. Итого 15 000 руб.",
            ]],
            "Заказы и приёмка": [],
            "Согласования": [],
            "Правила": [["П-1", "Поиск", "Найти заказ в выгрузке."]],
        }
        with patch("engine.read_xlsx_sheets", return_value=sheets):
            db = load_case_database("custom.xlsx", fallback_xlsx_path=DEFAULT_XLSX)
        self.assertEqual(db["orders"], {})
        item = analyze_all_emails(db)["items"][0]
        self.assertEqual(item["status_code"], "NEEDS_REVIEW")
        self.assertEqual(item["payable_amount"], 0)

    def test_receipt_can_cover_a_new_batch_after_actual_acceptance(self):
        self.db['orders']['ЗП-07']['accepted_qty'] = 12000
        case = FIXTURES[5]
        self.db['emails'].append(dict(id='NEW',sender=case['sender'],text=case['text'],received_at=case['received_at']))
        self.assertEqual(self.run_db()['items'][-1]['payable_amount'], 3000)

    def test_unknown_explicit_order_never_falls_back_to_similar_known_order(self):
        example = JURY_PRESETS[0]
        r = self.custom(example['sender'], example['text'].replace('ЗП-08','ЗП-99'))
        self.assertEqual(r['status_code'], 'NEEDS_REVIEW')
        self.assertEqual(r['order_id'], '—')

    def test_multiple_order_numbers_require_review_in_bulk(self):
        sample = JURY_PRESETS[0]
        text = sample["text"] + " Также обсуждали ЗП–07."
        self.db["emails"].append({
            "id": "В-90", "text": text, "sender": sample["sender"], "received_at": sample["received_at"],
        })
        item = self.run_db()["items"][-1]
        self.assertEqual((item["status_code"], item["payable_amount"]), ("NEEDS_REVIEW", 0))
        self.assertIn("несколько заказов", item["primary_reason"])

    def test_current_invoice_does_not_use_quoted_prices_or_orders(self):
        sample = JURY_PRESETS[0]
        old = "Счёт 52 по заказу ЗП-08: лента клейкая 48 мм × 66 м, 240 рул. по 97 руб. Итого 23 280 руб."
        for prefix in ("Старая версия из цитаты: ", "Цитата из письма: ", "> "):
            with self.subTest(prefix=prefix):
                item = self.custom(sample["sender"], sample["text"] + "\n" + prefix + old + " ЗП-07.", sample["received_at"])
                self.assertEqual((item["status_code"], item["payable_amount"]), ("READY_TO_PAY", 22800))
        ambiguous = self.custom(sample["sender"], sample["text"] + "\n" + old, sample["received_at"])
        self.assertEqual((ambiguous["status_code"], ambiguous["payable_amount"]), ("NEEDS_REVIEW", 0))
        self.assertIn("несколько товарных строк", ambiguous["primary_reason"])

    def test_microlitres_are_distinct_from_millilitres(self):
        self.db["orders"]["ЗП-80"] = {
            "order_id": "ЗП-80", "supplier": "«Лаборатория»", "supplier_clean": "лаборатория",
            "material": "Пипетка стеклянная 250 мкл", "unit": "шт", "buyer": "Закупщик",
            "ordered_qty": 30.0, "accepted_qty": 30.0, "order_price": 100.0,
            "approval_id": "", "last_acceptance_date": "15.11.2026",
        }
        self.db["emails"] = [
            {"id": f"В-{i}", "received_at": "16.11 12:00", "sender": "«Лаборатория»",
             "text": f"Счёт {i} по ЗП-80: Пипетка стеклянная {volume}, 1 шт. по 100 руб. Итого 100 руб."}
            for i, volume in enumerate(("250 мл", "0,25 мл"), 91)
        ]
        mismatch, equivalent = self.run_db()["items"]
        self.assertEqual(mismatch["status_code"], "NEEDS_REVIEW")
        self.assertIn("Несовпадение характеристик", mismatch["primary_reason"])
        self.assertEqual((equivalent["status_code"], equivalent["payable_amount"]), ("READY_TO_PAY", 100))

    def test_ambiguous_order_requires_review(self):
        self.db['orders']['ЗП-98'] = dict(self.db['orders']['ЗП-10'],order_id='ЗП-98')
        r = self.run_db()['items'][0]
        self.assertEqual(r['status_code'], 'NEEDS_REVIEW')

    def test_drafts_contain_current_facts(self):
        case = FIXTURES[9]
        r = self.custom(case['sender'],case['text'])
        body = r['actions'][0]['body']
        self.assertIn('125', body)
        self.assertIn('16.11 14:30', body)
        self.assertNotIn('ленты клейкой', body)
        self.assertNotIn('14.11', body)
        case = FIXTURES[5]
        r = self.custom(case['sender'],case['text'])
        self.assertNotIn('800 шт', r['next_step'])
        self.assertNotIn('СГ-03', r['actions'][0]['body'])

    def test_requisites_variants_need_manual_confirmation(self):
        case = FIXTURES[8]
        for phrase in ('Получатель платежа теперь ООО «Фактор».', 'Перечислите на р/с 40702810000000000555.', 'Оплатите по реквизитам нового финансового агента.'):
            with self.subTest(phrase=phrase):
                r = self.custom(case['sender'],case['text']+' '+phrase)
                self.assertEqual(r['status_code'], 'CRITICAL_REQUISITES')

    def test_zero_negative_and_missing_values_are_not_payable(self):
        case = FIXTURES[8]
        for text in (case['text'].replace('240 рул.','0 рул.').replace('22 800','0'),
                     case['text'].replace('240 рул.','-240 рул.'),
                     case['text'].replace('Итого 22 800 руб.',''),
                     'Счёт 999 по ЗП-08.'):
            with self.subTest(text=text):
                r = self.custom(case['sender'],text)
                self.assertEqual(r['status_code'], 'NEEDS_REVIEW')
                self.assertEqual(r['payable_amount'], 0)

    def test_same_dimensions_do_not_identify_another_material(self):
        r = self.custom('«Тверской поддон»', 'Исправленный счёт 91 по ЗП-10: кабель 1200х1000, 40 шт. по 1100 руб. Итого 44 000 руб.')
        self.assertEqual(r['status_code'], 'NEEDS_REVIEW')

    def test_material_spelling_variants_and_typos_are_recognized(self):
        r = self.custom(
            '«Плёнка-Ладога», sales@plenka-ladoga.example',
            'Исправленный счёт 48: плёнка стретч 17 мкм, 15 мешков по 20 кг, цена мешка 4200 руб. Итого 63 000 руб. Основание: ваш заказ от 05.11.',
            '16.11 16:20',
        )
        self.assertEqual(r['order_id'], 'ЗП-09')
        self.assertEqual(r['status_code'], 'READY_TO_PAY')
        self.assertEqual(r['payable_amount'], 63000)

        r_typo = self.custom(
            '«Этикетка-Норд», buh@etiketka-nord.example',
            'Исправленный счёт 117 по ЗП-12: рибон 110 мм × 300 м, 50 рул. по 650 руб. Итого 32 500 руб.',
            '16.11 16:25',
        )
        self.assertEqual(r_typo['status_code'], 'READY_TO_PAY')
        self.assertEqual(r_typo['payable_amount'], 32500)

    def test_typo_in_multiword_material_requires_matching_dimensions(self):
        preset = JURY_PRESETS[0]
        text = preset['text'].replace('клейкая', 'клеикая')
        result = self.custom(preset['sender'], text, preset['received_at'])
        self.assertEqual(result['status_code'], 'READY_TO_PAY')
        self.assertEqual(result['payable_amount'], 22800)
        self.assertTrue(any('«клеикая» → «клейкая»' in check['detail'] for check in result['rule_checks']))

        for size in ('50 мм × 66 м', '48 см × 66 м', '48 мм × 55 м'):
            with self.subTest(size=size):
                wrong = self.custom(preset['sender'], text.replace('48 мм × 66 м', size), preset['received_at'])
                self.assertEqual(wrong['status_code'], 'NEEDS_REVIEW')
                self.assertEqual(wrong['payable_amount'], 0)
                self.assertIn('Несовпадение габаритов', wrong['primary_reason'])

    def test_arbitrary_new_materials_in_custom_db(self):
        custom_db = copy.deepcopy(self.db)
        custom_db['orders']['ЗП-90'] = {
            'order_id': 'ЗП-90',
            'order_date': '15.11.2026',
            'supplier': '«Тара-Профи»',
            'supplier_clean': 'тара-профи',
            'buyer': 'Олег Смирнов',
            'material': 'Бочка пластиковая 200 л',
            'unit': 'шт',
            'ordered_qty': 10.0,
            'accepted_qty': 10.0,
            'last_acceptance_date': '16.11.2026',
            'order_price': 1500.0,
            'approval_id': '',
        }
        custom_db['emails'] = [
            {
                'id': 'В-01',
                'received_at': '16.11 12:00',
                'sender': '«Тара-Профи», info@taraprofi.example',
                'text': 'Счёт 501 по заказу ЗП-90: бочки пластиковые 200 л, 10 шт. по 1500 руб. Итого 15 000 руб.',
            },
            {
                'id': 'В-02',
                'received_at': '16.11 12:30',
                'sender': '«Тара-Профи», info@taraprofi.example',
                'text': 'Счёт 502 по заказу ЗП-90: бочка пластиковая 50 л, 10 шт. по 1500 руб. Итого 15 000 руб.',
            },
        ]
        res = analyze_all_emails(custom_db)
        self.assertEqual(res['items'][0]['status_code'], 'READY_TO_PAY')
        self.assertEqual(res['items'][0]['payable_amount'], 15000)
        self.assertEqual(res['items'][1]['status_code'], 'NEEDS_REVIEW')

        first = custom_db['emails'][0]
        correct_text = first['text'].replace('бочки пластиковые', 'бочка пластиковая')
        for material in ('бчока пластиковая', 'бочка пласиковая'):
            with self.subTest(material=material):
                first['text'] = correct_text.replace('бочка пластиковая', material)
                result = analyze_all_emails(custom_db)['items'][0]
                self.assertEqual(result['status_code'], 'READY_TO_PAY')
                self.assertTrue(any('Распознана опечатка' in check['detail'] for check in result['rule_checks']))

        first['text'] = correct_text.replace('пластиковая', 'металлическая')
        result = analyze_all_emails(custom_db)['items'][0]
        self.assertEqual(result['status_code'], 'NEEDS_REVIEW')

    def test_new_analysis_does_not_mutate_workbook_queue(self):
        self.custom(FIXTURES[8]['sender'], FIXTURES[8]['text'])
        self.assertEqual(len(load_case_database(DEFAULT_XLSX)['emails']), 25)

    def test_ready_results_include_mandatory_checks_and_pending_treasury(self):
        for r in self.run_db()['items']:
            if r['status_code'] != 'READY_TO_PAY':
                continue
            self.assertEqual(set(r['triggered_rules']), {f'П-{i}' for i in range(1,10)})
            self.assertFalse(any(c['status']=='error' for c in r['rule_checks']))
            self.assertEqual(r['rule_checks'][-1]['status'],'warn')

    def test_custom_xlsx_with_sparse_cells_and_fallback_orders(self):
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, 'w') as z:
            z.writestr('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>')
            z.writestr('_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
            z.writestr('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Письма" sheetId="1" r:id="rId1"/></sheets></workbook>')
            z.writestr('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
            z.writestr(
                'xl/worksheets/sheet1.xml',
                '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
                '<row r="1"><c r="A1" t="inlineStr"><is><t>№</t></is></c><c r="B1" t="inlineStr"><is><t>Получено</t></is></c><c r="C1" t="inlineStr"><is><t>Отправитель</t></is></c><c r="D1" t="inlineStr"><is><t>Текст письма</t></is></c></row>'
                '<row r="2"><c r="B2" t="inlineStr"><is><t>16.11 10:00</t></is></c><c r="C2" t="inlineStr"><is><t>«Пакетная линия»</t></is></c><c r="D2" t="inlineStr"><is><t>Счёт 901 по заказу ЗП-06: пакет 300 г, 5000 шт. по 3,00 руб. Итого 15 000 руб.</t></is></c></row>'
                '</sheetData></worksheet>'
            )
        buf.seek(0)
        db = load_case_database(buf, fallback_xlsx_path=DEFAULT_XLSX)
        self.assertEqual(len(db['emails']), 1)
        self.assertEqual(db['emails'][0]['id'], 'В-01')
        self.assertEqual(db['emails'][0]['received_at'], '16.11 10:00')
        self.assertEqual(len(db['orders']), 14)
        res = analyze_all_emails(db)
        self.assertEqual(res['items'][0]['status_code'], 'READY_TO_PAY')
        self.assertEqual(res['items'][0]['payable_amount'], 15000)
