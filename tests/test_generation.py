import sys
import unittest
from types import SimpleNamespace
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import bot


class DocumentGenerationTests(unittest.TestCase):
    def test_import_docx(self):
        with TemporaryDirectory() as td:
            out = Path(td) / "import.docx"
            data = {
                "org": "ООО «Тест»",
                "date": "08.12.2026",
                "gate": "7.2",
                "purpose": "оборудования для пекарни",
                "responsible": "Поварова Т.В.",
            }
            bot.make_move_docx(
                "import", data, ["Нож хлебный — 1 шт.", "Противень — 2 шт."], out
            )
            self.assertTrue(out.exists())
            doc = bot.Document(str(out))
            text = "\\n".join(p.text for p in doc.paragraphs)
            self.assertIn("ввоз", text)
            self.assertIn("08.12.2026", text)
            self.assertIn("Нож хлебный", text)
            self.assertIn("Противень", text)
            self.assertLess(text.index("Нож хлебный"), text.index("Противень"))

    def test_export_docx(self):
        with TemporaryDirectory() as td:
            out = Path(td) / "export.docx"
            data = {
                "org": "ООО «Тест»",
                "date": "08.12.2026",
                "gate": "7.2",
                "purpose": "оборудования",
                "responsible": "Поварова Т.В.",
            }
            bot.make_move_docx("export", data, ["Тестовый предмет — 1 шт."], out)
            doc = bot.Document(str(out))
            self.assertIn("вывоз", "\\n".join(p.text for p in doc.paragraphs))

    def test_accreditation_xlsx(self):
        with TemporaryDirectory() as td:
            out = Path(td) / "acc.xlsx"
            person = {
                "Фамилия (на рус.)": "Иванов",
                "Фамилия (на англ.)": "Ivanov",
                "Имя (на рус.)": "Иван",
                "Имя (на англ.)": "Ivan",
                "Отчество (на рус.)": "-",
                "Дата рождения": "01.02.1990",
                "Серия паспорта": "0012",
                "Номер паспорта": "000123",
                "Название организации": "ООО Тест",
                "Должность": "Пекарь",
                "Ответственное лицо от Дирекции": "Петров П.П.",
                "Дата проведения работ": "08.12.2026",
                "Павильон проведения работ": "7 Гастроряды",
                "ФИО, телефон ответственного, получающего браслеты": "Иванов И.И., +79990000000",
            }
            bot.make_accreditation_xlsx([person, person], out)
            from openpyxl import load_workbook

            ws = load_workbook(out, data_only=True).active
            self.assertEqual(ws.max_column, 14)
            self.assertEqual(ws["A2"].value, "Иванов")
            self.assertEqual(str(ws["G2"].value), "0012")
            self.assertEqual(str(ws["H2"].value), "000123")
            self.assertEqual(ws["A3"].value, "Иванов")
            self.assertNotEqual(ws["A2"].value, "Арутюнян")

    def test_invalid_date(self):
        with self.assertRaises(ValueError):
            bot.parse_date("31.02.2026")

    def test_employee_translation_and_common_fields(self):
        person = {
            "Фамилия (на рус.)": "Иванов",
            "Имя (на рус.)": "Иван",
            "Дата рождения": "01.02.1990",
            "Серия паспорта": "0012",
            "Номер паспорта": "000123",
            "Должность": "Пекарь",
        }
        person["Фамилия (на англ.)"] = bot.transliterate_russian(
            person["Фамилия (на рус.)"]
        )
        person["Имя (на англ.)"] = bot.transliterate_russian(person["Имя (на рус.)"])
        person["Дата проведения работ"] = "04.12.2026"
        person["Ответственное лицо от Дирекции"] = "Поварова Т.В."
        self.assertEqual(person["Фамилия (на англ.)"], "Ivanov")
        self.assertEqual(person["Имя (на англ.)"], "Ivan")
        self.assertEqual(person["Дата проведения работ"], "04.12.2026")

    def test_employee_database_import_and_roles(self):
        database = bot.import_employee_examples()
        self.assertIsInstance(database, dict)

    def test_sent_document_is_deleted(self):
        async def run():
            with TemporaryDirectory() as td:
                path = Path(td) / "ready.docx"
                path.write_bytes(b"test")

                class ReplyMessage:
                    async def reply_document(self, **kwargs):
                        return SimpleNamespace(filename=kwargs["filename"])

                await bot.send_document_with_retry(
                    ReplyMessage(), path, "Готово"
                )
                self.assertFalse(path.exists())

        import asyncio

        asyncio.run(run())


if __name__ == "__main__":
    unittest.main()
