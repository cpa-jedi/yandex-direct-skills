import pathlib
import sys
import tempfile
import unittest

ROOT = pathlib.Path(__file__).parent.parent
SKILLS = ROOT / "skills"
sys.path.insert(0, str(SKILLS / "direct-epk-audit/scripts"))
import epk_audit as e  # noqa: E402

TESTS = ROOT / "tests"


class Audit(unittest.TestCase):
    def test_campaign_file(self):
        rows, minus, camp_id = e.read_campaign(str(TESTS / "campaign.csv"))
        self.assertEqual((minus, camp_id), (["бесплатно", "окна цена"], "111"))
        text = "\n".join(e.audit_campaign(rows, minus))
        self.assertIn("Групп: 2, фраз: 4, объявлений: 2, ещё остановлено: 0.", text)
        for line in ("| Балконы | остекление балкона | балкон | группа |",
                     "| Балконы | окна пластиковые купить | окно | группа |",
                     "| Пластиковые | пластиковые окна цена | окна цена | кампания |",
                     "| Балконы, Пластиковые |", "| Казань | 1 | Пластиковые |",
                     "| Нет быстрых ссылок | 1 | 2 |", "| В ссылке нет utm-меток | 1 | 2 |"):
            self.assertIn(line, text)
        self.assertNotIn("| бесплатно |", text)

    def test_report(self):
        text = "\n".join(e.audit_report(str(TESTS / "report.csv")))
        self.assertIn("Расход во всём отчёте: 4 000.", text)
        self.assertIn("| Сопутствующие запросы | 500 | 12% | 5 | 0 |", text)
        self.assertIn("| Целевые запросы | 1 000 | 25% | 10 | 2 |", text)
        self.assertIn("| Сети | 2 000 | 50% | 20 | 0 |", text)
        self.assertIn("Не проверено: добавьте в отчёт «Регион».", text)

    def test_report_is_limited_to_the_campaign(self):
        with tempfile.TemporaryDirectory() as d:
            p = pathlib.Path(d, "r.csv")
            p.write_text("№ Кампании;Название кампании;Тип площадки;Клики;Расход\n"
                         "111;А;Поиск;1;100\n222;Б;Поиск;1;900\n", "utf-8")
            self.assertIn("Расход кампании 111: 100.", "\n".join(e.audit_report(str(p), "111")))

    def test_length_columns_and_stopped_items(self):
        def row(ad, ad_status, phrase, status):
            return f"1;Г;{phrase};{ad};4;4;Окна;;Текст;;https://example.com;{ad_status};{status}\n"
        with tempfile.TemporaryDirectory() as d:
            p = pathlib.Path(d, "c.csv")
            p.write_text(
                "№ заказа:;111\nМинус-фразы на кампанию:;-цена\n"
                "ID группы;Название группы;Фраза (с минус-словами);ID объявления;Длина;;Комбинаторика;;;;"
                "Ссылка;Статус объявления;Статус фразы\n"
                ";;;;заголовок 1;текст;Заголовок 1;Заголовок 2;Текст 1;Текст 2;;;\n"
                + row(1, "Активно", "купить окна", "Активная")
                + row(2, "Остановлено", "окна цена", "Приостановлена"), "utf-8")
            text = "\n".join(e.audit_campaign(*e.read_campaign(str(p))[:2]))
        self.assertIn("фраз: 1, объявлений: 1, ещё остановлено: 1.", text)
        self.assertIn("| Один текст | 1 | 1 |", text)
        self.assertNotIn("| цена |", text)

    def test_specialist_is_not_the_service(self):
        self.assertNotEqual(e.base("стоматолог"), e.base("стоматология"))
        self.assertEqual(e.base("стоматологии"), e.base("стоматологию"))

    def test_history(self):
        text = "\n".join(e.audit_history(str(TESTS / "history.csv")))
        self.assertIn("| логин Yandex | Стратегия | 1 |", text)
        self.assertIn("| рекомендация Яндекса | Недельный бюджет | 1 |", text)
        self.assertNotIn("Ставка", text)

    def test_shared_module_is_the_same(self):
        a, b = (p.read_bytes() for p in sorted(SKILLS.glob("*/scripts/direct_files.py")))
        self.assertEqual(a, b)


if __name__ == "__main__":
    unittest.main()
