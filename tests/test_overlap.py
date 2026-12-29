import pathlib
import sys
import tempfile
import unittest
import zipfile

ROOT = pathlib.Path(__file__).parent.parent
sys.path.insert(0, str(ROOT / "skills/direct-autotargeting-overlap/scripts"))
import overlap as o  # noqa: E402

SAMPLE = ROOT / "tests/sample.csv"


def fits(phrase, query):
    words = o.words(query)
    return o.Phrase(phrase).matches(words, [o.base(w) for w in words])


class Overlap(unittest.TestCase):
    def test_sample_has_known_answer(self):
        camps, skipped = o.analyse(o.load(str(SAMPLE)))
        c = camps["111"]
        self.assertEqual(c["sum"]["other"], [40.0, 8000.0])
        self.assertEqual(c["sum"]["own"], [10.0, 1000.0])
        self.assertEqual(c["sum"]["none"], [5.0, 500.5])
        self.assertEqual(dict(c["pairs"]), {("2", "1"): [40.0, 8000.0]})
        self.assertEqual(skipped, 777.0)
        text = o.report(camps, skipped, 10)
        self.assertIn("| **Перехват: фраза в другой группе** | 40 | 8 000 | 64% | 200 |", text)
        self.assertIn("дороже клика по фразам. Разница на всём объёме перехвата: 4 000", text)

    def test_operators(self):
        self.assertTrue(fits("окна цена -бесплатно", "цены на окна"))
        self.assertFalse(fits("окна цена -бесплатно", "окна цена бесплатно"))
        self.assertFalse(fits('"окна цена"', "окна цена москва"))
        self.assertFalse(fits("!окна цена", "окно цена"))
        self.assertTrue(fits("[из москвы в казань]", "билет из москвы в казань"))
        self.assertFalse(fits("[из москвы в казань]", "билет из казань в москвы"))

    def test_api_tsv_and_xlsx(self):
        with tempfile.TemporaryDirectory() as d:
            tsv = pathlib.Path(d, "api.tsv")
            tsv.write_text(
                '"Отчёт"\nCampaignId\tCampaignName\tAdGroupId\tAdGroupName\tCriterionType\tCriterion\tQuery\tClicks\tCost\n'
                "1\tA\t1\tG1\tKEYWORD\tкупить окна\tкупить окна\t1\t10.5\n"
                "1\tA\t2\tG2\tAUTOTARGETING\t---autotargeting\tкупить окна\t2\t30\nTotal rows: 2\n", "utf-8")
            c = o.analyse(o.load(str(tsv)))[0]["1"]
            self.assertEqual(c["sum"]["other"], [2.0, 30.0])
            rows = [r.split(";") for r in SAMPLE.read_text("utf-8").splitlines()]
            xml = "".join("<row>" + "".join(
                f'<c t="inlineStr"><is><t>{v}</t></is></c>' for v in r) + "</row>" for r in rows)
            xlsx = pathlib.Path(d, "r.xlsx")
            with zipfile.ZipFile(xlsx, "w") as z:
                z.writestr("xl/worksheets/sheet1.xml", '<worksheet xmlns="http://schemas.openxmlformats.org/'
                           f'spreadsheetml/2006/main"><sheetData>{xml}</sheetData></worksheet>')
            c = o.analyse(o.load(str(xlsx)))[0]["111"]
            self.assertEqual(c["sum"]["other"], [40.0, 8000.0])

    def test_phrases_from_campaign_file(self):
        with tempfile.TemporaryDirectory() as d:
            camp, rep = pathlib.Path(d, "c.csv"), pathlib.Path(d, "r.csv")
            camp.write_text("№ заказа:;111\nID группы;Название группы;Фраза (с минус-словами);Минус-фразы на группу\n"
                            "1;Окна;пластиковые окна;-ремонт\n2;Балконы;остекление балкона;\n", "utf-8")
            rep.write_text("№ Кампании;№ Группы;Тип условия показа;Поисковый запрос;Клики;Расход\n"
                           "111;2;Автотаргетинг;пластиковые окна цена;3;300\n"
                           "111;2;Автотаргетинг;ремонт пластиковых окон;2;200\n"
                           "111;1;Фраза;окна пластиковые;5;500\n"
                           "222;9;Автотаргетинг;пластиковые окна;9;900\n", "utf-8")
            files = [o.read_campaign(str(camp))]
            camps, _ = o.analyse(o.load(str(rep), False), files)
        self.assertEqual(list(camps), ["111"])  # кампании без файла не считаем
        self.assertEqual(camps["111"]["sum"]["other"], [3.0, 300.0])
        self.assertEqual(camps["111"]["sum"]["none"], [2.0, 200.0])  # закрыто минус-фразой группы

    def test_missing_column_is_explained(self):
        with tempfile.TemporaryDirectory() as d:
            bad = pathlib.Path(d, "bad.csv")
            bad.write_text("Поисковый запрос;Клики;Расход\nокна;1;2\n", "utf-8")
            with self.assertRaises(SystemExit) as e:
                o.load(str(bad))
            self.assertIn("не хватает столбцов", str(e.exception))


if __name__ == "__main__":
    unittest.main()
