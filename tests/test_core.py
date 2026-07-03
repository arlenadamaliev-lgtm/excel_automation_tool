import unittest
from pathlib import Path

import pandas as pd  # type: ignore
from openpyxl import Workbook  # type: ignore

from core.analyzer import calculate_revenue, get_best_managers, get_top_products
from core.cleaner import parse_numeric, remove_full_duplicates, validate_row
from core.loader import get_active_sheet, load_workbook, parse_sheet_to_rows
from core.writer import (
    init_workbook,
    save_workbook,
    write_analysis_sheet,
    write_main_sheet,
    write_trash_sheet,
)

EXPECTED_COLUMNS = [
    "Товар",
    "Менеджер",
    "Количество",
    "Цена",
    "Дата",
    "Скидка",
    "Филиал",
    "Маржа",
]


class TestParseSheetToRows(unittest.TestCase):
    """Тесты для parse_sheet_to_rows."""

    @classmethod
    def setUpClass(cls):
        """Создаёт временный Excel-файл с тестовыми данными."""
        cls.test_dir = Path(__file__).parent
        cls.test_file = cls.test_dir / "test_sample.xlsx"

        wb = Workbook()
        ws = wb.active

        headers = [
            "Товар",
            "Менеджер",
            "Количество",
            "Цена",
            "Дата",
            "Скидка",
            "Филиал",
            "Маржа",
        ]
        for col_idx, header in enumerate(headers, start=1):
            ws.cell(row=1, column=col_idx, value=header)

        data = [
            ["Ноутбук", "Анна", 5, 1200, "2025-01-10", 10, "Центральный", 300],
            ["Мышь", "Иван", 20, 25, "2025-01-11", 0, "Северный", 8],
            ["Монитор", None, 3, 800, "2025-01-12", 5, "Южный", 200],
            [None, "Пётр", 12, 50, "2025-01-13", 0, "Центральный", 15],
            ["Наушники", "Лилия", "сто", 120, "2025-01-14", 15, "Северный", 40],
        ]

        for row_idx, row_data in enumerate(data, start=2):
            for col_idx, value in enumerate(row_data, start=1):
                ws.cell(row=row_idx, column=col_idx, value=value)

        wb.save(cls.test_file)

    @classmethod
    def tearDownClass(cls):
        """Удаляет временный файл после всех тестов."""
        if cls.test_file.exists():
            cls.test_file.unlink()

    def setUp(self):
        """Загружает файл перед каждым тестом."""
        self.wb = load_workbook(str(self.test_file))
        self.sheet = get_active_sheet(self.wb)

    def test_returns_correct_number_of_rows(self):
        """Должен вернуть 5 строк данных."""
        rows, _ = parse_sheet_to_rows(self.sheet, EXPECTED_COLUMNS)
        self.assertEqual(len(rows), 5)

    def test_header_detection(self):
        """Заголовки должны корректно определиться."""
        rows, _ = parse_sheet_to_rows(self.sheet, EXPECTED_COLUMNS)
        self.assertEqual(rows[0]["Товар"], "Ноутбук")
        self.assertEqual(rows[0]["Менеджер"], "Анна")
        self.assertEqual(rows[0]["Количество"], 5)

    def test_preserves_row_numbers(self):
        """У каждой строки должен быть _row_number."""
        rows, _ = parse_sheet_to_rows(self.sheet, EXPECTED_COLUMNS)
        self.assertEqual(rows[0]["_row_number"], 2)
        self.assertEqual(rows[4]["_row_number"], 6)

    def test_no_column_trash_for_clean_file(self):
        """Для файла без лишних колонок column_trash должен быть пуст."""
        _, column_trash = parse_sheet_to_rows(self.sheet, EXPECTED_COLUMNS)
        self.assertEqual(column_trash, [])

    def test_nonexistent_header_raises_error(self):
        """Файл без заголовка 'Товар' должен вызвать ValueError."""
        wb = Workbook()
        ws = wb.active
        ws.cell(row=1, column=1, value="Левый заголовок")
        ws.cell(row=2, column=1, value="Данные")

        temp_path = self.test_dir / "bad_header.xlsx"
        wb.save(temp_path)

        wb2 = load_workbook(str(temp_path))
        sheet2 = get_active_sheet(wb2)

        with self.assertRaises(ValueError):
            parse_sheet_to_rows(sheet2, EXPECTED_COLUMNS)

        temp_path.unlink()


EXPECTED_COLUMNS = [
    "Товар",
    "Менеджер",
    "Количество",
    "Цена",
    "Дата",
    "Скидка",
    "Филиал",
    "Маржа",
]


class TestParseNumeric(unittest.TestCase):
    """Тесты для parse_numeric."""

    def test_int_string(self):
        self.assertEqual(parse_numeric("100"), 100)

    def test_float_string(self):
        self.assertEqual(parse_numeric("12.5"), 12.5)

    def test_int_value(self):
        self.assertEqual(parse_numeric(42), 42)

    def test_float_value(self):
        self.assertEqual(parse_numeric(3.14), 3.14)

    def test_none(self):
        self.assertIsNone(parse_numeric(None))

    def test_empty_string(self):
        self.assertIsNone(parse_numeric(""))

    def test_whitespace_string(self):
        self.assertIsNone(parse_numeric("   "))

    def test_text_string(self):
        self.assertIsNone(parse_numeric("сто"))


class TestValidateRow(unittest.TestCase):
    """Тесты для validate_row."""

    def _make_row(self, **overrides):
        """Создаёт тестовую строку с полными данными. Переопределения через kwargs."""
        row = {
            "Товар": "Ноутбук",
            "Менеджер": "Анна",
            "Количество": 5,
            "Цена": 1200,
            "Дата": "2025-01-10",
            "Скидка": 10,
            "Филиал": "Центральный",
            "Маржа": 300,
            "_row_number": 2,
        }
        row.update(overrides)
        return row

    def test_valid_row_passes(self):
        """Полностью валидная строка должна вернуть очищенную строку и пустой trash."""
        row = self._make_row()
        cleaned, trash = validate_row(row, row["_row_number"], EXPECTED_COLUMNS)
        self.assertIsNotNone(cleaned)
        self.assertEqual(cleaned["Товар"], "Ноутбук")
        self.assertEqual(trash, [])

    def test_empty_critical_column_returns_none(self):
        """Пустая критичная колонка (Товар) — строка удаляется."""
        row = self._make_row(Товар=None)
        cleaned, trash = validate_row(row, row["_row_number"], EXPECTED_COLUMNS)
        self.assertIsNone(cleaned)
        self.assertEqual(len(trash), 1)
        self.assertIn("Пустая критичная колонка", trash[0]["issue"])

    def test_empty_manager_is_non_critical(self):
        """Пустой Менеджер — строка остаётся, попадает в trash."""
        row = self._make_row(Менеджер=None)
        cleaned, trash = validate_row(row, row["_row_number"], EXPECTED_COLUMNS)
        self.assertIsNotNone(cleaned)
        self.assertEqual(len(trash), 1)
        self.assertIn("Пустой Менеджер", trash[0]["issue"])

    def test_empty_discount_replaced_with_zero(self):
        """Пустая Скидка — заменяется на 0, попадает в trash."""
        row = self._make_row(Скидка=None)
        cleaned, trash = validate_row(row, row["_row_number"], EXPECTED_COLUMNS)
        self.assertIsNotNone(cleaned)
        self.assertEqual(cleaned["Скидка"], 0)
        self.assertEqual(len(trash), 1)
        self.assertIn("Пустая Скидка", trash[0]["issue"])

    def test_empty_margin_is_ok(self):
        """Пустая Маржа — оставляется как есть, без trash."""
        row = self._make_row(Маржа=None)
        cleaned, trash = validate_row(row, row["_row_number"], EXPECTED_COLUMNS)
        self.assertIsNotNone(cleaned)
        self.assertIsNone(cleaned["Маржа"])
        self.assertEqual(trash, [])

    def test_broken_numeric_value_returns_none(self):
        """Битое число в Количестве — строка удаляется."""
        row = self._make_row(Количество="сто")
        cleaned, trash = validate_row(row, row["_row_number"], EXPECTED_COLUMNS)
        self.assertIsNone(cleaned)
        self.assertEqual(len(trash), 1)
        self.assertIn("Нечисловое значение", trash[0]["issue"])

    def test_numeric_string_converts_to_int(self):
        """Строка '100' в Количестве должна стать int 100."""
        row = self._make_row(Количество="100")
        cleaned, trash = validate_row(row, row["_row_number"], EXPECTED_COLUMNS)
        self.assertIsNotNone(cleaned)
        self.assertEqual(cleaned["Количество"], 100)
        self.assertEqual(trash, [])


class TestRemoveFullDuplicates(unittest.TestCase):
    """Тесты для remove_full_duplicates."""

    def test_no_duplicates(self):
        """Если дубликатов нет — DataFrame не меняется."""
        df = pd.DataFrame(
            [
                {"Товар": "Ноутбук", "Менеджер": "Анна", "Количество": 5},
                {"Товар": "Мышь", "Менеджер": "Иван", "Количество": 20},
            ]
        )
        result, trash = remove_full_duplicates(df, ["Товар", "Менеджер", "Количество"])
        self.assertEqual(len(result), 2)
        self.assertEqual(trash, [])

    def test_duplicates_removed(self):
        """Полный дубликат должен удаляться."""
        df = pd.DataFrame(
            [
                {"Товар": "Ноутбук", "Менеджер": "Анна", "Количество": 5},
                {"Товар": "Мышь", "Менеджер": "Иван", "Количество": 20},
                {"Товар": "Ноутбук", "Менеджер": "Анна", "Количество": 5},
            ]
        )
        result, trash = remove_full_duplicates(df, ["Товар", "Менеджер", "Количество"])
        self.assertEqual(len(result), 2)
        self.assertEqual(len(trash), 1)
        self.assertIn("Полный дубликат", trash[0]["issue"])

    def test_partial_match_not_removed(self):
        """Частичное совпадение (разный Менеджер) — не дубликат."""
        df = pd.DataFrame(
            [
                {"Товар": "Ноутбук", "Менеджер": "Анна", "Количество": 5},
                {"Товар": "Ноутбук", "Менеджер": "Иван", "Количество": 5},
            ]
        )
        result, trash = remove_full_duplicates(df, ["Товар", "Менеджер", "Количество"])
        self.assertEqual(len(result), 2)
        self.assertEqual(trash, [])


class TestCalculateRevenue(unittest.TestCase):
    """Тесты для calculate_revenue."""

    def setUp(self):
        self.df = pd.DataFrame(
            [
                {
                    "Товар": "Ноутбук",
                    "Менеджер": "Анна",
                    "Количество": 5,
                    "Цена": 1200,
                    "Дата": "2025-01-10",
                    "Скидка": 10,
                    "Филиал": "Центральный",
                    "Маржа": 300,
                },
                {
                    "Товар": "Мышь",
                    "Менеджер": "Иван",
                    "Количество": 20,
                    "Цена": 25,
                    "Дата": "2025-01-11",
                    "Скидка": 0,
                    "Филиал": "Северный",
                    "Маржа": 8,
                },
            ]
        )

    def test_adds_revenue_column(self):
        """Должна появиться колонка 'Выручка'."""
        result = calculate_revenue(self.df)
        self.assertIn("Выручка", result.columns)

    def test_adds_profit_column(self):
        """Должна появиться колонка 'Прибыль'."""
        result = calculate_revenue(self.df)
        self.assertIn("Прибыль", result.columns)

    def test_revenue_calculation_with_discount(self):
        """Выручка = Количество * Цена * (1 - Скидка/100)."""
        result = calculate_revenue(self.df)
        # 5 * 1200 * (1 - 10/100) = 5 * 1200 * 0.9 = 5400
        self.assertEqual(result.loc[0, "Выручка"], 5400.0)

    def test_revenue_calculation_without_discount(self):
        """Выручка без скидки = Количество * Цена."""
        result = calculate_revenue(self.df)
        # 20 * 25 * (1 - 0/100) = 500
        self.assertEqual(result.loc[1, "Выручка"], 500.0)

    def test_profit_calculation(self):
        """Прибыль = Количество * Маржа."""
        result = calculate_revenue(self.df)
        # 5 * 300 = 1500
        self.assertEqual(result.loc[0, "Прибыль"], 1500.0)

    def test_profit_with_none_margin(self):
        """Если Маржа None — Прибыль должна быть NaN."""
        df = self.df.copy()
        df.loc[0, "Маржа"] = None
        result = calculate_revenue(df)
        self.assertTrue(pd.isna(result.loc[0, "Прибыль"]))

    def test_original_columns_preserved(self):
        """Исходные колонки не должны пропасть."""
        result = calculate_revenue(self.df)
        for col in self.df.columns:
            self.assertIn(col, result.columns)


class TestGetTopProducts(unittest.TestCase):
    """Тесты для get_top_products."""

    def setUp(self):
        self.df = pd.DataFrame(
            [
                {
                    "Товар": "Ноутбук",
                    "Менеджер": "Анна",
                    "Количество": 5,
                    "Цена": 1200,
                    "Дата": "2025-01-10",
                    "Скидка": 10,
                    "Филиал": "Центральный",
                    "Маржа": 300,
                    "Выручка": 5400,
                    "Прибыль": 1500,
                },
                {
                    "Товар": "Мышь",
                    "Менеджер": "Иван",
                    "Количество": 20,
                    "Цена": 25,
                    "Дата": "2025-01-11",
                    "Скидка": 0,
                    "Филиал": "Северный",
                    "Маржа": 8,
                    "Выручка": 500,
                    "Прибыль": 160,
                },
                {
                    "Товар": "Ноутбук",
                    "Менеджер": "Ольга",
                    "Количество": 2,
                    "Цена": 1200,
                    "Дата": "2025-01-12",
                    "Скидка": 5,
                    "Филиал": "Южный",
                    "Маржа": 300,
                    "Выручка": 2280,
                    "Прибыль": 600,
                },
            ]
        )

    def test_returns_top_product(self):
        """Товар с наибольшей выручкой должен быть первым."""
        result = get_top_products(self.df, top_n=1)
        self.assertEqual(len(result), 1)
        self.assertEqual(result.loc[0, "Товар"], "Ноутбук")

    def test_sums_revenue_correctly(self):
        """Выручка по Ноутбуку: 5400 + 2280 = 7680."""
        result = get_top_products(self.df, top_n=2)
        notebook_row = result[result["Товар"] == "Ноутбук"]
        self.assertEqual(notebook_row["Выручка"].values[0], 7680.0)

    def test_sums_quantity_correctly(self):
        """Количество по Ноутбуку: 5 + 2 = 7."""
        result = get_top_products(self.df, top_n=2)
        notebook_row = result[result["Товар"] == "Ноутбук"]
        self.assertEqual(notebook_row["Количество"].values[0], 7)


class TestGetBestManagers(unittest.TestCase):
    """Тесты для get_best_managers."""

    def setUp(self):
        self.df = pd.DataFrame(
            [
                {
                    "Товар": "Ноутбук",
                    "Менеджер": "Анна",
                    "Количество": 5,
                    "Цена": 1200,
                    "Дата": "2025-01-10",
                    "Скидка": 10,
                    "Филиал": "Центральный",
                    "Маржа": 300,
                    "Выручка": 5400,
                    "Прибыль": 1500,
                },
                {
                    "Товар": "Мышь",
                    "Менеджер": "Иван",
                    "Количество": 20,
                    "Цена": 25,
                    "Дата": "2025-01-11",
                    "Скидка": 0,
                    "Филиал": "Северный",
                    "Маржа": 8,
                    "Выручка": 500,
                    "Прибыль": 160,
                },
                {
                    "Товар": "Монитор",
                    "Менеджер": "Анна",
                    "Количество": 3,
                    "Цена": 800,
                    "Дата": "2025-01-12",
                    "Скидка": 5,
                    "Филиал": "Южный",
                    "Маржа": 200,
                    "Выручка": 2280,
                    "Прибыль": 600,
                },
            ]
        )

    def test_returns_best_manager(self):
        """Менеджер с наибольшей выручкой должен быть первым."""
        result = get_best_managers(self.df, top_n=1)
        self.assertEqual(len(result), 1)
        self.assertEqual(result.loc[0, "Менеджер"], "Анна")

    def test_sums_revenue_by_manager(self):
        """Выручка Анны: 5400 + 2280 = 7680."""
        result = get_best_managers(self.df, top_n=2)
        anna_row = result[result["Менеджер"] == "Анна"]
        self.assertEqual(anna_row["Выручка"].values[0], 7680.0)

    def test_counts_sales_correctly(self):
        """У Анны 2 продажи."""
        result = get_best_managers(self.df, top_n=2)
        anna_row = result[result["Менеджер"] == "Анна"]
        self.assertEqual(anna_row["Количество_продаж"].values[0], 2)

    def test_handles_none_manager(self):
        """Пустой менеджер должен замениться на 'Без менеджера'."""
        df = self.df.copy()
        df.loc[0, "Менеджер"] = None
        result = get_best_managers(df, top_n=3)
        managers = result["Менеджер"].tolist()
        self.assertIn("Без менеджера", managers)


class TestWriter(unittest.TestCase):
    """Тесты для writer."""

    def setUp(self):
        self.wb = init_workbook()
        self.df = pd.DataFrame(
            [
                {
                    "Товар": "Ноутбук",
                    "Менеджер": "Анна",
                    "Количество": 5,
                    "Дата": pd.Timestamp("2025-01-10"),
                    "Выручка": 5400.0,
                },
                {
                    "Товар": "Мышь",
                    "Менеджер": "Иван",
                    "Количество": 20,
                    "Дата": pd.Timestamp("2025-01-11"),
                    "Выручка": 500.0,
                },
            ]
        )
        self.trash_list = [
            {"coord": "A5", "value": None, "issue": "Пустая критичная колонка: Товар"},
            {
                "coord": "C7",
                "value": "сто",
                "issue": "Нечисловое значение в колонке: Количество",
            },
        ]

    def test_init_workbook_returns_workbook(self):
        """init_workbook должен вернуть объект Workbook."""
        self.assertIsInstance(self.wb, Workbook)

    def test_init_workbook_has_one_sheet(self):
        """В новой книге один дефолтный лист."""
        self.assertEqual(len(self.wb.sheetnames), 1)

    def test_write_main_sheet_renames_default_sheet(self):
        """Первый лист должен переименоваться в 'Данные'."""
        write_main_sheet(self.wb, self.df, sheet_name="Данные")
        self.assertIn("Данные", self.wb.sheetnames)

    def test_write_main_sheet_writes_headers(self):
        """Заголовки должны быть в первой строке."""
        write_main_sheet(self.wb, self.df, sheet_name="Данные")
        ws = self.wb["Данные"]
        self.assertEqual(ws.cell(row=1, column=1).value, "Товар")
        self.assertEqual(ws.cell(row=1, column=2).value, "Менеджер")

    def test_write_main_sheet_headers_are_bold(self):
        """Заголовки должны быть жирными."""
        write_main_sheet(self.wb, self.df, sheet_name="Данные")
        ws = self.wb["Данные"]
        self.assertTrue(ws.cell(row=1, column=1).font.bold)

    def test_write_main_sheet_writes_data(self):
        """Данные должны начинаться со второй строки."""
        write_main_sheet(self.wb, self.df, sheet_name="Данные")
        ws = self.wb["Данные"]
        self.assertEqual(ws.cell(row=2, column=1).value, "Ноутбук")
        self.assertEqual(ws.cell(row=3, column=1).value, "Мышь")

    def test_write_analysis_sheet_creates_new_sheet(self):
        """Должен создаться новый лист с указанным именем."""
        write_analysis_sheet(self.wb, self.df, sheet_name="Топ товаров")
        self.assertIn("Топ товаров", self.wb.sheetnames)

    def test_write_analysis_sheet_writes_data(self):
        """Данные должны записаться на новый лист."""
        write_analysis_sheet(self.wb, self.df, sheet_name="Топ товаров")
        ws = self.wb["Топ товаров"]
        self.assertEqual(ws.cell(row=2, column=1).value, "Ноутбук")

    def test_write_trash_sheet_creates_sheet(self):
        """Должен создаться лист 'Trash'."""
        write_trash_sheet(self.wb, self.trash_list, sheet_name="Trash")
        self.assertIn("Trash", self.wb.sheetnames)

    def test_write_trash_sheet_has_correct_headers(self):
        """Заголовки Trash: Координата, Значение, Проблема."""
        write_trash_sheet(self.wb, self.trash_list, sheet_name="Trash")
        ws = self.wb["Trash"]
        self.assertEqual(ws.cell(row=1, column=1).value, "Координата")
        self.assertEqual(ws.cell(row=1, column=2).value, "Значение")
        self.assertEqual(ws.cell(row=1, column=3).value, "Проблема")

    def test_write_trash_sheet_writes_all_entries(self):
        """Все записи из trash_list должны попасть на лист."""
        write_trash_sheet(self.wb, self.trash_list, sheet_name="Trash")
        ws = self.wb["Trash"]
        self.assertEqual(ws.cell(row=2, column=1).value, "A5")
        self.assertEqual(ws.cell(row=3, column=1).value, "C7")

    def test_save_workbook_creates_file(self):
        """save_workbook должен создать файл."""
        test_path = Path(__file__).parent / "test_output.xlsx"
        save_workbook(self.wb, str(test_path))
        self.assertTrue(test_path.exists())
        test_path.unlink()  # Убираем за собой

    def test_save_workbook_creates_directory(self):
        """save_workbook должен создать папку, если её нет."""
        test_path = Path(__file__).parent / "nonexistent" / "test_output.xlsx"
        try:
            save_workbook(self.wb, str(test_path))
            self.assertTrue(test_path.exists())
        finally:
            test_path.unlink()
            test_path.parent.rmdir()


if __name__ == "__main__":
    unittest.main()
