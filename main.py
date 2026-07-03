"""
Точка входа для обработки Excel-файлов.
Оркестрирует последовательный вызов модулей: loader → cleaner → analyzer → writer.
"""

import logging

from core.analyzer import calculate_revenue, get_best_managers, get_top_products
from core.cleaner import remove_full_duplicates, split_data_and_trash, validate_row
from core.loader import load_and_prepare
from core.writer import (
    init_workbook,
    save_workbook,
    write_analysis_sheet,
    write_main_sheet,
    write_trash_sheet,
)

# Настройка логирования
logging.basicConfig(
    level=logging.DEBUG,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    datefmt="%H:%M:%S",
)

logger = logging.getLogger("main")

# Ожидаемые колонки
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

INPUT_PATH = "sample_data/raw_data.xlsx"
OUTPUT_PATH = "output/result.xlsx"


def main():
    # 1. Загрузка
    logger.info("=== Шаг 1: Загрузка файла ===")
    wb_source, sheet, rows, column_trash = load_and_prepare(
        INPUT_PATH, EXPECTED_COLUMNS
    )

    # 2. Очистка
    logger.info("=== Шаг 2: Валидация строк ===")
    validated_rows = []
    for row_data in rows:
        row_number = row_data["_row_number"]
        result = validate_row(row_data, row_number, EXPECTED_COLUMNS)
        validated_rows.append(result)

    cleaned_df, row_trash = split_data_and_trash(validated_rows, EXPECTED_COLUMNS)

    cleaned_df, duplicate_trash = remove_full_duplicates(cleaned_df, EXPECTED_COLUMNS)

    # Объединяем trash от лишних колонок и от валидации строк
    all_trash = column_trash + duplicate_trash + row_trash

    # 3. Аналитика
    logger.info("=== Шаг 3: Расчёт метрик ===")
    enriched_df = calculate_revenue(cleaned_df)
    top_products = get_top_products(enriched_df, top_n=5)
    best_managers = get_best_managers(enriched_df, top_n=5)

    # 4. Запись результата
    logger.info("=== Шаг 4: Сохранение результата ===")
    wb_out = init_workbook()
    write_main_sheet(wb_out, enriched_df, sheet_name="Данные")
    write_analysis_sheet(wb_out, top_products, sheet_name="Топ товаров")
    write_analysis_sheet(wb_out, best_managers, sheet_name="Топ менеджеров")
    write_trash_sheet(wb_out, all_trash, sheet_name="Trash")
    save_workbook(wb_out, OUTPUT_PATH)

    logger.info("=== Готово ===")


if __name__ == "__main__":
    main()
