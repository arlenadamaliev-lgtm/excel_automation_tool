import logging
from pathlib import Path

import pandas as pd # type: ignore
from openpyxl import Workbook # type: ignore
from openpyxl.styles import Font # type: ignore

logger = logging.getLogger(__name__)


def init_workbook() -> Workbook:
    """
    Создаёт новую книгу Excel.

    Returns:
        Новый объект Workbook (с одним дефолтным листом, который будет переименован позже).
    """
    wb = Workbook()
    logger.debug("Создана новая книга Excel")
    return wb


def write_main_sheet(
    wb: Workbook, df: pd.DataFrame, sheet_name: str = "Данные"
) -> None:
    """
    Записывает DataFrame на первый лист, переименовывая его.
    Заголовки выделяются жирным шрифтом.

    Args:
        wb: Объект Workbook.
        df: DataFrame с очищенными данными.
        sheet_name: Имя листа.
    """
    ws = wb.active
    ws.title = sheet_name  # type: ignore

    # Пишем заголовки (жирным)
    for col_idx, column_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=column_name)  # type: ignore
        cell.font = Font(bold=True)

    # Пишем данные
    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)  # type: ignore

        # Форматируем колонку с датами (если есть)
    if "Дата" in df.columns:
        date_col_idx = list(df.columns).index("Дата") + 1
        for row_idx in range(2, len(df) + 2):
            ws.cell(row=row_idx, column=date_col_idx).number_format = "YYYY-MM-DD"  # type: ignore

    logger.info(f"Лист '{sheet_name}': {len(df)} строк записано")


def write_analysis_sheet(wb: Workbook, df: pd.DataFrame, sheet_name: str) -> None:
    """
    Записывает DataFrame на новый лист с заголовками и базовым форматированием.
    Универсальная функция для листов аналитики (топ товаров, топ менеджеров).

    Args:
        wb: Объект Workbook.
        df: DataFrame с аналитическими данными.
        sheet_name: Имя нового листа.
    """
    ws = wb.create_sheet(title=sheet_name)

    # Пишем заголовки (жирным)
    for col_idx, column_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=column_name)
        cell.font = Font(bold=True)

    # Пишем данные
    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)

        # Форматируем колонку с датами (если есть)
    if "Дата" in df.columns:
        date_col_idx = list(df.columns).index("Дата") + 1
        for row_idx in range(2, len(df) + 2):
            ws.cell(row=row_idx, column=date_col_idx).number_format = "YYYY-MM-DD"

    logger.info(f"Лист '{sheet_name}': {len(df)} строк записано")


def write_trash_sheet(
    wb: Workbook, trash_list: list[dict], sheet_name: str = "Trash"
) -> None:
    """
    Записывает trash-записи на отдельный лист.

    Колонки: Координата | Значение | Проблема

    Args:
        wb: Объект Workbook.
        trash_list: Список словарей с ключами coord, value, issue.
        sheet_name: Имя листа.
    """
    ws = wb.create_sheet(title=sheet_name)

    # Заголовки (жирным)
    headers = ["Координата", "Значение", "Проблема"]
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = Font(bold=True)

    # Данные
    for row_idx, trash_item in enumerate(trash_list, start=2):
        ws.cell(row=row_idx, column=1, value=trash_item.get("coord"))
        ws.cell(row=row_idx, column=2, value=trash_item.get("value"))
        ws.cell(row=row_idx, column=3, value=trash_item.get("issue"))

    logger.info(f"Лист '{sheet_name}': {len(trash_list)} записей добавлено")


def save_workbook(wb: Workbook, output_path: str) -> None:
    """
    Сохраняет книгу по указанному пути. Создаёт папку, если её нет.

    Args:
        wb: Объект Workbook.
        output_path: Путь для сохранения файла (включая имя файла).
    """
    path = Path(output_path)

    # Создаём папку, если не существует
    path.parent.mkdir(parents=True, exist_ok=True)

    wb.save(path)
    logger.info(f"Файл сохранён: {output_path}")
