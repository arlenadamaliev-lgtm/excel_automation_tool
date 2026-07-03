import logging
from pathlib import Path

from openpyxl import Workbook # type: ignore
from openpyxl import load_workbook as _load_workbook
from openpyxl.utils.exceptions import InvalidFileException # type: ignore
from openpyxl.worksheet.worksheet import Worksheet # type: ignore

logger = logging.getLogger(__name__)


def load_workbook(file_path: str) -> Workbook:
    """
    Загружает Excel-файл и возвращает объект Workbook.

    Args:
        file_path: Путь к Excel-файлу.

    Returns:
        Объект openpyxl Workbook.

    Raises:
        FileNotFoundError: Если файл не найден.
        InvalidFileException: Если файл не является валидным Excel.
    """
    path = Path(file_path)

    if not path.exists():
        logger.error(f"Файл не найден: {file_path}")
        raise FileNotFoundError(f"Файл не найден: {file_path}")

    try:
        workbook = _load_workbook(path)
        logger.info(f"Файл успешно загружен: {file_path}")
        return workbook
    except InvalidFileException:
        logger.error(f"Файл не является валидным Excel: {file_path}")
        raise
    except Exception as e:
        logger.error(f"Ошибка при загрузке файла {file_path}: {e}")
        raise


def get_active_sheet(workbook: Workbook) -> Worksheet:
    """
    Возвращает активный (первый) лист книги.

    Args:
        workbook: Объект openpyxl Workbook.

    Returns:
        Активный лист (Worksheet).
    """
    sheet = workbook.active
    logger.debug(f"Активный лист: {sheet.title}")  # type: ignore
    return sheet  # type: ignore


def parse_sheet_to_rows(
    sheet: Worksheet, expected_columns: list[str]
) -> tuple[list[dict], list[dict]]:
    """
    Преобразует лист в список строк (словарей) и список trash-записей.

    Логика:
        - Находит строку заголовков (первая, где есть "Товар")
        - Отсекает колонки левее и правее expected_columns → в trash
        - Собирает строки до первой полностью пустой
        - Координаты для trash берутся из cell.coordinate

    Args:
        sheet: Объект Worksheet.
        expected_columns: Ожидаемые колонки (заголовки таблицы).

    Returns:
        Кортеж (rows, column_trash):
            - rows: список словарей, каждый представляет строку данных.
            - column_trash: список trash-записей для лишних колонок.
    """
    HEADER_MARKER = "Товар"

    # 1. Ищем строку заголовков
    header_row_idx = None
    header_col_map = {}  # {"Товар": 1, "Менеджер": 2, ...}

    for row_idx, row in enumerate(sheet.iter_rows(), start=1):
        for cell in row:
            if cell.value == HEADER_MARKER:
                header_row_idx = row_idx
                # Собираем карту: название колонки → номер колонки
                for col_idx in range(cell.column, cell.column + len(expected_columns)):
                    header_cell = sheet.cell(row=header_row_idx, column=col_idx)
                    if header_cell.value in expected_columns:
                        header_col_map[header_cell.value] = col_idx
                break
        if header_row_idx is not None:
            break

    if header_row_idx is None:
        logger.error(f"Заголовок '{HEADER_MARKER}' не найден на листе")
        raise ValueError(f"Заголовок '{HEADER_MARKER}' не найден на листе")

    logger.debug(f"Заголовки найдены в строке {header_row_idx}: {header_col_map}")

    # 2. Собираем лишние колонки (левее и правее таблицы) в trash
    column_trash = []
    table_start_col = min(header_col_map.values())
    table_end_col = max(header_col_map.values())

    for row in sheet.iter_rows(min_row=header_row_idx):
        for cell in row:
            if cell.column < table_start_col or cell.column > table_end_col:
                if cell.value is not None:
                    column_trash.append(
                        {
                            "coord": cell.coordinate,
                            "value": cell.value,
                            "issue": "Лишняя колонка вне таблицы",
                        }
                    )

    # 3. Собираем строки данных
    rows = []
    data_start_row = header_row_idx + 1

    for row_idx in range(data_start_row, sheet.max_row + 1):
        row_data = {}
        is_fully_empty = True

        for col_name, col_idx in header_col_map.items():
            cell = sheet.cell(row=row_idx, column=col_idx)
            value = cell.value
            row_data[col_name] = value

            if value is not None:
                is_fully_empty = False

        # Полностью пустую строку пропускаем
        if is_fully_empty:
            logger.debug(f"Строка {row_idx}: полностью пустая, пропущена")
            continue

        # Добавляем номер строки для последующей валидации
        row_data["_row_number"] = row_idx
        rows.append(row_data)

    logger.info(
        f"Лист обработан: {len(rows)} строк данных, "
        f"{len(column_trash)} лишних колонок в trash"
    )

    return rows, column_trash


def load_and_prepare(
    file_path: str, expected_columns: list[str]
) -> tuple[Workbook, Worksheet, list[dict], list[dict]]:
    """
    Загружает файл и подготавливает данные для дальнейшей обработки.

    Args:
        file_path: Путь к Excel-файлу.
        expected_columns: Ожидаемые колонки таблицы.

    Returns:
        Кортеж (workbook, sheet, rows, column_trash).
    """
    workbook = load_workbook(file_path)
    sheet = get_active_sheet(workbook)
    rows, column_trash = parse_sheet_to_rows(sheet, expected_columns)

    return workbook, sheet, rows, column_trash
