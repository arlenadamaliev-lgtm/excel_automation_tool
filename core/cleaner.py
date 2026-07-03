import logging
from typing import Any

import pandas as pd # type: ignore

logger = logging.getLogger(__name__)


def parse_numeric(value: Any) -> float | int | None:
    """
    Пытается привести значение к числу (int или float).

    Args:
        value: Исходное значение из ячейки (может быть str, int, float, None).

    Returns:
        Число (int или float) если приведение удалось, иначе None.
    """
    if value is None:
        return None

    if isinstance(value, (int, float)):
        return value

    if isinstance(value, str):
        # Убираем пробелы по краям и пробуем привести
        cleaned = value.strip()
        if not cleaned:
            return None

        # Пробуем int (чтобы "100" не стал 100.0)
        try:
            return int(cleaned)
        except ValueError:
            pass

        # Пробуем float
        try:
            return float(cleaned)
        except ValueError:
            pass

    return None


def validate_row(
    row_data: dict[str, Any], row_number: int, expected_columns: list[str]
) -> tuple[dict[str, Any] | None, list[dict]]:
    """
    Проверяет одну строку данных согласно матрице критичности колонок.

    ...

    Args:
        row_data: Словарь {"Товар": "Ноутбук", "Менеджер": None, ..., "_row_number": 5}.
        row_number: Номер строки в исходном файле (для координат в trash).
        expected_columns: Список колонок, которые считаем "нашей" таблицей.

    Returns:
        Кортеж (cleaned_row, trash_items)
    """
    CRITICAL_COLUMNS = {"Товар", "Количество", "Цена", "Дата", "Филиал"}
    MANAGER_COLUMN = "Менеджер"
    DISCOUNT_COLUMN = "Скидка"
    NUMERIC_COLUMNS = {"Количество", "Цена", "Скидка", "Маржа"}

    trash_items: list[dict] = []
    cleaned_row = dict(row_data)
    cleaned_row.pop("_row_number", None)  # Убираем служебное поле из чистой строки

    for col in expected_columns:
        value = row_data.get(col)
        # Координата на основе реального номера строки и карты колонок
        col_idx = expected_columns.index(col)
        coord = f"{chr(65 + col_idx)}{row_number}"

        # Проверка критичных колонок
        if col in CRITICAL_COLUMNS:
            if value is None or (isinstance(value, str) and value.strip() == ""):
                logger.warning(
                    f"Строка {row_number}: критичная колонка '{col}' пустая. Строка будет удалена."
                )
                trash_items.append(
                    {
                        "coord": coord,
                        "value": value,
                        "issue": f"Пустая критичная колонка: {col}",
                    }
                )
                return None, trash_items

        # Проверка числовых колонок
        if col in NUMERIC_COLUMNS and value is not None:
            parsed = parse_numeric(value)
            if parsed is None and not (isinstance(value, str) and value.strip() == ""):
                logger.debug(
                    f"Строка {row_number}, колонка '{col}': "
                    f"нечисловое значение '{value}'. Строка будет удалена."
                )
                trash_items.append(
                    {
                        "coord": coord,
                        "value": value,
                        "issue": f"Нечисловое значение в колонке: {col}",
                    }
                )
                return None, trash_items
            elif parsed is not None:
                cleaned_row[col] = parsed

        # Некритичные колонки
        if col == MANAGER_COLUMN:
            if value is None or (isinstance(value, str) and value.strip() == ""):
                logger.debug(
                    f"Строка {row_number}: пустой Менеджер. Строка оставлена, но записана в trash."
                )
                trash_items.append(
                    {
                        "coord": coord,
                        "value": value,
                        "issue": "Пустой Менеджер (некритично)",
                    }
                )

        if col == DISCOUNT_COLUMN:
            if value is None or (isinstance(value, str) and value.strip() == ""):
                logger.debug(f"Строка {row_number}: пустая Скидка, заменена на 0.")
                trash_items.append(
                    {
                        "coord": coord,
                        "value": value,
                        "issue": "Пустая Скидка, заменена на 0",
                    }
                )
                cleaned_row[col] = 0

    return cleaned_row, trash_items


def remove_full_duplicates(
    df: pd.DataFrame, expected_columns: list[str]
) -> tuple[pd.DataFrame, list[dict]]:
    """
    Удаляет полные дубликаты строк (по всем expected_columns).

    Строки сравниваются только по бизнес-колонкам, без Выручки и Прибыли.
    Первое вхождение остаётся, последующие удаляются и попадают в trash.

    Args:
        df: DataFrame с очищенными данными.
        expected_columns: Список бизнес-колонок для сравнения.

    Returns:
        Кортеж (deduplicated_df, duplicate_trash):
            - deduplicated_df: DataFrame без дубликатов.
            - duplicate_trash: список trash-записей для удалённых дублей.
    """
    # Колонки, которые есть в df на данный момент (до добавления Выручки/Прибыли)
    compare_columns = [col for col in expected_columns if col in df.columns]

    duplicated_mask = df.duplicated(subset=compare_columns, keep="first")
    duplicate_count = duplicated_mask.sum()

    if duplicate_count == 0:
        logger.info("Дубликаты не найдены")
        return df, []

    duplicate_trash = []
    for idx in df[duplicated_mask].index:
        # idx в pandas — это номер строки от 0, нам нужен оригинальный номер
        # Но после всех удалений номера уже не совпадают с исходным файлом,
        # поэтому просто указываем факт дублирования
        duplicate_trash.append(
            {
                "coord": "Дубликат строки",
                "value": str(df.loc[idx, compare_columns].to_dict()),
                "issue": "Полный дубликат строки",
            }
        )

    deduplicated_df = df[~duplicated_mask].reset_index(drop=True)

    logger.info(f"Удалено {duplicate_count} полных дубликатов")
    return deduplicated_df, duplicate_trash


def split_data_and_trash(
    validated_rows: list[tuple[dict[str, Any] | None, list[dict]]],
    expected_columns: list[str],
) -> tuple[pd.DataFrame, list[dict]]:
    """
    Разделяет результат валидации на чистый DataFrame и общий trash-список.

    Args:
        validated_rows: Список кортежей очищенных строк (cleaned_row, trash_items)
                        от функции validate_row.
        expected_columns: Список ожидаемых колонок.

    Returns:
        Кортеж (dataframe, trash_list):
            - dataframe: pd.DataFrame с чистыми данными.
            - trash_list: список всех trash-записей.
    """
    clean_rows: list[dict] = []
    all_trash: list[dict] = []

    for cleaned_row, trash_items in validated_rows:
        all_trash.extend(trash_items)
        if cleaned_row is not None:
            clean_rows.append(cleaned_row)

    df = (
        pd.DataFrame(clean_rows, columns=expected_columns)
        if clean_rows
        else pd.DataFrame(columns=expected_columns)
    )

    logger.info(
        f"Валидация завершена: {len(clean_rows)} строк принято, "
        f"{len(all_trash)} записей в trash, "
        f"{len(validated_rows) - len(clean_rows)} строк удалено."
    )

    return df, all_trash
