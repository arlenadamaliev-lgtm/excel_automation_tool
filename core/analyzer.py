import logging

import pandas as pd # type: ignore

logger = logging.getLogger(__name__)


def calculate_revenue(df: pd.DataFrame) -> pd.DataFrame:
    """
    Добавляет в DataFrame рассчитанные колонки Выручка и Прибыль.

    Формулы:
        Выручка = Количество * Цена * (1 - Скидка/100)
        Прибыль = Количество * Маржа (если Маржа != 0)

    Args:
        df: DataFrame с колонками Количество, Цена, Скидка, Маржа.

    Returns:
        DataFrame с добавленными колонками Выручка и Прибыль.
    """
    df = df.copy()

    df["Выручка"] = df["Количество"] * df["Цена"] * (1 - df["Скидка"] / 100)
    df["Прибыль"] = df["Количество"] * df["Маржа"]  # TODO если маржа == None

    logger.info(
        f"Метрики рассчитаны. Общая выручка: {df['Выручка'].sum():.2f}, "
        f"общая прибыль: {df['Прибыль'].sum():.2f}"
    )

    return df


def get_top_products(df: pd.DataFrame, top_n: int = 5) -> pd.DataFrame:
    """
    Возвращает топ-N товаров по выручке.

    Args:
        df: DataFrame с колонками Товар, Выручка, Количество.
        top_n: Количество товаров в топе.

    Returns:
        DataFrame с колонками: Товар, Выручка, Количество,
        отсортированный по убыванию выручки.
    """
    top_products = (
        df.groupby("Товар")
        .agg(Выручка=("Выручка", "sum"), Количество=("Количество", "sum"))
        .sort_values("Выручка", ascending=False)
        .head(top_n)
        .reset_index()
    )

    logger.info(f"Топ-{top_n} товаров по выручке сформирован")
    return top_products


def get_best_managers(df: pd.DataFrame, top_n: int = 5) -> pd.DataFrame:
    """
    Возвращает топ-N менеджеров по выручке.

    Строки с пустым Менеджером группируются как "Без менеджера".

    Args:
        df: DataFrame с колонками Менеджер, Выручка, Прибыль.
        top_n: Количество менеджеров в топе.

    Returns:
        DataFrame с колонками: Менеджер, Выручка, Прибыль, Количество_продаж,
        отсортированный по убыванию выручки.
    """
    # Заменяем пустые значения на "Без менеджера"
    managers_df = df.copy()
    managers_df["Менеджер"] = managers_df["Менеджер"].fillna("Без менеджера")

    best_managers = (
        managers_df.groupby("Менеджер")
        .agg(
            Выручка=("Выручка", "sum"),
            Прибыль=("Прибыль", "sum"),
            Количество_продаж=("Менеджер", "count"),
        )
        .sort_values("Выручка", ascending=False)
        .head(top_n)
        .reset_index()
    )

    logger.info(f"Топ-{top_n} менеджеров по выручке сформирован")
    return best_managers
