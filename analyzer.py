import pandas
import pandas as pd
import re
from pathlib import Path


def get_date_event(df: pandas.DataFrame):
    """
    Извлеченгие даты (строка 7, колонка C)
    В pandas индексы начинаются с 0. Строка 7 = индекс 6, Колонка C = индекс 2.
    Но лучше искать по тексту, чтобы если добавится 1 строка, код не сломался.
    """
    date_val = None
    for idx, row in df.iterrows():
        if "дата мероприятия" in str(row.values).strip().lower():
            # Берем значение из ячейки справа от названия
            col_idx = [i for i, val in enumerate(row) if "дата мероприятия" in str(val).strip().lower()][0]
            date_val = row.iloc[col_idx + 1]  # Находим индекс колонки с текстом
            break

    # Если дата спарсилась как число (эксель иногда так делает), конвертируем
    if isinstance(date_val, (int, float)):
        # Преобразование порядкового номера Excel в дату
        date_val = pd.to_datetime('1899-12-30') + pd.to_timedelta(date_val, unit='D')
    else:
        date_val = pd.to_datetime(date_val, dayfirst=True)  # dayfirst=True для формата ДД.ММ.ГГГГ

    return date_val


def get_count_guests(df: pandas.DataFrame) -> int:
    """Изымаем кол-во гостей"""
    guests = 0
    for idx, row in df.iterrows():
        if "кол-во гостей" in str(row.values).strip().lower():
            col_idx = [i for i, val in enumerate(row) if "кол-во гостей" in str(val).strip().lower()][0]
            guests = int(row.iloc[col_idx + 1])
            break
    return guests


def get_total_sum_event(df: pandas.DataFrame) -> int:
    """Возвращаем итогувую сумму банкета"""
    final_sum = 0
    for idx, row in df.iterrows():
        if "стоимость меню" in str(row.values).strip().lower():
            col_idx = [i for i, val in enumerate(row) if isinstance(val, (int, float)) and float(val) > 0]
            total_sum = row.iloc[col_idx]  # Ячейка с значением суммы
            raw_value = total_sum.iloc[0]  # Достаем само значение
            clean_value = re.sub(r'[^\d.]', '', str(raw_value))  # оставляем только цифры и точки
            final_sum = int(float(clean_value))
            break
    return final_sum


def get_all_dishes(df: pandas.DataFrame, b_type: str, date_val: pandas.Timestamp) -> list[dict]:
    """Возвращаем словарь всех блюд банкета"""
    dishes = []
    for idx, row in df.iterrows():
        # Берем значение из столбца с граммовками
        unit_cell = str(row[2]).strip().lower().replace('.', '')

        # Если в ячейке есть "гр", "шт" или "мл" (и это не пустая строка)
        if any(unit in unit_cell for unit in ['гр', 'шт', 'мл']):
            name = str(row.iloc[0]).strip()  # Название блюда (столбец 0)
            grams = str(row.iloc[1]).strip()  # Грамовка (столбец 1)
            unit_measure = unit_cell  # Единица измерения (столбец 2)
            qty = row.iloc[3]  # Количество (столбец 3) row.iloc[3]
            if b_type == "Корпоратив":
                qty = row.iloc[3]  # Количество (столбец 3) если корпоратив
            elif b_type == "Банкет":
                qty = row.iloc[4]  # Количество (столбец 4) если банкет

            # Проверяем, что название есть и это не пустая строка
            if name and name != 'nan' and pd.notna(name) and str(name).strip():
                if str(qty).strip().lower() not in ['', 'nan', 'none']:
                    department = "Кухня"
                    if unit_cell == "мл":
                        department = "Бар"

                    dishes.append({
                        'Отдел': department,
                        'Блюдо': name,
                        'Граммовка': f"{grams} {unit_measure}",
                        'Количество': qty,
                        'Дата': date_val
                    })
    return dishes


def extract_data_from_file(file_path: str):
    """Читает файл и вытаскивает шапку и блюда."""
    try:
        # Читаем файл целиком без заголовков
        df = pd.read_excel(file_path, engine='openpyxl', header=None)
    except Exception as e:
        print(f"Ошибка чтения {file_path}: {e}")
        return None

    # --- 1. ОПРЕДЕЛЯЕМ ТИП (Банкет/Корпоратив) --- # Если нигде в файле нет слова "Новогоднее", значит это банкет
    b_type = "Банкет"
    if df.astype(str).apply(lambda x: x.str.contains('Новогоднее', case=False)).any().any():
        b_type = "Корпоратив"

    # --- 2. ИЗВЛЕКАЕМ ДАТУ ---
    date_val = get_date_event(df)

    # --- 3. ИЗВЛЕКАЕМ ГОСТЕЙ ---
    guests = get_count_guests(df)

    # --- 4. ИЗВЛЕКАЕМ СУММУ ---
    final_sum = get_total_sum_event(df)

    # --- 5. ИЗВЛЕКАЕМ БЛЮДА ---
    dishes = get_all_dishes(df, b_type, date_val)

    return {
        'Дата': date_val,
        'Тип': b_type,
        'Гости': guests,
        'Сумма': final_sum,
        'Блюда': dishes
    }


def process_all_files(file_paths: list[str]):
    general_data = []
    all_dishes_data = []
    failed_files = []

    for file in file_paths:
        data = extract_data_from_file(file)
        if data is None:
            failed_files.append(file)
            continue

        # 1. Сохраняем шапку (для листа "Общее")
        general_data.append({
            'Дата': data['Дата'],
            'Тип': data['Тип'],
            'Гости': data['Гости'],
            'Сумма': data['Сумма']
        })
        print(f"{general_data=}")

        # 2. Сохраняем блюда
        all_dishes_data.extend(data['Блюда'])

    print(all_dishes_data)
    # ... дальше код создания pivot_table (Листы 1, 2, 3),  ...


def save_report(df: pd.DataFrame, save_path: str):
    """Сохраняет итоговый DataFrame в Excel."""
    df.to_excel(save_path, index=False, engine='openpyxl')


if __name__ == '__main__':
    file = 'files/27.12.2026 Татьяна 11 чел.xlsx'
    # file = 'files/13.12.2026 Для К.А..xlsx'
    a = extract_data_from_file(file)
    print(a)
