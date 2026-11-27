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


def get_all_dishes(df: pandas.DataFrame, b_type: str) -> dict:
    """Возвращаем словарь всех блюд банкета"""
    for idx, row in df.iterrows():
        # Берем значение из столбца с граммовками
        unit_cell = str(row[2]).strip().lower().replace('.', '')
        if b_type == "Корпоратив":

        elif b_type == "Банкет":
            unit_cell = str(row[2]).strip().lower().replace('.', '')

        # Если в ячейке есть "гр", "шт" или "мл" (и это не пустая строка)
        if any(unit in unit_cell for unit in ['гр', 'шт', 'мл']):
            name = row[0]  # Название блюда (столбец 0)
            grams = row[1]  # Грамовка (столбец 1)
            unit_measure = unit_cell  # Единица измерения (столбец 2) unit of measurement
            qty = row[3]  # Количество (столбец 3, как на скрине)
            print(name, grams, unit_measure, qty)
            # Проверяем, что название есть и это не пустая строка
            if pd.notna(name) and str(name).strip():
                all_data.append({
                    'Блюдо': str(name).strip(),
                    'Граммовка': grams,
                    'Ед. измерения': unit_measure,
                    'Количество': qty,
                    'Файл': file
                })

    dishes = []
    # Ищем строку с заголовком "Холодные закуски" или "Меню"
    start_idx = 0
    for idx, row in df.iterrows():
        if "Холодные закуски" in str(row.values) or "Кол-во" in str(row.values):
            start_idx = idx + 1  # Данные начинаются со следующей строки
            break

    # Проходим по строкам начиная с найденной
    for idx in range(start_idx, len(df)):
        row = df.iloc[idx]

        # Колонка C (индекс 2) содержит единицы измерения (гр, мл, шт)
        unit_cell = str(row.iloc[2]).strip().lower()

        if any(u in unit_cell for u in ['гр', 'мл', 'шт']):
            name = str(row.iloc[0]).strip()  # Колонка A
            weight = str(row.iloc[1]).strip()  # Колонка B (граммовка)
            qty = row.iloc[3]  # Колонка D (Кол-во)

            # Проверка на пустое название и нормальное количество
            if name and name != 'nan' and pd.notna(qty):
                # Определяем, куда отнести: Бар или Кухня.
                # По умолчанию Кухня. Если в названии есть слова "напиток", "вино", "сок" и т.д. - Бар.
                department = "Кухня"
                if any(word in name.lower() for word in ['напиток', 'вино', 'сок', 'вода', 'кофе', 'чай', 'алкоголь']):
                    department = "Бар"

                dishes.append({
                    'Отдел': department,
                    'Блюдо': name,
                    'Граммовка': weight,
                    'Количество': qty
                })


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

    print(f"{b_type=}; {date_val=}; {guests=}; {final_sum=}")
    input('1 step:')
    # --- 5. ИЗВЛЕКАЕМ БЛЮДА ---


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

        # Собираем шапку
        general_data.append({
            'Дата': data['Дата'],
            'Тип': data['Тип'],
            'Гости': data['Гости'],
            'Сумма': data['Сумма']
        })

        # Собираем блюда, привязывая их к дате
        for dish in data['Блюда']:
            dish['Дата'] = data['Дата']
            all_dishes_data.append(dish)

    print('All done!')  # TODO: Delete
    # ... дальше код создания pivot_table (Листы 1, 2, 3), который я написал в прошлом ответе ...


def save_report(df: pd.DataFrame, save_path: str):
    """Сохраняет итоговый DataFrame в Excel."""
    df.to_excel(save_path, index=False, engine='openpyxl')


if __name__ == '__main__':
    file = 'files/27.12.2026 Татьяна 11 чел.xlsx'
    # file = 'files/13.12.2026 Для К.А..xlsx'
    extract_data_from_file(file)
