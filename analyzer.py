import pandas as pd
import re
from pathlib import Path


def get_date_event(df: pd.DataFrame):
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

    if pd.isna(date_val) or date_val is None:
        return pd.NaT  # Если дата не найдена
    # Если дата спарсилась как число (эксель иногда так делает), конвертируем
    if isinstance(date_val, (int, float)):
        # Преобразование порядкового номера Excel в дату
        date_val = pd.to_datetime('1899-12-30') + pd.to_timedelta(date_val, unit='D')
    else:
        try:
            date_val = pd.to_datetime(date_val, dayfirst=True)  # dayfirst=True для формата ДД.ММ.ГГГГ
        except:
            return pd.NaT

    return date_val


def get_count_guests(df: pd.DataFrame) -> int:
    """Изымаем кол-во гостей"""
    for idx, row in df.iterrows():
        if "кол-во гостей" in str(row.values).strip().lower():
            col_idx = [i for i, val in enumerate(row) if "кол-во гостей" in str(val).strip().lower()][0]
            raw_val = str(row.iloc[col_idx + 1])
            match = re.search(r'\d+', raw_val) # Безопасно вытаскиваем только цифры
            if match:
                return int(match.group())
    return 0


def get_total_sum_event(df: pd.DataFrame) -> int:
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


def get_all_dishes(df: pd.DataFrame, b_type: str, date_val: pd.Timestamp) -> list[dict]:
    """Возвращаем словарь всех блюд банкета"""
    dishes = []
    for idx, row in df.iterrows():
        # Берем значение из столбца с граммовками
        unit_cell = str(row.iloc[2]).strip().lower().replace('.', '')

        # Если в ячейке есть "гр", "шт" или "мл" (и это не пустая строка)
        if any(unit in unit_cell for unit in ['гр', 'шт', 'мл']):
            name = str(row.iloc[0]).strip()  # Название блюда (столбец 0)
            grams = str(row.iloc[1]).strip()  # Грамовка (столбец 1)
            unit_measure = unit_cell  # Единица измерения (столбец 2)
            qty = row.iloc[3]  # Количество (столбец 3)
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


def process_all_files(file_paths: list[str]) -> dict:
    """Возвращает словарь с тремя готовыми DataFrames."""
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

        # 2. Сохраняем блюда
        all_dishes_data.extend(data['Блюда'])

    if not general_data:
        return None  # Если ничего не прочиталось

    # --- ЛИСТ 1: ОБЩЕЕ ---
    df_general = pd.DataFrame(general_data)
    summary = df_general.groupby('Дата').agg(
        Банкеты=('Тип', lambda x: (x == 'Банкет').sum()),
        Корпоративы=('Тип', lambda x: (x == 'Корпоратив').sum()),
        Гости=('Гости', 'sum'),
        Сумма=('Сумма', 'sum')
    ).reset_index()

    # Транспонируем и делаем красивые колонки
    summary['Дата_стр'] = summary['Дата'].dt.strftime('%d.%m.%Y')
    summary_pivot = summary.drop(columns=['Дата']).set_index('Дата_стр').T
    summary_pivot['Всего'] = summary_pivot.sum(axis=1)
    summary_pivot.index = ['Кол-во банкетов', 'Кол-во корпоративов', 'Кол-во гостей', 'Сумма']

    # --- ЛИСТ 2 и 3: КУХНЯ И БАР ---
    df_dishes = pd.DataFrame(all_dishes_data)

    # Создаем словарь для результата
    result_dict = {'general': summary_pivot}

    for dept, key in [('Кухня', 'kitchen'), ('Бар', 'bar')]:
        dept_df = df_dishes[df_dishes['Отдел'] == dept]
        if not dept_df.empty:
            # Группируем по блюду и дате, чтобы суммировать повторяющиеся заказы
            grouped = dept_df.groupby(['Блюдо', 'Граммовка', 'Дата'])['Количество'].sum().reset_index()

            # Делаем Pivot (строки - блюда, колонки - даты)
            pivot = grouped.pivot_table(
                index=['Блюдо', 'Граммовка'],
                columns='Дата',
                values='Количество',
                aggfunc='sum',
                fill_value=0
            )
            pivot.columns = [d.strftime('%d.%m.%Y') for d in pivot.columns]
            pivot['Всего'] = pivot.sum(axis=1)
            result_dict[key] = pivot.reset_index()
        else:
            result_dict[key] = pd.DataFrame()

    return result_dict


def save_report(report_dict: dict, save_path: str):
    """Сохраняет три листа в один Excel-файл."""
    with pd.ExcelWriter(save_path, engine='openpyxl') as writer:
        if not report_dict.get('general').empty:
            report_dict['general'].to_excel(writer, sheet_name='Общее')
        if not report_dict.get('kitchen').empty:
            report_dict['kitchen'].to_excel(writer, sheet_name='Кухня', index=False)
        if not report_dict.get('bar').empty:
            report_dict['bar'].to_excel(writer, sheet_name='Бар', index=False)


if __name__ == '__main__':
    file = 'files/27.12.2026 Татьяна 11 чел.xlsx'
    # file = 'files/13.12.2026 Для К.А..xlsx'
    a = extract_data_from_file(file)
    print(a)
