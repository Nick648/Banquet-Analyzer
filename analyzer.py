from __future__ import annotations
import pandas as pd
import re
from pathlib import Path
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

weekdays_ru = {0: 'ПН', 1: 'ВТ', 2: 'СР', 3: 'ЧТ', 4: 'ПТ', 5: 'СБ', 6: 'ВС'}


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
        except Exception as _:
            return pd.NaT

    return date_val


def get_count_guests(df: pd.DataFrame) -> int:
    """Изымаем кол-во гостей"""
    for idx, row in df.iterrows():
        if "кол-во гостей" in str(row.values).strip().lower():
            row_str = " ".join([str(x) for x in row.values])
            match = re.search(r'\d+', row_str)
            if match:
                return int(match.group())
    return 0


def get_total_sum_event(df: pd.DataFrame) -> int:
    """Возвращаем итогувую сумму банкета"""
    for idx, row in df.iterrows():
        if "стоимость меню" in str(row.values).strip().lower():
            numbers = []
            for cell in row.values:
                if pd.isna(cell):
                    continue
                cell_str = str(cell)
                clean_str = re.sub(r'[^\d.,]', '', cell_str).replace(',', '.')
                matches = re.findall(r'\d+\.?\d*', clean_str)
                for match in matches:
                    try:
                        num = float(match)
                        if num > 100:
                            numbers.append(int(num))
                    except ValueError:
                        pass
            if numbers:
                return max(numbers)

    return 0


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
    except Exception as _:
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
    """Возвращает словарь с тремя готовыми DataFrames."""
    general_data = []
    all_dishes_data = []
    failed_files = []
    total_files = len(file_paths)

    for file_path in file_paths:
        data = extract_data_from_file(file_path)
        if data is None:
            failed_files.append(file_path)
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

    min_date = df_general['Дата'].min()
    max_date = df_general['Дата'].max()

    min_date_str = min_date.strftime('%d_%m_%Y') if pd.notna(min_date) else ""
    max_date_str = max_date.strftime('%d_%m_%Y') if pd.notna(max_date) else ""

    summary = df_general.groupby('Дата').agg(
        Банкеты=('Тип', lambda x: (x == 'Банкет').sum()),
        Корпоративы=('Тип', lambda x: (x == 'Корпоратив').sum()),
        Гости=('Гости', 'sum'),
        Сумма=('Сумма', 'sum')
    ).reset_index()

    # Транспонируем и делаем красивые колонки
    summary['Дата_стр'] = summary['Дата'].apply(
        lambda x: f"{x.strftime('%d.%m.%Y')}\n({weekdays_ru[x.weekday()]})"
    )
    summary_pivot = summary.drop(columns=['Дата']).set_index('Дата_стр').T
    summary_pivot['Всего'] = summary_pivot.sum(axis=1)
    summary_pivot.index = ['Кол-во банкетов', 'Кол-во корпоративов', 'Кол-во гостей', 'Сумма']
    if summary_pivot.loc['Кол-во банкетов'].sum() == 0:
        summary_pivot = summary_pivot.drop(index='Кол-во банкетов')
    if summary_pivot.loc['Кол-во корпоративов'].sum() == 0:
        summary_pivot = summary_pivot.drop(index='Кол-во корпоративов')
    # --- ЛИСТ 2 и 3: КУХНЯ И БАР ---
    df_dishes = pd.DataFrame(all_dishes_data)
    df_dishes['Дата'] = pd.to_datetime(df_dishes['Дата'])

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
            pivot.columns = [
                f"{d.strftime('%d.%m.%Y')}\n({weekdays_ru[d.weekday()]})"
                for d in pivot.columns
            ]
            pivot['Всего'] = pivot.sum(axis=1)
            result_dict[key] = pivot.reset_index()
        else:
            result_dict[key] = pd.DataFrame()

    return {
        'data': result_dict,  # Сами таблицы для сохранения
        'stats': {
            'total': total_files,
            'success': total_files - len(failed_files),
            'failed': [Path(f).name for f in failed_files],  # Сохраняем только имена файлов для красоты
            'min_date_str': min_date_str,
            'max_date_str': max_date_str
        }
    }


def save_report(report_dict: dict, save_path: str):
    """Сохраняет три листа в один Excel-файл с автоформатированием."""
    with pd.ExcelWriter(save_path, engine='openpyxl') as writer:
        # 1. Записываем данные
        if report_dict.get('general') is not None and not report_dict['general'].empty:
            report_dict['general'].to_excel(writer, sheet_name='Общее')
        kitchen_df = report_dict.get('kitchen')
        if kitchen_df is not None and not kitchen_df.empty:
            report_dict['kitchen'].to_excel(writer, sheet_name='Кухня', index=False)
        bar_df = report_dict.get('bar')
        if bar_df is not None and not bar_df.empty:
            report_dict['bar'].to_excel(writer, sheet_name='Бар', index=False)

        workbook = writer.book

        # Создаем стиль границ (тонкие сплошные линии)
        thin_border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )

        # 2. Форматируем каждый лист
        for sheet_name in workbook.sheetnames:
            worksheet = workbook[sheet_name]

            # --- Автоподбор ширины колонок ---
            for column in worksheet.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                for cell in column:
                    try:
                        # Учитываем только текст, чтобы не делать колонки слишком широкими из-за чисел
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except Exception as _:
                        pass
                # Ограничиваем максимальную ширину 40 символами (чтобы блюда не растягивали экран)
                adjusted_width = min(max_length + 2, 40)
                worksheet.column_dimensions[column_letter].width = adjusted_width

            # --- Применяем границы и выравнивание ко всем ячейкам ---
            for row in worksheet.iter_rows():
                for cell in row:
                    cell.border = thin_border
                    # Выравниваем по центру и включаем перенос текста
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

                    # Делаем заголовки жирными
                    if cell.row == 1:
                        cell.font = Font(bold=True)

            # --- Специфичные настройки для разных листов ---
            if sheet_name == 'Общее':
                # Названия показателей (Кол-во банкетов и т.д.) выравниваем по левому краю
                for row in range(2, worksheet.max_row + 1):
                    worksheet[f'A{row}'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
                    worksheet[f'A{row}'].font = Font(bold=True)

            elif sheet_name in ['Кухня', 'Бар']:
                # Задаем высоту строк для блюд, чтобы они влезали в две строки
                for row_idx in range(2, worksheet.max_row + 1):
                    worksheet.row_dimensions[row_idx].height = 35


if __name__ == '__main__':
    pass
