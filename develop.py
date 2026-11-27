import pandas as pd
from time import sleep
check_company_party = 'Новогоднее  меню ресторана "KINZA"'

def file_distribution(list_files: list[str]):
    """
    Распределяет файлы банкетов и корпоративов на обработку
    Возвращает готовый DataFrame с итогами.
    """
def analyze_file():
    file = 'files/27.12.2026 Татьяна 11 чел.xlsx'
    try:
        df = pd.read_excel(file, engine='openpyxl', header=None)
        #print(f"{df}")

        # data_df = df.iloc[18,3]
        # data_df = df.iloc[4,3]
        data_df = df.iloc[1,0]
        print(f'{data_df=}; {type(data_df)=}; {'Новогоднее' in data_df}')
        for idx, row in df.iterrows():
            print(f'{idx=}')
            print(f'{row=}')
            print(f'{type(row)}')
            sleep(1)

            # Проверяем все ячейки в строке на наличие текста
            #if row.astype(str).str.contains("Холодные закуски").any():
        #     #header_row_idx = idx
        #         #break


        # --- ЗДЕСЬ ВАША ЛОГИКА ПАРСИНГА ---
        # Допустим, в файлах есть колонки: 'Дата', 'Гости', 'Блюда'
        # Вам нужно привести их к единому виду.
        # Например, добавить колонку с именем файла, чтобы знать источник:
        # df['Источник'] = Path(file).name
        # all_data.append(df)

    except Exception as e:
        print(f"Ошибка при чтении файла {file}: {e}")

    # --- ЗДЕСЬ ВАША ЛОГИКА ПОДСЧЕТА ---
    # Допустим, мы хотим посчитать общее количество гостей и блюд
    # (Замените 'Гости' и 'Блюда' на реальные названия колонок из ваших файлов)
    '''
    total_guests = combined_df['Гости'].sum() if 'Гости' in combined_df.columns else 0
    total_dishes = combined_df['Блюда'].sum() if 'Блюда' in combined_df.columns else 0

    # Создаем итоговую таблицу (Отчет)
    report_data = {
        'Показатель': ['Всего гостей', 'Всего блюд', 'Обработано файлов'],
        'Итог': [total_guests, total_dishes, len(file_paths)]
    }
    '''
    # report_df = pd.DataFrame(report_data)
    report_df = pd.DataFrame()


def process_files() -> pd.DataFrame:
    file = 'files/27.12.2026 Татьяна 11 чел.xlsx'
    all_data = []
    df = pd.read_excel(file, engine='openpyxl', header=None)

    # Проходим по всем строкам
    for idx, row in df.iterrows():
        # Берем значение из столбца с граммовками (предположим, это индекс 2)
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

    # Превращаем список словарей в DataFrame
    result_df = pd.DataFrame(all_data)
    print(f'{all_data=}')
    print(f'{result_df=}')

    # Если данные собрались
    if not result_df.empty:
        # Превращаем в числа (мусор становится NaN)
        result_df['Количество'] = pd.to_numeric(result_df['Количество'], errors='coerce')

        # Удаляем строки, где количество не смогло превратиться в число
        result_df = result_df.dropna(subset=['Количество'])

        # Если после очистки что-то осталось — группируем и считаем
        if not result_df.empty:
            final_report = result_df.groupby('Блюдо')['Количество'].sum().reset_index()
            # final_report = final_report.sort_values(by='Количество', ascending=False)
            print(f'{final_report=}')
            return final_report

    # Если данных нет или всё удалилось — возвращаем пустую таблицу
    return pd.DataFrame()


if __name__ == '__main__':
    analyze_file()
    # process_files()
