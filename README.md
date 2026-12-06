# 🍽️ Banquet Analyzer (Анализатор банкетов)

Программа для автоматизации сбора, обработки и анализа данных из Excel-файлов с расписанием банкетов и корпоративов. Извлекает информацию из документов и формирует сводный отчёт в Excel.

## ✨ Возможности
- **GUI**: выбор файлов, прогресс-бар, статистика обработки.
- **Настройки**: кнопка ⚙️ для выбора папки по умолчанию (сохраняется в `AppData/Roaming/BanquetAnalyzer/config.json`).
- **Фоновый парсинг**: обработка в отдельном потоке, окно не зависает.
- **Умный парсинг**: дата, тип (банкет/корпоратив), гости, сумма, блюда и напитки.
- **Сводные таблицы**: группировка по дням, автоматическое скрытие пустых строк (если банкетов/корпоративов не было).
- **Excel-экспорт**: три листа («Общее», «Кухня», «Бар») с автоформатированием (ширина колонок, границы, переносы, дни недели).
- **Отказоустойчивость**: программа не падает при битых файлах, выводит список пропущенных.
- **Очистка настроек**: скрипт `clear_settings.py` удаляет сохранённый путь из `AppData`.

## 🛠️ Технологии
Python 3.8+ (сборка под 32-bit Windows), Pandas, OpenPyXL, CustomTkinter, Threading, Pillow.

## 📂 Структура проекта

- `FrontWin.py` — графический интерфейс приложения (точка входа).
- `analyzer.py` — ядро логики (парсинг файлов, обработка данных, генерация отчетов и сохранение).
- `clear_settings.py` — вспомогательный скрипт для ручного удаления пути для файла config.json.
- `pyproject.toml` / `uv.lock` — конфигурация окружения и зависимостей.

## 🚀 Установка и запуск

1. Клонируйте репозиторий:
   ```bash
   git clone https://github.com/Nick648/Banquet-Analyzer.git
   cd Banquet-Analyzer
2. Создайте и активируйте виртуальное окружение (рекомендуется):
   ```bash
   python -m venv .venv
   # Для Windows:
   .\.venv\Scripts\activate
   # Для macOS/Linux:
   # source .venv/bin/activate
3. Установите необходимые зависимости::
   ```bash
   pip install pandas openpyxl customtkinter
4. Запустите приложение:
   ```bash
   python FrontWin.py
5. *Можно собрать .exe файл:
   ```bash
   pip install pyinstaller
   pyinstaller --noconfirm --onefile --windowed --icon="files/dme_15023.ico" --collect-all customtkinter --exclude-module matplotlib --exclude-module scipy --exclude-module seaborn --exclude-module pandas.tests --name "BanquetAnalyzer" FrontWin.py