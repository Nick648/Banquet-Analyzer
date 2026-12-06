import os
import shutil
from pathlib import Path


def clear_app_settings():
    # 1. Получаем путь к папке AppData\Roaming
    app_data_dir = os.getenv('APPDATA', os.path.expanduser('~'))

    # 2. Формируем путь к папке с настройками (должно совпадать с тем, что во FrontWin.py)
    config_dir = Path(app_data_dir) / "BanquetAnalyzer"

    print(f"Ищем настройки по пути: {config_dir}")

    # 3. Проверяем, существует ли папка
    if config_dir.exists() and config_dir.is_dir():
        try:
            # Удаляем папку со всем содержимым (включая config.json)
            shutil.rmtree(config_dir)
            print("✅ Папка с настройками и файл config.json успешно удалены!")
        except Exception as e:
            print(f"❌ Ошибка при удалении: {e}")
            print("Возможно, программа 'Анализ банкетов' сейчас запущена. Закройте её и попробуйте снова.")
    else:
        print("ℹ️ Папка с настройками не найдена (возможно, она уже удалена или вы еще не сохраняли настройки).")


if __name__ == "__main__":
    clear_app_settings()
    # Пауза, чтобы окно консоли не закрылось сразу после выполнения
    input("\nНажмите Enter, чтобы выйти...")
