from __future__ import annotations
import customtkinter as ctk
from tkinter import filedialog, messagebox
from pathlib import Path
import threading  # Для работы в фоне
import json
import os

# Импортируем нашу логику
from analyzer import process_all_files, save_report

# 1. Определяем папку для настроек в AppData os.getenv('APPDATA') вернет путь к AppData\Roaming в Windows
app_data_dir = os.getenv('APPDATA', os.path.expanduser('~'))
config_dir = Path(app_data_dir) / "BanquetAnalyzer"

# 2. Создаем папку, если ее еще нет
config_dir.mkdir(parents=True, exist_ok=True)

# 3. Полный путь к файлу конфигурации
CONFIG_FILE = config_dir / "config.json"


def load_config():
    """Загружает настройки из файла в AppData."""
    if CONFIG_FILE.exists():
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                print(json.load(f))
                return json.load(f)
        except Exception as _:
            pass
    return {"default_folder": ""}


def save_config(config):
    """Сохраняет настройки в файл в AppData."""
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, ensure_ascii=False, indent=4)


class App(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Анализ банкетов")
        self.geometry("700x600")
        self.minsize(600, 550)
        ctk.set_appearance_mode("system")
        ctk.set_default_color_theme("blue")

        self.selected_files = []
        self.report_df = None  # Здесь будем хранить готовый отчет

        # --- Элементы UI ---
        self.label_title = ctk.CTkLabel(self, text="Выберите файлы .xlsx", font=ctk.CTkFont(size=18, weight="bold"))
        self.label_title.pack(pady=(20, 10))

        self.btn_select = ctk.CTkButton(self, text="Выбрать файлы…", command=self.select_files)
        self.btn_select.pack(pady=10)

        self.btn_settings = ctk.CTkButton(self, text="⚙️ Настройки", width=100, fg_color="gray",
                                          command=self.open_settings)
        self.btn_settings.pack(pady=(0, 10))

        self.label_status = ctk.CTkLabel(self, text="Файлы не выбраны", text_color="gray")
        self.label_status.pack(pady=(0, 10))

        self.scroll_frame = ctk.CTkScrollableFrame(self, label_text="Выбранные файлы", height=150)
        self.scroll_frame.pack(padx=20, pady=10, fill="both", expand=True)

        # Кнопка "Обработать"
        self.btn_process = ctk.CTkButton(self, text="Обработать", command=self.start_processing, state="disabled")
        self.btn_process.pack(pady=10)

        # Прогресс-бар (скрыт по умолчанию)
        self.progressbar = ctk.CTkProgressBar(self)
        self.progressbar.pack(pady=10, padx=20, fill="x")
        self.progressbar.set(0)
        self.progressbar.pack_forget()  # Скрываем, пока не начали

        # Кнопка "Сохранить отчет" (скрыта по умолчанию)
        self.btn_save = ctk.CTkButton(self, text="Сохранить отчет в Excel", command=self.save_result, fg_color="green")
        self.btn_save.pack(pady=10)
        self.btn_save.pack_forget()

    def select_files(self):
        # Загружаем сохраненный путь
        config = load_config()
        default_dir = config.get("default_folder", "")

        # Если папка существует, открываем диалог в ней. Иначе - где попало.
        initial_dir = default_dir if default_dir and os.path.exists(default_dir) else None

        files = filedialog.askopenfilenames(
            title="Выберите файлы",
            filetypes=[("Excel", "*.xlsx *.xls")],
            initialdir=initial_dir  # <--- Добавили это
        )

        if not files: return

        self.selected_files = [f for f in files if Path(f).suffix.lower() in (".xlsx", ".xls")]
        self._render_file_list()
        self.label_status.configure(text=f"Выбрано файлов: {len(self.selected_files)}", text_color="#2ecc71")
        self.btn_process.configure(state="normal")

        # Скрываем старые результаты, если они были
        self.btn_save.pack_forget()
        self.report_df = None

    def open_settings(self):
        # Создаем новое окно поверх главного
        settings_win = ctk.CTkToplevel(self)
        settings_win.title("Настройки")
        settings_win.geometry("600x200")
        settings_win.attributes("-topmost", True)  # Чтобы окно было поверх всех

        # Загружаем текущие настройки
        config = load_config()

        # Элементы интерфейса окна настроек
        lbl = ctk.CTkLabel(settings_win, text="Папка по умолчанию для файлов Excel:", font=ctk.CTkFont(size=14))
        lbl.pack(pady=(20, 5))

        # Поле ввода для пути
        entry_path = ctk.CTkEntry(settings_win, width=450)
        entry_path.insert(0, config.get("default_folder", ""))
        entry_path.pack(pady=5)

        # Функция выбора папки
        def browse_folder():
            folder = filedialog.askdirectory(title="Выберите папку")
            if folder:
                entry_path.delete(0, 'end')
                entry_path.insert(0, folder)

        # Кнопка "Обзор"
        btn_browse = ctk.CTkButton(settings_win, text="Обзор...", width=100, command=browse_folder)
        btn_browse.pack(pady=5)

        # Функция сохранения и закрытия
        def save_and_close():
            config["default_folder"] = entry_path.get()
            save_config(config)
            settings_win.destroy()
            messagebox.showinfo("Успех", "Настройки сохранены!")

        # Кнопка "Сохранить"
        btn_save = ctk.CTkButton(settings_win, text="Сохранить", fg_color="green", width=150, command=save_and_close)
        btn_save.pack(pady=15)

    def _render_file_list(self):
        for widget in self.scroll_frame.winfo_children():
            widget.destroy()
        for i, path in enumerate(self.selected_files, start=1):
            ctk.CTkLabel(self.scroll_frame, text=f"{i}. {Path(path).name}", anchor="w").pack(fill="x", padx=8)

    # --- ЛОГИКА ОБРАБОТКИ С ИНДИКАТОРОМ ЗАГРУЗКИ ---
    def start_processing(self):
        # Блокируем кнопки, показываем прогресс
        self.btn_process.configure(state="disabled")
        self.btn_select.configure(state="disabled")
        self.label_status.configure(text="Идет обработка файлов...", text_color="orange")

        self.progressbar.pack(pady=10, padx=20, fill="x")
        self.progressbar.start()  # Включаем анимацию загрузки

        # Запускаем обработку в отдельном потоке, чтобы окно не зависло
        thread = threading.Thread(target=self._run_logic)
        thread.start()

    def _run_logic(self):
        """Этот метод выполняется в фоне."""
        try:
            # Вызываем функцию из analyzer.py
            result_df = process_all_files(self.selected_files)

            # Когда готово — передаем результат обратно в главный поток
            self.after(0, self._on_processing_done, result_df)
        except Exception as e:
            self.after(0, self._on_processing_error, str(e))

    def _on_processing_done(self, result):
        """Вызывается, когда фоновая задача успешно завершена."""
        self.progressbar.stop()
        self.progressbar.pack_forget()

        self.btn_process.configure(state="normal")
        self.btn_select.configure(state="normal")

        if result is None:
            self.label_status.configure(text="Не удалось прочитать данные.", text_color="#e74c3c")
            messagebox.showwarning("Ошибка", "Данные не найдены.")
            return

        # Достаем данные и статистику
        self.report_df = result['data']  # Сохраняем только таблицы для дальнейшего экспорта
        self.report_stats = result['stats']
        stats = result['stats']

        # Формируем текст статуса
        success_msg = f"Успешно обработано: {stats['success']} из {stats['total']} файлов."
        self.label_status.configure(text=success_msg, text_color="#2ecc71")

        # Показываем кнопку сохранения
        self.btn_save.pack(pady=10)

        # Проверяем, были ли ошибки при чтении
        if stats['failed']:
            failed_text = "\n".join(stats['failed'])
            messagebox.showwarning(
                "Внимание",
                f"{success_msg}\n\nНе удалось прочитать следующие файлы:\n{failed_text}\n\n(Они были пропущены)"
            )
        else:
            messagebox.showinfo("Успех", f"{success_msg}\nВсе данные успешно обработаны!")

    def _on_processing_error(self, error_msg):
        """Вызывается при ошибке."""
        self.progressbar.stop()
        self.progressbar.pack_forget()
        self.btn_process.configure(state="normal")
        self.btn_select.configure(state="normal")
        self.label_status.configure(text="Ошибка при обработке", text_color="#e74c3c")
        messagebox.showerror("Ошибка", f"Произошла ошибка:\n{error_msg}")

    # --- СОХРАНЕНИЕ ---
    def save_result(self):
        if self.report_df is None: return

        initial_filename = "Отчет_по_банкетам.xlsx"  # Имя по умолчанию

        if hasattr(self, 'report_stats'):
            min_d = self.report_stats.get('min_date_str', '')
            max_d = self.report_stats.get('max_date_str', '')

            if min_d and max_d:
                if min_d == max_d:
                    initial_filename = f"Отчёт_по_банкетам_{min_d}.xlsx"
                else:
                    initial_filename = f"Отчёт_по_банкетам_{min_d}_{max_d}.xlsx"

        save_path = filedialog.asksaveasfilename(
            title="Сохранить отчет",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=initial_filename
        )

        if save_path:
            try:
                save_report(self.report_df, save_path)
                messagebox.showinfo("Успех", f"Отчет успешно сохранен:\n{save_path}")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{e}")


if __name__ == "__main__":
    App().mainloop()
