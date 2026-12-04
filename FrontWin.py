import customtkinter as ctk
from tkinter import filedialog, messagebox
from pathlib import Path
import threading  # Для работы в фоне

# Импортируем нашу логику
from analyzer import process_all_files, save_report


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
        files = filedialog.askopenfilenames(title="Выберите файлы", filetypes=[("Excel", "*.xlsx *.xls")])
        if not files: return

        self.selected_files = [f for f in files if Path(f).suffix.lower() in (".xlsx", ".xls")]
        self._render_file_list()
        self.label_status.configure(text=f"Выбрано файлов: {len(self.selected_files)}", text_color="#2ecc71")
        self.btn_process.configure(state="normal")

        # Скрываем старые результаты, если они были
        self.btn_save.pack_forget()
        self.report_df = None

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

        save_path = filedialog.asksaveasfilename(
            title="Сохранить отчет",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="Отчет_по_банкетам.xlsx"
        )

        if save_path:
            try:
                save_report(self.report_df, save_path)
                messagebox.showinfo("Успех", f"Отчет успешно сохранен:\n{save_path}")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{e}")


if __name__ == "__main__":
    App().mainloop()
