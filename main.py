import os
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from auditor_core import RtkModelAuditor


class RtkAppGUI:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Калькулятор и аудитор РТК / РТ Лабс")
        self.root.geometry("720x520")
        self.root.resizable(False, False)

        self.selected_file_path = tk.StringVar()

        # Блок 1: Выбор файла
        frame_file = tk.LabelFrame(root, text="1. Исходный Excel-файл для проверки (необязательно)", padx=10, pady=10)
        frame_file.pack(fill="x", padx=15, pady=10)

        entry_file = tk.Entry(frame_file, textvariable=self.selected_file_path, width=65, state="readonly")
        entry_file.pack(side="left", padx=(0, 10))

        btn_browse = tk.Button(frame_file, text="Выбрать Excel-файл...", command=self.choose_file, bg="#E1E1E1")
        btn_browse.pack(side="left")

        # Блок 2: Ввод сумм
        frame_inputs = tk.LabelFrame(root, text="2. Входные параметры для расчета (руб. без НДС)", padx=10, pady=10)
        frame_inputs.pack(fill="x", padx=15, pady=5)

        tk.Label(frame_inputs, text="Сумма ГК без НДС:").grid(row=0, column=0, sticky="w", pady=5)
        self.entry_rev = tk.Entry(frame_inputs, width=25)
        self.entry_rev.insert(0, "1000000")
        self.entry_rev.grid(row=0, column=1, padx=10, pady=5)

        tk.Label(frame_inputs, text="ФОТ ДЗО без НДС:").grid(row=1, column=0, sticky="w", pady=5)
        self.entry_fot = tk.Entry(frame_inputs, width=25)
        self.entry_fot.insert(0, "602697.94")
        self.entry_fot.grid(row=1, column=1, padx=10, pady=5)

        # Кнопка запуска
        btn_run = tk.Button(
            root,
            text="Рассчитать и сформировать Excel-отчет",
            command=self.process,
            bg="#2F5597",
            fg="white",
            font=("Arial", 10, "bold"),
            pady=8
        )
        btn_run.pack(fill="x", padx=15, pady=10)

        # Блок 3: Окно вывода результатов
        frame_log = tk.LabelFrame(root, text="Результаты проверки и аудита", padx=10, pady=10)
        frame_log.pack(fill="both", expand=True, padx=15, pady=(0, 15))

        self.log_box = scrolledtext.ScrolledText(frame_log, height=12, font=("Consolas", 9))
        self.log_box.pack(fill="both", expand=True)

    def choose_file(self):
        file_path = filedialog.askopenfilename(
            title="Выберите Excel-файл калькулятора",
            filetypes=(("Файлы Excel", "*.xlsx"), ("Все файлы", "*.*"))
        )
        if file_path:
            self.selected_file_path.set(file_path)

    def process(self):
        try:
            j5_val = float(self.entry_rev.get().replace(" ", "").replace(",", "."))
            k18_val = float(self.entry_fot.get().replace(" ", "").replace(",", "."))
        except ValueError:
            messagebox.showerror("Ошибка ввода", "Введите корректные числа в поля сумм.")
            return

        source_path = self.selected_file_path.get()
        auditor = RtkModelAuditor(source_path)

        calc_data = auditor.run_all_calculations(j5_val, k18_val)
        found_errors = auditor.audit_excel_errors()

        save_dir = os.path.dirname(source_path) if source_path else os.getcwd()
        output_path = os.path.join(save_dir, "Отчет_Калькулятор_РТК.xlsx")

        try:
            auditor.save_report_to_excel(calc_data, found_errors, output_path)
        except PermissionError:
            messagebox.showerror("Файл открыт", "Закройте файл 'Отчет_Калькулятор_РТК.xlsx' в Excel и повторите.")
            return

        self.log_box.delete("1.0", tk.END)
        self.log_box.insert(tk.END, f"Готово! Отчет сохранен:\n{output_path}\n\n")
        self.log_box.insert(tk.END, f"Найдено нестыковок в файле: {len(found_errors)} шт.\n")
        self.log_box.insert(tk.END, "-" * 65 + "\n")

        for idx, (err_type, sheet, coord, desc) in enumerate(found_errors, 1):
            self.log_box.insert(tk.END, f"{idx}. [{err_type} | Лист: {sheet} | {coord}]\n   -> {desc}\n\n")

        messagebox.showinfo("Успешно", "Расчет завершен!\nФайл отчета сохранен рядом с исходным файлом.")


if __name__ == "__main__":
    main_window = tk.Tk()
    app = RtkAppGUI(main_window)
    main_window.mainloop()