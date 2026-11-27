"""Checker — утилита проверки Excel-реестров по РСТ Югры.

Проверяет:
  1. Понижающие коэффициенты (одноставочные / двухставочные).
  2. Долю ночной зоны по тарифам (не менее 40%).
  3. Размер субсидии (итог = объём × тариф × коэффициент).

Запуск GUI:        python src/checker.py
Сборка exe:       pyinstaller checker.spec
"""

from __future__ import annotations

import math
import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import List, Tuple

import pandas as pd

# Тип результата проверки: список пар (номер строки, сообщение об ошибке)
Errors = List[Tuple[int, str]]

# Минимально допустимая доля ночной зоны
MIN_NIGHT_SHARE = 0.39999999

# -------------------------------------------------
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# -------------------------------------------------

def col_to_index(col: str) -> int:
    """Преобразует 'A' → 0, 'Z' → 25, 'AA' → 26, '10' → 10 и т.д."""
    col = col.strip()
    if col.isdigit():
        return int(col)
    col = col.upper()
    num = 0
    for c in col:
        num = num * 26 + (ord(c) - ord('A') + 1)
    return num - 1

def safe_float(val) -> float | None:
    """Пытается преобразовать значение ячейки в число, иначе возвращает None."""
    if val is None or (isinstance(val, float) and math.isnan(val)) or str(val).strip() == '':
        return None
    try:
        return float(str(val).replace(',', '.'))
    except (ValueError, TypeError):
        return None

# -------------------------------------------------
# ФУНКЦИИ ПРОВЕРОК
# -------------------------------------------------

def validate_coefficients(df: pd.DataFrame, col1: str, col2: str,
                        start_row: int, val1: float, val2: float) -> Errors:
    """
    Проверяет столбцы:
    - col1 (одноставочный): должно быть val1 (например, 0.033), если присутствует.
    - col2 (двухставочный): должно быть val2 (например, 0.144), если присутствует.
    - Ошибка: если в обоих столбцах одновременно есть валидные значения (val1 и val2).
    - Ошибка: если в обоих столбцах нет валидных значений.
    """
    errors = []
    c1 = col_to_index(col1)
    c2 = col_to_index(col2)

    for idx in range(start_row - 1, len(df)):
        row_num = idx + 1
        v1_raw = df.iloc[idx, c1] if c1 < df.shape[1] else None
        v2_raw = df.iloc[idx, c2] if c2 < df.shape[1] else None

        v1 = safe_float(v1_raw)
        v2 = safe_float(v2_raw)

        # Проверяем, являются ли значения валидными
        is_v1_valid = v1 == val1
        is_v2_valid = v2 == val2

        # Если в обоих столбцах есть валидные значения -> ошибка
        if is_v1_valid and is_v2_valid:
            errors.append((row_num, f"Строка {row_num}: Оба столбца содержат валидные значения (одностав.={v1}, двухстав.={v2}). Это недопустимо."))

        # Если ни в одном из столбцов нет валидных значений -> ошибка
        elif not is_v1_valid and not is_v2_valid:
            # Оба значения отсутствуют или неверны
            reason1 = f"({v1}) ≠ {val1}" if v1 is not None else "пусто/не число"
            reason2 = f"({v2}) ≠ {val2}" if v2 is not None else "пусто/не число"
            errors.append((row_num, f"Строка {row_num}: Ни одно из значений не является валидным. Одност.={reason1}, Двухст.={reason2}"))

        # Если только v1 валидно, а v2 нет -> OK (не ошибка)
        # Если только v2 валидно, а v1 нет -> OK (не ошибка)

        # Не проверяем случаи, где значение есть, но не совпадает с ожидаемым,
        # потому что они покрываются общими условиями выше.
        # Однако, если валидное значение есть в одном столбце, а в другом его нет или оно неверное - это нормально.

    return errors

def validate_zones_by_tariffs(df: pd.DataFrame, day_tariff_col: str, night_tariff_col: str,
                            single_col: str, start_row: int) -> Tuple[Errors, set]:
    """Проверяет долю ночной зоны по тарифам (должна быть >= 40%).

    Возвращает пару: список ошибок и множество номеров строк с
    некорректным ночным тарифом (пустым/нулевым или дающим нулевую сумму).
    """
    errors = []
    # Множество строк, где ночной тариф <= 0 или пуст
    invalid_night_tariff_rows = set()

    day_cols = [col.strip() for col in day_tariff_col.split(',')]
    c_days = [col_to_index(col) for col in day_cols]
    c_night = col_to_index(night_tariff_col)
    c_single = col_to_index(single_col)

    for idx in range(start_row - 1, len(df)):
        row_num = idx + 1

        # Пропускаем строку, если стоит пометка "одноставочный" (значение в single_col не пустое)
        single = df.iloc[idx, c_single] if c_single < df.shape[1] else None
        if not pd.isna(single) and str(single).strip() != '':
            continue

        # Собираем значения дневных тарифов
        day_values = []
        for c in c_days:
            if c < df.shape[1]:
                val = safe_float(df.iloc[idx, c])
                if val is not None:
                    day_values.append(val)

        # Пропускаем, если дневные тарифы отсутствуют
        if not day_values:
            continue

        # Сумма дневных тарифов
        day_sum = sum(day_values)

        # Пропускаем, если сумма дневных тарифов равна 0
        if day_sum == 0:
            continue

        # Получаем значение ночного тарифа
        night_val = safe_float(df.iloc[idx, c_night]) if c_night < df.shape[1] else None

        # Проверяем, является ли ночной тариф пустым или нулевым (отрицательные теперь разрешены)
        # Ошибка, если night_val is None (пусто) или night_val == 0
        if night_val is None or night_val == 0:
            error_msg = f"Строка {row_num}: Ночной тариф равен 0 или пуст"
            errors.append((row_num, error_msg))
            invalid_night_tariff_rows.add(row_num)
            continue  # строка непригодна для проверки доли

        # Если мы здесь, значит night_val != 0 и не пустое (может быть отрицательным)
        total = day_sum + night_val

        # Проверка на деление на ноль при вычислении доли
        if total == 0:
            error_msg = f"Строка {row_num}: Сумма дневного и ночного тарифов равна нулю, невозможно вычислить долю."
            errors.append((row_num, error_msg))
            # Также добавляем в список, т.к. для дальнейших расчётов (например, субсидий) строка непригодна
            invalid_night_tariff_rows.add(row_num)
            continue  # строка непригодна для проверки доли

        night_share = night_val / total

        if night_share < MIN_NIGHT_SHARE:
            errors.append((row_num, f"Строка {row_num}: Доля ночной зоны по тарифам = {night_share:.2%} < 40%"))

    # Возвращаем как ошибки, так и список строк с некорректным ночным тарифом (пустым, нулевым или приводящим к делению на ноль)
    return errors, invalid_night_tariff_rows


def validate_subsidies(df: pd.DataFrame, total_col: str,
                       single_vol: str, single_tar: str, single_coeff: str,
                       dual_day_v: str, dual_day_t: str,
                       dual_night_v: str, dual_night_t: str, dual_coeff: str,
                       start_row: int, ignore_negative: bool = False,
                       tolerance: float = 0.001,
                       rows_with_invalid_night_tariff: set | None = None) -> Errors:
    """
    Добавлен аргумент rows_with_invalid_night_tariff: set of row numbers.
    """
    errors = []

    c_total = col_to_index(total_col)
    c_sv = col_to_index(single_vol)
    c_st = col_to_index(single_tar)
    c_sc = col_to_index(single_coeff)
    c_dv = col_to_index(dual_day_v)
    c_dt = col_to_index(dual_day_t)
    c_nv = col_to_index(dual_night_v)
    c_nt = col_to_index(dual_night_t)
    c_dc = col_to_index(dual_coeff)

    if rows_with_invalid_night_tariff is None:
        rows_with_invalid_night_tariff = set()

    for idx in range(start_row - 1, len(df)):
        row_num = idx + 1

        # Пропускаем строку, если ночной тариф там был некорректен (<=0 или пуст)
        if row_num in rows_with_invalid_night_tariff:
            continue

        total = safe_float(df.iloc[idx, c_total]) if c_total < df.shape[1] else None
        if total is None:
            continue

        # --- Старая логика ---
        sv_val = safe_float(df.iloc[idx, c_sv]) if c_sv < df.shape[1] else None
        st_val = safe_float(df.iloc[idx, c_st]) if c_st < df.shape[1] else None

        if sv_val is not None and st_val is not None:
            coeff_val = safe_float(df.iloc[idx, c_sc]) if c_sc < df.shape[1] else 1.0
            calculated = sv_val * st_val * (coeff_val if coeff_val is not None else 1.0)
        else:
            dv_val = safe_float(df.iloc[idx, c_dv]) if c_dv < df.shape[1] else 0.0
            dt_val = safe_float(df.iloc[idx, c_dt]) if c_dt < df.shape[1] else 0.0
            nv_val = safe_float(df.iloc[idx, c_nv]) if c_nv < df.shape[1] else 0.0
            nt_val = safe_float(df.iloc[idx, c_nt]) if c_nt < df.shape[1] else 0.0
            coeff_val = safe_float(df.iloc[idx, c_dc]) if c_dc < df.shape[1] else 1.0

            calculated = ((dv_val if dv_val is not None else 0.0) * (dt_val if dt_val is not None else 0.0) +
                          (nv_val if nv_val is not None else 0.0) * (nt_val if nt_val is not None else 0.0)) * \
                         (coeff_val if coeff_val is not None else 1.0)

        if ignore_negative:
            comparison_ok = math.isclose(abs(total), abs(calculated), abs_tol=tolerance)
        else:
            comparison_ok = math.isclose(total, calculated, abs_tol=tolerance)

        if not comparison_ok:
            errors.append((row_num, f"Строка {row_num}: Итог ({total:.3f}) ≠ расчёту ({calculated:.3f})"))

    return errors

# -------------------------------------------------
# ГРАФИЧЕСКИЙ ИНТЕРФЕЙС
# -------------------------------------------------

class App:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        root.title("Проверка Excel по РСТ Югры")
        root.geometry("800x900")
        root.resizable(True, True)

        # Переменные
        self.file_path = tk.StringVar()
        self.out_path = tk.StringVar(value="report.txt")
        self.start_row = tk.IntVar(value=32)
        self.ignore_negative = tk.BooleanVar()
        self.tolerance = tk.DoubleVar(value=0.001)
        self.show_advanced = tk.BooleanVar(value=False)

        # Переменные столбцов
        self.col_coef1 = tk.StringVar(value="N")
        self.col_coef2 = tk.StringVar(value="O")
        self.val1 = tk.DoubleVar(value=0.033)
        self.val2 = tk.DoubleVar(value=0.144)

        self.day_tariff_cols = tk.StringVar(value="H,I")
        self.night_tariff_col = tk.StringVar(value="J")
        self.single_col = tk.StringVar(value="G")

        self.total_col = tk.StringVar(value="R")
        self.s_vol = tk.StringVar(value="G")
        self.s_tar = tk.StringVar(value="K")
        self.s_coeff = tk.StringVar(value="N")
        self.d_day_vol = tk.StringVar(value="H")
        self.d_day_tar = tk.StringVar(value="L")
        self.d_night_vol = tk.StringVar(value="J")
        self.d_night_tar = tk.StringVar(value="M")
        self.d_coeff = tk.StringVar(value="O")

        self.create_widgets()

    def create_widgets(self):
        # Выбор файла
        tk.Label(self.root, text="Файл Excel:", font=("Arial", 10, "bold")).pack(anchor="w", padx=10, pady=(10, 0))
        file_frame = tk.Frame(self.root)
        file_frame.pack(fill="x", padx=10, pady=2)
        tk.Entry(file_frame, textvariable=self.file_path, state="readonly", font=("Consolas", 9)).pack(side="left", fill="x", expand=True)
        tk.Button(file_frame, text="Выбрать...", command=self.browse_file, width=10).pack(side="right", padx=(5, 0))

        # Кнопка "Дополнительно"
        tk.Checkbutton(self.root, text="Показать расширенные настройки", variable=self.show_advanced,
                       command=self.toggle_advanced, font=("Arial", 9)).pack(anchor="w", padx=10, pady=5)

        self.advanced_frame = tk.Frame(self.root)
        self.create_advanced_widgets()
        self.advanced_frame.pack_forget()

        # Кнопка "Проверить"
        tk.Button(self.root, text="Проверить", command=self.run_check,
                  bg="#4CAF50", fg="white", font=("Arial", 10, "bold"), height=2).pack(pady=15, padx=20, fill="x")

        # Лог
        tk.Label(self.root, text="Журнал выполнения:", font=("Arial", 10, "bold")).pack(anchor="w", padx=10, pady=(10, 0))
        self.log = tk.Text(self.root, height=10, font=("Consolas", 9))
        self.log.pack(fill="both", expand=True, padx=10, pady=(0, 10))

    def create_advanced_widgets(self):
        for widget in self.advanced_frame.winfo_children():
            widget.destroy()

        # ===== БАЗОВЫЕ НАСТРОЙКИ =====
        tk.Label(self.advanced_frame, text="Базовые параметры", font=("Arial", 9, "bold")).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0,5))
        tk.Label(self.advanced_frame, text="Начальная строка:").grid(row=1, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.start_row, width=10).grid(row=1, column=1, sticky="w", padx=5)
        tk.Label(self.advanced_frame, text="Файл отчёта:").grid(row=2, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.out_path, width=30).grid(row=2, column=1, sticky="w", padx=5)

        # ===== КОЭФФИЦИЕНТЫ =====
        ttk.Separator(self.advanced_frame, orient="horizontal").grid(row=3, column=0, columnspan=2, sticky="ew", pady=8)
        tk.Label(self.advanced_frame, text="Коэффициенты", font=("Arial", 9, "bold")).grid(row=4, column=0, columnspan=2, sticky="w", pady=(0,5))
        tk.Label(self.advanced_frame, text="Пониж. коэф. (одностав.):").grid(row=5, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.col_coef1, width=8).grid(row=5, column=1, sticky="w", padx=5)
        tk.Label(self.advanced_frame, text="Пониж. коэф. (двухстав.):").grid(row=6, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.col_coef2, width=8).grid(row=6, column=1, sticky="w", padx=5)
        tk.Label(self.advanced_frame, text="Необходимое значение одностав. коэф.:").grid(row=7, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.val1, width=10).grid(row=7, column=1, sticky="w", padx=5)
        tk.Label(self.advanced_frame, text="Необходимое значение двухстав. коэф.:").grid(row=8, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.val2, width=10).grid(row=8, column=1, sticky="w", padx=5)

        # ===== ЗОНЫ ПО ТАРИФАМ =====
        ttk.Separator(self.advanced_frame, orient="horizontal").grid(row=9, column=0, columnspan=2, sticky="ew", pady=8)
        tk.Label(self.advanced_frame, text="Зоны по тарифам", font=("Arial", 9, "bold")).grid(row=10, column=0, columnspan=2, sticky="w", pady=(0,5))
        tk.Label(self.advanced_frame, text="Объём Дневная зона (через запятую):").grid(row=11, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.day_tariff_cols, width=15).grid(row=11, column=1, sticky="w", padx=5)
        tk.Label(self.advanced_frame, text="Объём Ночная зона:").grid(row=12, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.night_tariff_col, width=8).grid(row=12, column=1, sticky="w", padx=5)
        tk.Label(self.advanced_frame, text="Объём одноставочный:").grid(row=13, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.single_col, width=8).grid(row=13, column=1, sticky="w", padx=5)

        # ===== СУБСИДИИ =====
        ttk.Separator(self.advanced_frame, orient="horizontal").grid(row=14, column=0, columnspan=2, sticky="ew", pady=8)
        tk.Label(self.advanced_frame, text="Субсидии", font=("Arial", 9, "bold")).grid(row=15, column=0, columnspan=2, sticky="w", pady=(0,5))
        tk.Label(self.advanced_frame, text="Размер субсидии:").grid(row=16, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.total_col, width=8).grid(row=16, column=1, sticky="w", padx=5)
        tk.Label(self.advanced_frame, text="Одноставочный: Объём / Тариф / Коэффициент:").grid(row=17, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.s_vol, width=5).grid(row=17, column=1, sticky="w", padx=(0,3))
        tk.Entry(self.advanced_frame, textvariable=self.s_tar, width=5).grid(row=17, column=1, padx=(45,3))
        tk.Entry(self.advanced_frame, textvariable=self.s_coeff, width=5).grid(row=17, column=1, padx=(90,0))
        tk.Label(self.advanced_frame, text="Двухставочный: День Объём / День Тариф / Ночь Объём / Ночь Тариф /диф. Коэффициент:").grid(row=18, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.d_day_vol, width=5).grid(row=18, column=1, sticky="w", padx=(0,3))
        tk.Entry(self.advanced_frame, textvariable=self.d_day_tar, width=5).grid(row=18, column=1, padx=(45,3))
        tk.Entry(self.advanced_frame, textvariable=self.d_night_vol, width=5).grid(row=18, column=1, padx=(90,3))
        tk.Entry(self.advanced_frame, textvariable=self.d_night_tar, width=5).grid(row=18, column=1, padx=(135,3))
        tk.Entry(self.advanced_frame, textvariable=self.d_coeff, width=5).grid(row=18, column=1, padx=(180,0))
        tk.Checkbutton(self.advanced_frame, text="Игнорировать знак минус", variable=self.ignore_negative).grid(row=19, column=0, columnspan=2, sticky="w", pady=5)
        tk.Label(self.advanced_frame, text="Допуск сравнения:").grid(row=20, column=0, sticky="w")
        tk.Entry(self.advanced_frame, textvariable=self.tolerance, width=10).grid(row=20, column=1, sticky="w", padx=5)

    def toggle_advanced(self):
        if self.show_advanced.get():
            self.advanced_frame.pack(fill="x", padx=10, pady=(0, 10))
        else:
            self.advanced_frame.pack_forget()

    def browse_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if path:
            self.file_path.set(path)
            self.out_path.set(os.path.splitext(path)[0] + "_report.txt")

    def log_message(self, msg):
        self.log.insert(tk.END, msg + "\n")
        self.log.see(tk.END)
        self.root.update()

    def run_check(self):
        if not self.file_path.get():
            messagebox.showerror("Ошибка", "Выберите файл Excel!")
            return

        try:
            self.log.delete(1.0, tk.END)
            self.log_message("[INFO] Запуск проверки...")

            df = pd.read_excel(self.file_path.get(), header=None, dtype=str)
            self.log_message(f"[OK] Загружено {len(df)} строк")

            # Выполняем проверки
            err1 = validate_coefficients(
                df, self.col_coef1.get(), self.col_coef2.get(),
                self.start_row.get(), self.val1.get(), self.val2.get()
            )
            
            # Теперь validate_zones_by_tariffs возвращает два значения
            err2_list, invalid_night_rows_set = validate_zones_by_tariffs(
                df, self.day_tariff_cols.get(), self.night_tariff_col.get(),
                self.single_col.get(), self.start_row.get()
            )
            
            # Передаём множество строк с некорректным ночным тарифом в validate_subsidies
            err3 = validate_subsidies(
                df, self.total_col.get(),
                self.s_vol.get(), self.s_tar.get(), self.s_coeff.get(),
                self.d_day_vol.get(), self.d_day_tar.get(),
                self.d_night_vol.get(), self.d_night_tar.get(),
                self.d_coeff.get(),
                self.start_row.get(),
                ignore_negative=self.ignore_negative.get(),
                tolerance=self.tolerance.get(),
                rows_with_invalid_night_tariff=invalid_night_rows_set
            )

            # all_errors собирает только ошибки, а не вспомогательные данные
            all_errors = sorted(err1 + err2_list + err3, key=lambda x: x[0])
            out_file = self.out_path.get()

            with open(out_file, "w", encoding="utf-8") as f:
                if not all_errors:
                    f.write("✅ Ошибок не обнаружено.\n")
                    self.log_message("[OK] Ошибок не обнаружено.")
                else:
                    f.write(f"ОТЧЁТ ОБ ОШИБКАХ\nФайл: {os.path.basename(self.file_path.get())}\n\n")
                    if err1:
                        f.write(f"--- Коэффициенты ({len(err1)}) ---\n")
                        for _, msg in err1:
                            f.write(msg + "\n")
                    if err2_list:
                        f.write(f"\n--- Доля ночной зоны по тарифам ({len(err2_list)}) ---\n")
                        for _, msg in err2_list:
                            f.write(msg + "\n")
                    if err3:
                        f.write(f"\n--- Субсидии ({len(err3)}) ---\n")
                        for _, msg in err3:
                            f.write(msg + "\n")
                    self.log_message(f"[ERROR] Найдено ошибок: {len(all_errors)}")

            self.log_message(f"[OK] Отчёт сохранён: {out_file}")
            messagebox.showinfo("Проверка завершена", f"Результат сохранён в:\n{out_file}")

        except Exception as e:
            error_msg = f"[ERROR] {str(e)}"
            self.log_message(error_msg)
            messagebox.showerror("Ошибка", str(e))

# -------------------------------------------------
# ЗАПУСК
# -------------------------------------------------

def main():
    root = tk.Tk()
    app = App(root)
    root.mainloop()

if __name__ == "__main__":
    main()