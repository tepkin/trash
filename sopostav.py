import customtkinter as ctk
from tkinter import filedialog, messagebox
import threading
import os
import json
from datetime import datetime, date
import warnings

warnings.filterwarnings("ignore")

# ==========================================================
# ИМПОРТ ДВИЖКОВ С FALLBACK
# ==========================================================

try:
    import polars as pl
    HAS_POLARS = True
    POLARS_VERSION = getattr(pl, "__version__", "unknown")
except Exception:
    HAS_POLARS = False
    POLARS_VERSION = None

try:
    from python_calamine import CalamineWorkbook
    HAS_CALAMINE = True
except Exception:
    HAS_CALAMINE = False

try:
    import pandas as pd
    import numpy as np
    HAS_PANDAS = True
except Exception:
    HAS_PANDAS = False

try:
    import xlsxwriter
    HAS_XLSXWRITER = True
except Exception:
    HAS_XLSXWRITER = False


# Технический лимит Excel. Всё, что выше, автоматически уходит в CSV.
EXCEL_MAX_ROWS = 1_048_576

# Компенсация ошибок двоичной арифметики при сравнении с допуском.
# Используется ТОЛЬКО внутри формулы сравнения, никогда не выводится.
TOL_EPS = 1e-9

# ==========================================================
# ШИРИНЫ КОЛОНОК СЕТКИ ВО ВКЛАДКЕ "СТОЛБЦЫ" (пиксели)
# ==========================================================
COL_W_NAME = 340
COL_W_TYPE = 90
COL_W_KEY = 70
COL_W_EXCL = 90
COL_W_IGNORE = 70
COL_W_EXTRA = 180


# ==========================================================
# КОНФИГУРАЦИЯ СТОЛБЦОВ
# ==========================================================

class ColumnConfig:
    def __init__(self, name, dtype):
        self.name = name
        self.dtype = dtype

        # Ключевой столбец для сопоставления строк
        self.is_key = ctk.BooleanVar(value=False)

        # Полностью исключить столбец из результата
        self.exclude = ctk.BooleanVar(value=False)

        # Не участвует в сравнении, но остаётся в результате
        self.ignore_compare = ctk.BooleanVar(value=False)

        # Допуск для чисел (StringVar, чтобы пустой ввод не ронял программу).
        # Пользователь вводит ОДНО положительное число.
        # Логика: |значение1 - значение2| <= допуск, знак разности не важен.
        self.number_tolerance = ctk.StringVar(value="0.0")

        # Для дат: игнорировать время
        self.ignore_time = ctk.BooleanVar(value=False)


# ==========================================================
# ОСНОВНОЕ ПРИЛОЖЕНИЕ
# ==========================================================

class ExcelComparatorApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Excel Comparator Pro v6.7")
        self.geometry("1150x860")
        self.minsize(1050, 760)

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        # Пути
        self.file1_path = ctk.StringVar()
        self.file2_path = ctk.StringVar()
        self.output_path = ctk.StringVar()

        # Формат результата: excel / csv
        self.output_format = ctk.StringVar(value="excel")

        # Общие опции
        self.ignore_case = ctk.BooleanVar(value=False)
        self.ignore_whitespace = ctk.BooleanVar(value=True)
        self.treat_empty_as_equal = ctk.BooleanVar(value=True)

        # Служебное
        self.column_configs = []
        self.df1_columns = []
        self.df2_columns = []
        self.last_result_df = None
        self.last_stats = None
        self.presets = self.load_presets()

        self.setup_ui()

    # ==========================================================
    # ПРЕСЕТЫ
    # ==========================================================

    def load_presets(self):
        preset_file = "comparator_presets.json"
        if os.path.exists(preset_file):
            try:
                with open(preset_file, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        return {}

    def save_presets_to_file(self):
        try:
            with open("comparator_presets.json", "w", encoding="utf-8") as f:
                json.dump(self.presets, f, ensure_ascii=False, indent=2)
        except Exception as e:
            self.log(f"Не удалось сохранить пресеты: {e}")

    def get_current_settings(self):
        return {
            "ignore_case": self.ignore_case.get(),
            "ignore_whitespace": self.ignore_whitespace.get(),
            "treat_empty_as_equal": self.treat_empty_as_equal.get(),
            "columns": {
                cfg.name: {
                    "is_key": cfg.is_key.get(),
                    "exclude": cfg.exclude.get(),
                    "ignore_compare": cfg.ignore_compare.get(),
                    "number_tolerance": self._get_tolerance(cfg),
                    "ignore_time": cfg.ignore_time.get(),
                }
                for cfg in self.column_configs
            },
        }

    def apply_settings(self, settings):
        self.ignore_case.set(settings.get("ignore_case", False))
        self.ignore_whitespace.set(settings.get("ignore_whitespace", True))
        self.treat_empty_as_equal.set(settings.get("treat_empty_as_equal", True))

        cols_settings = settings.get("columns", {})

        for cfg in self.column_configs:
            if cfg.name in cols_settings:
                s = cols_settings[cfg.name]

                cfg.is_key.set(s.get("is_key", False))
                cfg.exclude.set(s.get("exclude", False))
                cfg.ignore_compare.set(s.get("ignore_compare", False))
                cfg.number_tolerance.set(str(s.get("number_tolerance", 0.0)))
                cfg.ignore_time.set(s.get("ignore_time", False))

    # ==========================================================
    # UI
    # ==========================================================

    def setup_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.tabview = ctk.CTkTabview(self)
        self.tabview.grid(row=0, column=0, sticky="nsew", padx=15, pady=15)

        self.tab_files = self.tabview.add("Файлы")
        self.tab_columns = self.tabview.add("Столбцы")
        self.tab_options = self.tabview.add("Опции")
        self.tab_run = self.tabview.add("Запуск")

        self.setup_files_tab()
        self.setup_columns_tab()
        self.setup_options_tab()
        self.setup_run_tab()

    def setup_files_tab(self):
        tab = self.tab_files
        tab.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            tab,
            text="Выбор файлов",
            font=ctk.CTkFont(size=22, weight="bold"),
        ).grid(row=0, column=0, pady=(20, 10))

        engine_text = "Локальная обработка больших файлов."
        if HAS_POLARS:
            engine_text += f"\nДоступен быстрый движок Polars {POLARS_VERSION}."
        else:
            engine_text += "\nДля ускорения рекомендуется установить: polars, fastexcel."

        ctk.CTkLabel(
            tab,
            text=engine_text,
            font=ctk.CTkFont(size=12),
            text_color="gray",
            justify="center",
        ).grid(row=1, column=0, pady=(0, 20))

        files_frame = ctk.CTkFrame(tab)
        files_frame.grid(row=2, column=0, sticky="ew", padx=20, pady=10)
        files_frame.grid_columnconfigure(1, weight=1)

        # Файл 1
        ctk.CTkLabel(
            files_frame,
            text="Первый файл:",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).grid(row=0, column=0, sticky="w", padx=15, pady=(15, 5))

        ctk.CTkEntry(
            files_frame,
            textvariable=self.file1_path,
            placeholder_text="Путь к первому файлу...",
        ).grid(row=1, column=0, columnspan=2, sticky="ew", padx=15, pady=(0, 5))

        ctk.CTkButton(
            files_frame,
            text="Выбрать файл 1",
            width=180,
            command=self._on_browse_file1,
        ).grid(row=1, column=2, padx=15, pady=(0, 5))

        # Файл 2
        ctk.CTkLabel(
            files_frame,
            text="Второй файл:",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).grid(row=2, column=0, sticky="w", padx=15, pady=(15, 5))

        ctk.CTkEntry(
            files_frame,
            textvariable=self.file2_path,
            placeholder_text="Путь ко второму файлу...",
        ).grid(row=3, column=0, columnspan=2, sticky="ew", padx=15, pady=(0, 5))

        ctk.CTkButton(
            files_frame,
            text="Выбрать файл 2",
            width=180,
            command=self._on_browse_file2,
        ).grid(row=3, column=2, padx=15, pady=(0, 5))

        # Результат
        ctk.CTkLabel(
            files_frame,
            text="Результат:",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).grid(row=4, column=0, sticky="w", padx=15, pady=(15, 5))

        ctk.CTkEntry(
            files_frame,
            textvariable=self.output_path,
            placeholder_text="Путь для сохранения...",
        ).grid(row=5, column=0, columnspan=2, sticky="ew", padx=15, pady=(0, 5))

        ctk.CTkButton(
            files_frame,
            text="Сохранить как...",
            width=180,
            command=self.browse_save_file,
        ).grid(row=5, column=2, padx=15, pady=(0, 5))

        # Формат результата
        ctk.CTkLabel(
            files_frame,
            text="Формат результата:",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).grid(row=6, column=0, sticky="w", padx=15, pady=(15, 0))

        format_frame = ctk.CTkFrame(files_frame, fg_color="transparent")
        format_frame.grid(row=7, column=0, columnspan=3, sticky="w", padx=15, pady=(0, 15))

        ctk.CTkRadioButton(
            format_frame,
            text="Excel (2 листа: Сводка + Сравнение)",
            variable=self.output_format,
            value="excel",
            command=self._on_output_format_change,
        ).pack(side="left", padx=(0, 20))

        ctk.CTkRadioButton(
            format_frame,
            text="CSV (2 файла: Сводка + Сравнение)",
            variable=self.output_format,
            value="csv",
            command=self._on_output_format_change,
        ).pack(side="left")

        # Информация о файлах
        self.info_frame = ctk.CTkFrame(tab)
        self.info_frame.grid(row=3, column=0, sticky="ew", padx=20, pady=10)
        self.info_frame.grid_columnconfigure((0, 1), weight=1)

        self.info_label_1 = ctk.CTkLabel(
            self.info_frame,
            text="Файл 1: не выбран",
            font=ctk.CTkFont(size=12),
            anchor="w",
        )
        self.info_label_1.grid(row=0, column=0, sticky="w", padx=15, pady=10)

        self.info_label_2 = ctk.CTkLabel(
            self.info_frame,
            text="Файл 2: не выбран",
            font=ctk.CTkFont(size=12),
            anchor="w",
        )
        self.info_label_2.grid(row=1, column=0, sticky="w", padx=15, pady=10)

    # ==========================================================
    # ВКЛАДКА "СТОЛБЦЫ" (фиксированная сетка + закреплённая шапка)
    # ==========================================================

    def _configure_columns_grid(self, frame):
        """
        Единая сетка колонок для шапки и для строк.
        grid_columnconfigure принимает только minsize/pad/uniform/weight.
        """
        frame.grid_columnconfigure(0, minsize=COL_W_NAME, weight=0)
        frame.grid_columnconfigure(1, minsize=COL_W_TYPE, weight=0)
        frame.grid_columnconfigure(2, minsize=COL_W_KEY, weight=0)
        frame.grid_columnconfigure(3, minsize=COL_W_EXCL, weight=0)
        frame.grid_columnconfigure(4, minsize=COL_W_IGNORE, weight=0)
        frame.grid_columnconfigure(5, minsize=COL_W_EXTRA, weight=1)

    def setup_columns_tab(self):
        tab = self.tab_columns
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_rowconfigure(4, weight=1)

        ctk.CTkLabel(
            tab,
            text="Настройка столбцов",
            font=ctk.CTkFont(size=22, weight="bold"),
        ).grid(row=0, column=0, pady=(20, 10))

        ctk.CTkLabel(
            tab,
            text=(
                "Ключ — по столбцу идёт сопоставление строк.\n"
                "Исключить — столбец не попадает в результат.\n"
                "Игнор — столбец виден в результате, но не влияет на сравнение.\n"
                "Допуск ± — одно положительное число; сравнивается модуль разности |v1 - v2|.\n"
                "Δ в ячейке показывается только там, где значения различаются,\n"
                "но строка сошлась благодаря допуску."
            ),
            font=ctk.CTkFont(size=12),
            text_color="gray",
            justify="center",
        ).grid(row=1, column=0, pady=(0, 15))

        # Пресеты
        presets_frame = ctk.CTkFrame(tab)
        presets_frame.grid(row=2, column=0, sticky="ew", padx=20, pady=(0, 10))
        presets_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(presets_frame, text="Пресеты:").grid(row=0, column=0, padx=10, pady=10)

        self.preset_combo = ctk.CTkComboBox(
            presets_frame,
            values=["— не выбрано —"] + list(self.presets.keys()),
            width=240,
        )
        self.preset_combo.grid(row=0, column=1, padx=5, pady=10)
        self.preset_combo.set("— не выбрано —")

        ctk.CTkButton(
            presets_frame,
            text="Загрузить",
            width=100,
            command=self.load_preset,
        ).grid(row=0, column=2, padx=5, pady=10)

        ctk.CTkButton(
            presets_frame,
            text="Сохранить как...",
            width=130,
            command=self.save_preset,
        ).grid(row=0, column=3, padx=5, pady=10)

        ctk.CTkButton(
            presets_frame,
            text="Удалить",
            width=70,
            command=self.delete_preset,
        ).grid(row=0, column=4, padx=(5, 10), pady=10)

        # ЗАКРЕПЛЁННАЯ ШАПКА: находится НАД прокручиваемой областью
        self.columns_header = ctk.CTkFrame(tab, fg_color=("gray85", "gray25"))
        self.columns_header.grid(row=3, column=0, sticky="ew", padx=20, pady=(0, 4))
        self._configure_columns_grid(self.columns_header)

        ctk.CTkLabel(
            self.columns_header,
            text="Название столбца",
            font=ctk.CTkFont(weight="bold"),
            width=COL_W_NAME,
            anchor="w",
        ).grid(row=0, column=0, padx=(10, 5), pady=8, sticky="w")

        ctk.CTkLabel(
            self.columns_header,
            text="Тип",
            font=ctk.CTkFont(weight="bold"),
            width=COL_W_TYPE,
        ).grid(row=0, column=1, pady=8)

        ctk.CTkLabel(
            self.columns_header,
            text="Ключ",
            font=ctk.CTkFont(weight="bold"),
            width=COL_W_KEY,
        ).grid(row=0, column=2, pady=8)

        ctk.CTkLabel(
            self.columns_header,
            text="Исключить",
            font=ctk.CTkFont(weight="bold"),
            width=COL_W_EXCL,
        ).grid(row=0, column=3, pady=8)

        ctk.CTkLabel(
            self.columns_header,
            text="Игнор",
            font=ctk.CTkFont(weight="bold"),
            width=COL_W_IGNORE,
        ).grid(row=0, column=4, pady=8)

        ctk.CTkLabel(
            self.columns_header,
            text="Допуск / время",
            font=ctk.CTkFont(weight="bold"),
            anchor="w",
        ).grid(row=0, column=5, padx=(10, 5), pady=8, sticky="w")

        # Прокручиваемая область со строками (без шапки внутри)
        self.columns_container = ctk.CTkScrollableFrame(tab)
        self.columns_container.grid(row=4, column=0, sticky="nsew", padx=20, pady=(0, 10))

        # Быстрые действия
        quick_frame = ctk.CTkFrame(tab)
        quick_frame.grid(row=5, column=0, sticky="ew", padx=20, pady=(0, 10))

        ctk.CTkLabel(quick_frame, text="Быстрые действия:").pack(side="left", padx=10)

        ctk.CTkButton(
            quick_frame,
            text="Снять все ключи",
            width=130,
            command=self.clear_all_keys,
        ).pack(side="left", padx=5)

        self.columns_count_label = ctk.CTkLabel(
            tab,
            text="Столбцов: 0 | Ключей выбрано: 0",
            font=ctk.CTkFont(size=12),
            text_color="gray",
        )
        self.columns_count_label.grid(row=6, column=0, pady=(0, 10))

    def setup_options_tab(self):
        tab = self.tab_options
        tab.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            tab,
            text="Опции сравнения",
            font=ctk.CTkFont(size=22, weight="bold"),
        ).grid(row=0, column=0, pady=(20, 20))

        general_frame = ctk.CTkFrame(tab)
        general_frame.grid(row=1, column=0, sticky="ew", padx=20, pady=10)
        general_frame.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            general_frame,
            text="Общие настройки",
            font=ctk.CTkFont(size=15, weight="bold"),
        ).grid(row=0, column=0, sticky="w", padx=15, pady=(15, 10))

        ctk.CTkCheckBox(
            general_frame,
            text="Игнорировать регистр (A = a)",
            variable=self.ignore_case,
        ).grid(row=1, column=0, sticky="w", padx=15, pady=5)

        ctk.CTkCheckBox(
            general_frame,
            text="Игнорировать лишние пробелы",
            variable=self.ignore_whitespace,
        ).grid(row=2, column=0, sticky="w", padx=15, pady=5)

        ctk.CTkCheckBox(
            general_frame,
            text="Считать пустые значения равными",
            variable=self.treat_empty_as_equal,
        ).grid(row=3, column=0, sticky="w", padx=15, pady=(5, 15))

        ctk.CTkLabel(
            tab,
            text=(
                "Результат всегда содержит два блока:\n"
                "1. Сводка — общая статистика и расхождения по столбцам.\n"
                "2. Сравнение — полный результат сопоставления.\n\n"
                "Заливка строк в Excel:\n"
                "красная — есть расхождения, жёлтая — только в одном файле,\n"
                "без заливки — сошлось.\n\n"
                "Допуск по столбцу (математика):\n"
                "пользователь вводит ОДНО положительное число, например 0.01.\n"
                "Алгоритм считает модуль разности: |значение1 - значение2|.\n"
                "Разность -0.01 и +0.01 — это одно и то же отклонение 0.01.\n"
                "Если модуль <= допуска — сошлось, иначе — расхождение.\n\n"
                "Показ Δ в ячейке:\n"
                "Δ выводится ТОЛЬКО когда значения различаются, но строка сошлась\n"
                "благодаря допуску (разница уложилась в допуск).\n"
                "При расхождении выводится только 'v1 -> v2' без Δ.\n"
                "Для столбцов без допуска Δ не выводится никогда."
            ),
            font=ctk.CTkFont(size=12),
            text_color="gray",
            justify="left",
        ).grid(row=2, column=0, sticky="w", padx=25, pady=(20, 0))

    def setup_run_tab(self):
        tab = self.tab_run
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_rowconfigure(4, weight=1)

        ctk.CTkLabel(
            tab,
            text="Запуск сравнения",
            font=ctk.CTkFont(size=22, weight="bold"),
        ).grid(row=0, column=0, pady=(20, 15))

        self.start_button = ctk.CTkButton(
            tab,
            text="НАЧАТЬ СРАВНЕНИЕ",
            font=ctk.CTkFont(size=18, weight="bold"),
            height=60,
            command=self.start_comparison,
        )
        self.start_button.grid(row=1, column=0, sticky="ew", padx=30, pady=15)

        self.progress_bar = ctk.CTkProgressBar(tab)
        self.progress_bar.grid(row=2, column=0, sticky="ew", padx=30, pady=(0, 10))
        self.progress_bar.set(0)

        self.status_label = ctk.CTkLabel(
            tab,
            text="Готов к работе",
            font=ctk.CTkFont(size=13),
            text_color="gray",
        )
        self.status_label.grid(row=3, column=0, pady=(0, 15))

        log_frame = ctk.CTkFrame(tab)
        log_frame.grid(row=4, column=0, sticky="nsew", padx=30, pady=10)
        log_frame.grid_columnconfigure(0, weight=1)
        log_frame.grid_rowconfigure(1, weight=1)

        ctk.CTkLabel(
            log_frame,
            text="Журнал",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, sticky="w", padx=15, pady=(15, 5))

        self.log_text = ctk.CTkTextbox(
            log_frame,
            height=170,
            font=ctk.CTkFont(size=11),
        )
        self.log_text.grid(row=1, column=0, sticky="nsew", padx=15, pady=(0, 15))

        self.stats_frame = ctk.CTkFrame(tab)
        self.stats_frame.grid(row=5, column=0, sticky="ew", padx=30, pady=(0, 15))
        self.stats_frame.grid_columnconfigure((0, 1, 2, 3), weight=1)

        self.stats_labels = {}

        stats_items = [
            ("total", "Всего", "0", "#4472C4"),
            ("matches", "Сошлось", "0", "#006100"),
            ("mismatches", "Расхождения", "0", "#9C0006"),
            ("missing", "Только в одном", "0", "#9C6500"),
        ]

        for idx, (key, title, default, color) in enumerate(stats_items):
            stat_card = ctk.CTkFrame(self.stats_frame)
            stat_card.grid(row=0, column=idx, sticky="ew", padx=5, pady=10)

            ctk.CTkLabel(
                stat_card,
                text=title,
                font=ctk.CTkFont(size=11),
                text_color="gray",
            ).pack(pady=(10, 5))

            value_label = ctk.CTkLabel(
                stat_card,
                text=default,
                font=ctk.CTkFont(size=22, weight="bold"),
                text_color=color,
            )
            value_label.pack(pady=(0, 10))

            self.stats_labels[key] = value_label

    # ==========================================================
    # UI HELPERS
    # ==========================================================

    def _on_browse_file1(self):
        self.browse_file(self.file1_path, is_first=True)

    def _on_browse_file2(self):
        self.browse_file(self.file2_path, is_first=False)

    def _on_output_format_change(self):
        path = self.output_path.get()
        if not path:
            return

        base, _ = os.path.splitext(path)
        if self.output_format.get() == "csv":
            self.output_path.set(base + ".csv")
        else:
            self.output_path.set(base + ".xlsx")

    def log(self, message):
        try:
            timestamp = datetime.now().strftime("%H:%M:%S")
            self.after(0, self._log_ui, f"[{timestamp}] {message}")
        except Exception:
            pass

    def _log_ui(self, message):
        if not hasattr(self, "log_text"):
            return
        try:
            self.log_text.insert("end", message + "\n")
            self.log_text.see("end")
        except Exception:
            pass

    def update_status(self, message, color="gray"):
        try:
            self.after(0, self._update_status_ui, message, color)
        except Exception:
            pass

    def _update_status_ui(self, message, color):
        if hasattr(self, "status_label"):
            self.status_label.configure(text=message, text_color=color)

    def _get_tolerance(self, cfg):
        """
        Читает допуск из поля ввода.
        Поддерживает запятую и точку: "0,01" и "0.01" = 0.01.
        Пустое или некорректное значение = 0.0 (допуск не задан).
        """
        try:
            raw = str(cfg.number_tolerance.get()).strip().replace(",", ".")
            if not raw:
                return 0.0
            return float(raw)
        except Exception:
            return 0.0

    def _format_list_for_summary(self, values):
        if not values:
            return "—"

        if len(values) <= 20:
            return ", ".join(values)

        return ", ".join(values[:20]) + f" ... (+{len(values) - 20})"

    # ==========================================================
    # ВЫБОР ФАЙЛОВ
    # ==========================================================

    def browse_file(self, variable, is_first=False):
        filename = filedialog.askopenfilename(
            title="Выберите Excel файл",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
        )

        if not filename:
            return

        variable.set(filename)

        if not self.output_path.get():
            base = os.path.splitext(filename)[0]
            if self.output_format.get() == "csv":
                self.output_path.set(f"{base}_результат.csv")
            else:
                self.output_path.set(f"{base}_результат.xlsx")

        try:
            self.log(f"Чтение структуры: {os.path.basename(filename)}")
            columns, dtypes = self.read_file_structure(filename)

            if is_first:
                self.df1_columns = columns
                self.info_label_1.configure(
                    text=f"Файл 1: {os.path.basename(filename)} | {len(columns)} столбцов"
                )
                self.build_column_configs(columns, dtypes)
            else:
                self.df2_columns = columns
                self.info_label_2.configure(
                    text=f"Файл 2: {os.path.basename(filename)} | {len(columns)} столбцов"
                )

                if set(self.df1_columns) != set(columns):
                    missing_in_2 = set(self.df1_columns) - set(columns)
                    missing_in_1 = set(columns) - set(self.df1_columns)

                    msg = "Столбцы отличаются!\n"
                    if missing_in_2:
                        msg += f"Нет в файле 2: {sorted(missing_in_2)}\n"
                    if missing_in_1:
                        msg += f"Нет в файле 1: {sorted(missing_in_1)}"

                    self.log(msg)
                    messagebox.showwarning("Разная структура", msg)

            self.log(f"Обнаружено столбцов: {len(columns)}")

        except Exception as e:
            self.log(f"Ошибка чтения: {e}")
            messagebox.showerror("Ошибка", f"Не удалось прочитать файл:\n{e}")

    def browse_save_file(self):
        if self.output_format.get() == "csv":
            filename = filedialog.asksaveasfilename(
                title="Сохранить результат",
                defaultextension=".csv",
                filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
            )
        else:
            filename = filedialog.asksaveasfilename(
                title="Сохранить результат",
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
            )

        if filename:
            self.output_path.set(filename)

    # ==========================================================
    # ЧТЕНИЕ СТРУКТУРЫ И ДАННЫХ
    # ==========================================================

    def _infer_dtype_from_values(self, values):
        """
        Определяет тип столбца по фактическим значениям (Python-объектам).
        Используется для Calamine-превью, чтобы в exe типы были корректными
        и поле "Допуск" появлялось у числовых столбцов.
        """
        has_num = False
        has_date = False
        has_bool = False
        has_str = False

        for v in values:
            if v is None:
                continue
            if isinstance(v, bool):
                has_bool = True
            elif isinstance(v, (int, float)):
                has_num = True
            elif hasattr(v, "strftime"):
                has_date = True
            elif isinstance(v, str):
                if v.strip() != "":
                    has_str = True
            else:
                has_str = True

        if has_date:
            return "date"
        if has_num and not has_str:
            return "number"
        if has_bool and not has_str and not has_num:
            return "bool"
        return "string"

    def read_file_structure(self, filepath):
        """
        Читает только структуру файла: заголовки и приблизительные типы.
        """
        if HAS_POLARS:
            try:
                try:
                    df = pl.read_excel(filepath, n_rows=50)
                except TypeError:
                    df = pl.read_excel(filepath, infer_schema_length=50)

                columns = df.columns
                dtypes = {col: self._polars_dtype_to_str(df[col].dtype) for col in columns}
                return columns, dtypes
            except Exception as e:
                self.log(f"Polars preview: {e}")

        if HAS_CALAMINE:
            try:
                wb = CalamineWorkbook.from_path(filepath)
                sheet = wb.get_sheet_by_index(0)
                data = sheet.to_python()

                if data:
                    headers = [str(h) for h in data[0]]
                    rows = data[1:101]

                    dtypes = {}
                    for i, col in enumerate(headers):
                        col_values = [
                            (r[i] if i < len(r) else None) for r in rows
                        ]
                        dtypes[col] = self._infer_dtype_from_values(col_values)

                    return headers, dtypes
            except Exception as e:
                self.log(f"Calamine preview: {e}")

        if HAS_PANDAS:
            try:
                df = pd.read_excel(filepath, nrows=50, engine="openpyxl")
                columns = list(df.columns)
                dtypes = {col: self._pandas_dtype_to_str(df[col].dtype) for col in columns}
                return columns, dtypes
            except Exception as e:
                self.log(f"Pandas preview: {e}")

        raise RuntimeError("Не удалось прочитать структуру файла ни одним из движков")

    def _polars_dtype_to_str(self, dtype):
        dtype_str = str(dtype).lower()

        if "int" in dtype_str or "float" in dtype_str or "decimal" in dtype_str:
            return "number"

        if "date" in dtype_str or "time" in dtype_str:
            return "date"

        if "bool" in dtype_str:
            return "bool"

        return "string"

    def _pandas_dtype_to_str(self, dtype):
        if pd.api.types.is_numeric_dtype(dtype):
            return "number"

        if pd.api.types.is_datetime64_any_dtype(dtype):
            return "date"

        if pd.api.types.is_bool_dtype(dtype):
            return "bool"

        return "string"

    def _normalize_numeric_columns(self, df):
        """
        Calamine возвращает ВСЕ числа как float (1700100912.0).
        Здесь столбцы, где все значения целочисленные, приводятся к int,
        чтобы в отчёте и в ключах не было хвоста ".0".
        """
        for col in df.columns:
            s = df[col]

            if s.dtype == np.float64:
                vals = s.dropna()
                if len(vals) > 0:
                    arr = vals.to_numpy()
                    if np.all(np.mod(arr, 1) == 0) and np.max(np.abs(arr)) < 9e15:
                        df[col] = s.astype("int64")

            elif s.dtype == object:
                kind = pd.api.types.infer_dtype(s, skipna=True)
                if kind in ("integer", "floating", "mixed-integer-float"):
                    num = pd.to_numeric(s, errors="coerce")
                    vals = num.dropna()
                    if len(vals) > 0:
                        arr = vals.to_numpy()
                        if np.all(np.mod(arr, 1) == 0) and np.max(np.abs(arr)) < 9e15:
                            df[col] = num.astype("int64")
                        else:
                            df[col] = num

        return df

    def fast_read_excel(self, filepath):
        """
        Читает Excel максимально быстро с несколькими стратегиями.
        """
        # 1. Polars
        if HAS_POLARS:
            try:
                df = pl.read_excel(filepath)
                return df, "polars"
            except Exception as e:
                self.log(f"Polars ошибка: {e}")
                self.log("Совет: pip install fastexcel")

        # 2. Calamine -> pandas (+ нормализация целых чисел)
        if HAS_CALAMINE and HAS_PANDAS:
            try:
                wb = CalamineWorkbook.from_path(filepath)
                sheet = wb.get_sheet_by_index(0)
                data = sheet.to_python()

                if not data:
                    raise ValueError("Пустой лист")

                headers = data[0]
                rows = data[1:]

                df = pd.DataFrame(rows, columns=headers)
                df = self._normalize_numeric_columns(df)
                return df, "calamine"
            except Exception as e:
                self.log(f"Calamine ошибка: {e}")

        # 3. Pandas + openpyxl
        if HAS_PANDAS:
            try:
                df = pd.read_excel(filepath, engine="openpyxl")
                return df, "pandas+openpyxl"
            except Exception as e:
                self.log(f"Pandas ошибка: {e}")

        raise RuntimeError(
            "Не удалось прочитать файл.\n"
            "Установи: pip install polars fastexcel python-calamine pandas openpyxl"
        )

    # ==========================================================
    # СТОЛБЦЫ
    # ==========================================================

    def build_column_configs(self, columns, dtypes):
        self.column_configs = []

        for col in columns:
            cfg = ColumnConfig(col, dtypes.get(col, "string"))
            self.column_configs.append(cfg)

        self.update_columns_list()

    def update_columns_list(self):
        # Шапка находится ВНЕ контейнера, поэтому очищаем все строки целиком
        for widget in self.columns_container.winfo_children():
            widget.destroy()

        type_names = {
            "string": "строка",
            "number": "число",
            "date": "дата",
            "bool": "логический",
        }

        for idx, cfg in enumerate(self.column_configs):
            row_frame = ctk.CTkFrame(self.columns_container, fg_color="transparent")
            row_frame.grid(row=idx, column=0, sticky="ew")
            self._configure_columns_grid(row_frame)

            # Название
            ctk.CTkLabel(
                row_frame,
                text=cfg.name,
                font=ctk.CTkFont(size=12),
                anchor="w",
                justify="left",
                width=COL_W_NAME,
                wraplength=COL_W_NAME - 10,
            ).grid(row=0, column=0, padx=(10, 5), pady=6, sticky="w")

            # Тип
            ctk.CTkLabel(
                row_frame,
                text=type_names.get(cfg.dtype, "?"),
                font=ctk.CTkFont(size=11),
                text_color="gray",
                width=COL_W_TYPE,
            ).grid(row=0, column=1, pady=6)

            # Ключ
            ctk.CTkCheckBox(
                row_frame,
                text="",
                variable=cfg.is_key,
                width=24,
                checkbox_width=22,
                checkbox_height=22,
                command=self.update_columns_count,
            ).grid(row=0, column=2, pady=6)

            # Исключить
            ctk.CTkCheckBox(
                row_frame,
                text="",
                variable=cfg.exclude,
                width=24,
                checkbox_width=22,
                checkbox_height=22,
                command=self.update_columns_count,
            ).grid(row=0, column=3, pady=6)

            # Игнор
            ctk.CTkCheckBox(
                row_frame,
                text="",
                variable=cfg.ignore_compare,
                width=24,
                checkbox_width=22,
                checkbox_height=22,
                command=self.update_columns_count,
            ).grid(row=0, column=4, pady=6)

            # Допуск для чисел
            if cfg.dtype == "number":
                tol_frame = ctk.CTkFrame(row_frame, fg_color="transparent")
                tol_frame.grid(row=0, column=5, padx=(10, 5), pady=6, sticky="w")

                ctk.CTkLabel(
                    tol_frame,
                    text="Допуск ±:",
                    font=ctk.CTkFont(size=10),
                    text_color="gray",
                ).pack(side="left", padx=(0, 3))

                ctk.CTkEntry(
                    tol_frame,
                    textvariable=cfg.number_tolerance,
                    width=70,
                    height=25,
                ).pack(side="left")

            # Игнор времени для дат
            if cfg.dtype == "date":
                ctk.CTkCheckBox(
                    row_frame,
                    text="игнорировать время",
                    variable=cfg.ignore_time,
                    width=150,
                    font=ctk.CTkFont(size=10),
                ).grid(row=0, column=5, padx=(10, 5), pady=6, sticky="w")

        self.update_columns_count()

    def update_columns_count(self):
        keys_count = sum(1 for cfg in self.column_configs if cfg.is_key.get())
        total = len(self.column_configs)
        self.columns_count_label.configure(
            text=f"Столбцов: {total} | Ключей выбрано: {keys_count}"
        )

    def clear_all_keys(self):
        for cfg in self.column_configs:
            cfg.is_key.set(False)
        self.update_columns_count()

    # ==========================================================
    # ПРЕСЕТЫ UI
    # ==========================================================

    def load_preset(self):
        name = self.preset_combo.get()

        if name == "— не выбрано —" or name not in self.presets:
            messagebox.showinfo("Инфо", "Выберите пресет из списка")
            return

        self.apply_settings(self.presets[name])
        self.update_columns_list()
        self.log(f"Загружен пресет: {name}")

    def save_preset(self):
        dialog = ctk.CTkInputDialog(
            text="Введите имя пресета:",
            title="Сохранение пресета",
        )
        name = dialog.get_input()

        if not name:
            return

        self.presets[name] = self.get_current_settings()
        self.save_presets_to_file()

        self.preset_combo.configure(values=["— не выбрано —"] + list(self.presets.keys()))
        self.preset_combo.set(name)

        self.log(f"Пресет сохранён: {name}")

    def delete_preset(self):
        name = self.preset_combo.get()

        if name == "— не выбрано —" or name not in self.presets:
            return

        if messagebox.askyesno("Удаление", f"Удалить пресет '{name}'?"):
            del self.presets[name]
            self.save_presets_to_file()

            self.preset_combo.configure(values=["— не выбрано —"] + list(self.presets.keys()))
            self.preset_combo.set("— не выбрано —")

            self.log(f"Пресет удалён: {name}")

    # ==========================================================
    # ВАЛИДАЦИЯ
    # ==========================================================

    def validate_inputs(self):
        if not self.file1_path.get() or not self.file2_path.get():
            messagebox.showerror("Ошибка", "Выберите оба файла!")
            return False

        if not self.output_path.get():
            messagebox.showerror("Ошибка", "Укажите путь для результата!")
            return False

        for p in [self.file1_path.get(), self.file2_path.get()]:
            if not os.path.exists(p):
                messagebox.showerror("Ошибка", f"Файл не найден:\n{p}")
                return False

        keys = [cfg.name for cfg in self.column_configs if cfg.is_key.get()]
        if not keys:
            messagebox.showerror("Ошибка", "Выберите хотя бы один ключевой столбец!")
            return False

        return True

    # ==========================================================
    # ЗАПУСК СРАВНЕНИЯ
    # ==========================================================

    def start_comparison(self):
        if not self.validate_inputs():
            return

        self.start_button.configure(state="disabled", text="Обработка...")
        self.progress_bar.set(0)
        self.log_text.delete("1.0", "end")
        self.tabview.set("Запуск")

        thread = threading.Thread(target=self.compare_files, daemon=True)
        thread.start()

    def compare_files(self):
        import time

        start_time = time.time()

        try:
            self.log("Начало сравнения...")
            self.update_status("Загрузка файлов...", "orange")

            t0 = time.time()
            df1, engine1 = self.fast_read_excel(self.file1_path.get())
            t1 = time.time()
            self.log(f"Файл 1: {len(df1):,} строк за {t1 - t0:.2f}с (движок: {engine1})")

            t0 = time.time()
            df2, engine2 = self.fast_read_excel(self.file2_path.get())
            t2 = time.time()
            self.log(f"Файл 2: {len(df2):,} строк за {t2 - t0:.2f}с (движок: {engine2})")

            # Если у столбца задан допуск > 0, флаг "Игнор" снимаем:
            # сравнение должно идти по допуску, а не отключаться.
            for cfg in self.column_configs:
                if self._get_tolerance(cfg) > 0 and cfg.ignore_compare.get():
                    cfg.ignore_compare.set(False)
                    self.log(
                        f"Столбец {cfg.name}: задан допуск — флаг «Игнор» снят автоматически"
                    )

            # Распределение столбцов по ролям
            key_cols = [
                cfg.name for cfg in self.column_configs
                if cfg.is_key.get()
            ]

            excluded_cols = [
                cfg.name for cfg in self.column_configs
                if cfg.exclude.get() and not cfg.is_key.get()
            ]

            compare_cols = [
                cfg.name for cfg in self.column_configs
                if not cfg.is_key.get()
                and not cfg.exclude.get()
                and not cfg.ignore_compare.get()
            ]

            ignored_cols = [
                cfg.name for cfg in self.column_configs
                if not cfg.is_key.get()
                and not cfg.exclude.get()
                and cfg.ignore_compare.get()
            ]

            cfg_by_name = {cfg.name: cfg for cfg in self.column_configs}

            self.log(f"Ключей: {len(key_cols)}")
            self.log(f"Сравниваемых столбцов: {len(compare_cols)}")
            self.log(f"Игнорируемых столбцов: {len(ignored_cols)}")
            self.log(f"Исключённых столбцов: {len(excluded_cols)}")

            tolerances = [
                f"{cfg.name}=±{self._get_tolerance(cfg):g}"
                for cfg in self.column_configs
                if self._get_tolerance(cfg) > 0
            ]
            if tolerances:
                self.log(f"Допуски: {', '.join(tolerances)}")
                self.log(
                    "Логика допуска: |значение1 - значение2| <= допуск; "
                    "знак разности (+/-) не учитывается. "
                    "Δ выводится только для строк, сошедшихся благодаря допуску."
                )

            self.after(0, lambda: self.progress_bar.set(0.1))

            use_polars = (
                HAS_POLARS
                and isinstance(df1, pl.DataFrame)
                and isinstance(df2, pl.DataFrame)
            )

            # Если один файл прочитался как pandas, а второй как polars,
            # приводим к pandas для совместимости.
            if not use_polars:
                if HAS_POLARS and isinstance(df1, pl.DataFrame):
                    df1 = df1.to_pandas()
                if HAS_POLARS and isinstance(df2, pl.DataFrame):
                    df2 = df2.to_pandas()

            if use_polars:
                result_df, stats = self.compare_with_polars(
                    df1=df1,
                    df2=df2,
                    key_cols=key_cols,
                    compare_cols=compare_cols,
                    ignored_cols=ignored_cols,
                    cfg_by_name=cfg_by_name,
                )
                stats["engine"] = "Polars"
            else:
                result_df, stats = self.compare_with_pandas(
                    df1=df1,
                    df2=df2,
                    key_cols=key_cols,
                    compare_cols=compare_cols,
                    ignored_cols=ignored_cols,
                    cfg_by_name=cfg_by_name,
                )
                stats["engine"] = "Pandas"

            stats["key_cols"] = key_cols
            stats["compare_cols"] = compare_cols
            stats["ignored_cols"] = ignored_cols
            stats["excluded_cols"] = excluded_cols
            stats["tolerances"] = tolerances

            self.last_result_df = result_df
            self.last_stats = stats

            self.update_status("Сохранение отчёта...", "orange")
            saved_paths = self.save_report(result_df, stats)

            elapsed = time.time() - start_time

            self.after(
                0,
                lambda: self.stats_labels["total"].configure(text=f"{stats['total']:,}"),
            )
            self.after(
                0,
                lambda: self.stats_labels["matches"].configure(text=f"{stats['matches']:,}"),
            )
            self.after(
                0,
                lambda: self.stats_labels["mismatches"].configure(text=f"{stats['mismatches']:,}"),
            )
            self.after(
                0,
                lambda: self.stats_labels["missing"].configure(text=f"{stats['missing']:,}"),
            )

            self.log(f"Готово за {elapsed:.2f}с!")
            self.log(
                f"Сошлось: {stats['matches']:,} | "
                f"Расхождения: {stats['mismatches']:,} | "
                f"Только в одном: {stats['missing']:,}"
            )

            self.after(0, lambda: self.update_status(f"Завершено за {elapsed:.2f}с", "green"))
            self.after(0, lambda: self.progress_bar.set(1.0))

            self.after(
                0,
                lambda e=elapsed, s=stats, p=saved_paths: self._show_success(e, s, p),
            )

        except Exception as e:
            import traceback

            err_msg = f"{str(e)}\n{traceback.format_exc()}"
            self.log(f"Ошибка: {err_msg}")

            self.after(0, lambda: self.update_status("Ошибка", "red"))
            self.after(0, lambda msg=str(e): self._show_error(msg))

        finally:
            self.after(
                0,
                lambda: self.start_button.configure(state="normal", text="НАЧАТЬ СРАВНЕНИЕ"),
            )

    def _show_success(self, elapsed, stats, saved_paths):
        msg = (
            f"Сравнение завершено за {elapsed:.2f}с!\n\n"
            f"Всего: {stats['total']:,}\n"
            f"Сошлось: {stats['matches']:,}\n"
            f"Расхождения: {stats['mismatches']:,}\n"
            f"Только в одном: {stats['missing']:,}"
        )

        if saved_paths:
            msg += "\n\nСохранено:\n" + "\n".join(saved_paths)

        messagebox.showinfo("Успех", msg)

    def _show_error(self, msg):
        messagebox.showerror("Ошибка", f"Произошла ошибка:\n{msg}")

    # ==========================================================
    # ПРИВЕДЕНИЕ КЛЮЧЕЙ К СТРОКЕ (БЕЗ ХВОСТА ".0")
    # ==========================================================

    def _polars_key_str_expr(self, col_name):
        """
        Строковое представление ключа для Polars.
        Целочисленный float (1700100912.0) пишется как "1700100912",
        обычный float (72.5) — как "72.5".
        """
        f = pl.col(col_name).cast(pl.Float64, strict=False)
        int_like = f.is_not_null() & (f == f.round(0))

        return (
            pl.when(int_like)
            .then(f.round(0).cast(pl.Int64).cast(pl.Utf8))
            .otherwise(pl.col(col_name).cast(pl.Utf8))
            .fill_null("")
        )

    def _pandas_key_series(self, s):
        """
        Строковое представление ключа для pandas.
        Целочисленный float пишется без ".0".
        """
        if pd.api.types.is_float_dtype(s):
            ints = s.round(0)
            mask = s.notna() & (s == ints)
            tmp = s.astype(object)
            tmp.loc[mask] = ints[mask].astype("int64")
            return tmp.fillna("").astype(str)

        return s.fillna("").astype(str)

    # ==========================================================
    # СРАВНЕНИЕ: POLARS
    # ==========================================================

    def compare_with_polars(self, df1, df2, key_cols, compare_cols, ignored_cols, cfg_by_name):
        import time

        t0 = time.time()
        self.update_status("Подготовка данных (Polars)...", "orange")
        self.log("Используем Polars")

        dup_col = "__cmp_dup_num"
        key_col = "__cmp_key"
        in_f1_col = "__cmp_in_f1"
        in_f2_col = "__cmp_in_f2"

        keep_cols = list(dict.fromkeys(key_cols + compare_cols + ignored_cols))

        missing_keys_1 = [c for c in key_cols if c not in df1.columns]
        missing_keys_2 = [c for c in key_cols if c not in df2.columns]

        if missing_keys_1 or missing_keys_2:
            raise ValueError(
                f"Не найдены ключевые столбцы.\n"
                f"Файл 1: {missing_keys_1}\n"
                f"Файл 2: {missing_keys_2}"
            )

        # Оставляем только нужные столбцы
        df1 = df1.select([c for c in keep_cols if c in df1.columns])
        df2 = df2.select([c for c in keep_cols if c in df2.columns])

        # Если какого-то столбца нет в одном из файлов, добавляем пустой
        for c in keep_cols:
            if c not in df1.columns:
                df1 = df1.with_columns(pl.lit(None).alias(c))
            if c not in df2.columns:
                df2 = df2.with_columns(pl.lit(None).alias(c))

        # Приводим ключи к строкам "умно" (без ".0" у целых)
        for c in key_cols:
            df1 = df1.with_columns(self._polars_key_str_expr(c).alias(c))
            df2 = df2.with_columns(self._polars_key_str_expr(c).alias(c))

        # Сортировка
        self.log("Сортировка файлов по ключевым столбцам...")
        df1 = df1.sort(key_cols, maintain_order=True)
        df2 = df2.sort(key_cols, maintain_order=True)

        # Нумерация дубликатов ключей
        self.log("Нумерация дубликатов ключей...")

        def add_dup_num(df):
            try:
                return df.with_columns(
                    (pl.int_range(0, pl.len()).over(key_cols) + 1).alias(dup_col)
                )
            except Exception:
                try:
                    return df.with_columns(
                        (pl.arange(0, pl.len()).over(key_cols) + 1).alias(dup_col)
                    )
                except Exception:
                    return df.with_columns(
                        pl.col(key_cols[0]).cum_count().over(key_cols).alias(dup_col)
                    )

        df1 = add_dup_num(df1)
        df2 = add_dup_num(df2)

        # Составной ключ
        def make_composite(df):
            parts = [pl.col(c).cast(pl.Utf8).fill_null("") for c in key_cols]
            parts.append(pl.col(dup_col).cast(pl.Utf8))
            return df.with_columns(
                pl.concat_str(parts, separator="|").alias(key_col)
            )

        df1 = make_composite(df1)
        df2 = make_composite(df2)

        df1 = df1.with_columns(pl.lit(1).alias(in_f1_col))
        df2 = df2.with_columns(pl.lit(1).alias(in_f2_col))

        self.log("Сопоставление строк по составному ключу...")
        try:
            merged = df1.join(
                df2,
                on=key_col,
                how="full",
                suffix="_ф2",
                coalesce=True,
            )
        except Exception:
            merged = df1.join(
                df2,
                on=key_col,
                how="outer",
                suffix="_ф2",
                coalesce=True,
            )

        self.log(f"Join выполнен за {time.time() - t0:.2f}с")
        self.log(f"Результат: {len(merged):,} строк")

        # Принудительная коалесценция ключей: значение берётся
        # из файла 1, а если строки там нет — из файла 2.
        for c in key_cols:
            v2 = f"{c}_ф2"
            if v2 in merged.columns:
                merged = merged.with_columns(
                    pl.coalesce(pl.col(c), pl.col(v2)).alias(c)
                )

        self.after(0, lambda: self.progress_bar.set(0.4))
        self.update_status("Сравнение значений...", "orange")

        # Флаги наличия строк
        only_f1_expr = (pl.col(in_f1_col).fill_null(0) == 1) & (pl.col(in_f2_col).fill_null(0) == 0)
        only_f2_expr = (pl.col(in_f1_col).fill_null(0) == 0) & (pl.col(in_f2_col).fill_null(0) == 1)
        both_expr = (pl.col(in_f1_col).fill_null(0) == 1) & (pl.col(in_f2_col).fill_null(0) == 1)

        merged = merged.with_columns(
            [
                only_f1_expr.alias("__cmp_only_f1"),
                only_f2_expr.alias("__cmp_only_f2"),
                both_expr.alias("__cmp_both"),
            ]
        )

        # Сравнение значений
        match_cols = []

        for col in compare_cols:
            cfg = cfg_by_name.get(col)
            v1 = col
            v2 = f"{col}_ф2"
            match_name = f"__cmp_match_{col}"

            if cfg and cfg.dtype == "number":
                tol = self._get_tolerance(cfg)

                n1 = pl.col(v1).cast(pl.Float64, strict=False)
                n2 = pl.col(v2).cast(pl.Float64, strict=False)

                if tol > 0:
                    # МАТЕМАТИКА ДОПУСКА:
                    # разность (v1 - v2) может быть со знаком + или -,
                    # поэтому берём МОДУЛЬ: |v1 - v2| <= допуск + eps.
                    # eps используется только здесь, в формуле, и никогда не выводится.
                    match_expr = (
                        ((n1 - n2).abs() <= (tol + TOL_EPS))
                        | (n1.is_null() & n2.is_null())
                    )
                else:
                    match_expr = (
                        (n1 == n2)
                        | (n1.is_null() & n2.is_null())
                    )

            else:
                def normalize_expr(col_name):
                    base = pl.col(col_name)

                    if cfg and cfg.dtype == "date" and cfg.ignore_time.get():
                        dt = base.cast(pl.Datetime, strict=False)
                        expr = pl.when(dt.is_null()).then(
                            base.cast(pl.Utf8).fill_null("")
                        ).otherwise(
                            dt.dt.date().cast(pl.Utf8)
                        )
                    else:
                        expr = base.cast(pl.Utf8).fill_null("")

                    if self.ignore_whitespace.get():
                        expr = expr.str.strip_chars()

                    if self.ignore_case.get():
                        expr = expr.str.to_lowercase()

                    return expr

                s1 = normalize_expr(v1)
                s2 = normalize_expr(v2)
                match_expr = s1 == s2

            merged = merged.with_columns(match_expr.alias(match_name))
            match_cols.append(match_name)

        if match_cols:
            all_match_expr = pl.all_horizontal([pl.col(c) for c in match_cols])
        else:
            all_match_expr = pl.lit(True)

        status_expr = (
            pl.when(pl.col("__cmp_only_f1"))
            .then(pl.lit("Только в файле 1"))
            .when(pl.col("__cmp_only_f2"))
            .then(pl.lit("Только в файле 2"))
            .when(all_match_expr)
            .then(pl.lit("Сошлось"))
            .otherwise(pl.lit("Есть расхождения"))
        )

        merged = merged.with_columns(status_expr.alias("Статус"))

        self.after(0, lambda: self.progress_bar.set(0.6))
        self.update_status("Формирование результата...", "orange")

        result_columns = list(key_cols)

        # Сравниваемые столбцы.
        # Правила вывода:
        #  - только в одном файле        -> значение из этого файла;
        #  - сошлось благодаря допуску
        #    (значения различаются)      -> "v1 -> v2 (Δ разница)";
        #  - сошлось точно               -> значение v1;
        #  - расхождение                 -> "v1 -> v2" БЕЗ Δ.
        for col in compare_cols:
            cfg = cfg_by_name.get(col)
            v1 = col
            v2 = f"{col}_ф2"
            match_name = f"__cmp_match_{col}"

            v1_str = pl.col(v1).cast(pl.Utf8).fill_null("")
            v2_str = pl.col(v2).cast(pl.Utf8).fill_null("")

            if cfg and cfg.dtype == "number":
                n1 = pl.col(v1).cast(pl.Float64, strict=False)
                n2 = pl.col(v2).cast(pl.Float64, strict=False)
                diff_r = (n1 - n2).abs().round(6)

                # Δ показываем ТОЛЬКО когда строка сошлась (match)
                # и значения реально различаются (округлённая разница > 0).
                show_delta = pl.col(match_name) & (diff_r > 0)

                combined_expr = (
                    pl.when(pl.col("Статус") == "Только в файле 1").then(v1_str)
                    .when(pl.col("Статус") == "Только в файле 2").then(v2_str)
                    .when(show_delta).then(
                        pl.concat_str([
                            v1_str,
                            pl.lit(" -> "),
                            v2_str,
                            pl.lit(" (Δ "),
                            diff_r.cast(pl.Utf8),
                            pl.lit(")"),
                        ])
                    )
                    .when(pl.col(match_name)).then(v1_str)
                    .otherwise(
                        pl.concat_str([v1_str, pl.lit(" -> "), v2_str])
                    )
                )
            else:
                combined_expr = (
                    pl.when(pl.col("Статус") == "Только в файле 1").then(v1_str)
                    .when(pl.col("Статус") == "Только в файле 2").then(v2_str)
                    .when(pl.col(match_name)).then(v1_str)
                    .otherwise(
                        pl.concat_str([v1_str, pl.lit(" -> "), v2_str])
                    )
                )

            merged = merged.with_columns(combined_expr.alias(col))
            result_columns.append(col)

        # Игнорируемые столбцы:
        # не влияют на статус, но показываются в результате.
        for col in ignored_cols:
            v1 = col
            v2 = f"{col}_ф2"

            if v1 in merged.columns and v2 in merged.columns:
                merged = merged.with_columns(
                    pl.coalesce(pl.col(v1), pl.col(v2)).alias(col)
                )
            elif v2 in merged.columns:
                merged = merged.with_columns(pl.col(v2).alias(col))

            result_columns.append(col)

        result_columns.append("Статус")

        result_pl = merged.select([c for c in result_columns if c in merged.columns])
        result_pd = result_pl.to_pandas()

        # Статистика без тяжёлых списков
        counts_df = merged.group_by("Статус").agg(pl.len().alias("cnt"))
        counts = {row[0]: int(row[1]) for row in counts_df.iter_rows()}

        only1 = counts.get("Только в файле 1", 0)
        only2 = counts.get("Только в файле 2", 0)

        mismatch_counts = {}

        if compare_cols:
            exprs = [
                (pl.col("__cmp_both") & ~pl.col(f"__cmp_match_{col}"))
                .sum()
                .alias(col)
                for col in compare_cols
            ]

            mismatch_row = merged.select(exprs)
            mismatch_counts = {
                col: int(mismatch_row[col][0]) for col in compare_cols
            }

        stats = {
            "total": len(result_pd),
            "matches": counts.get("Сошлось", 0),
            "mismatches": counts.get("Есть расхождения", 0),
            "missing": only1 + only2,
            "only_file_1": only1,
            "only_file_2": only2,
            "mismatch_counts": mismatch_counts,
        }

        self.log(f"Сравнение выполнено за {time.time() - t0:.2f}с")
        self.log(f"Итого строк: {len(result_pd):,}")

        self.after(0, lambda: self.progress_bar.set(0.7))

        return result_pd, stats

    # ==========================================================
    # СРАВНЕНИЕ: PANDAS
    # ==========================================================

    def compare_with_pandas(self, df1, df2, key_cols, compare_cols, ignored_cols, cfg_by_name):
        import time

        t0 = time.time()
        self.update_status("Подготовка данных (Pandas)...", "orange")
        self.log("Используем Pandas")

        dup_col = "__cmp_dup_num"
        in_f1_col = "__cmp_in_f1"
        in_f2_col = "__cmp_in_f2"

        keep_cols = list(dict.fromkeys(key_cols + compare_cols + ignored_cols))

        missing_keys_1 = [c for c in key_cols if c not in df1.columns]
        missing_keys_2 = [c for c in key_cols if c not in df2.columns]

        if missing_keys_1 or missing_keys_2:
            raise ValueError(
                f"Не найдены ключевые столбцы.\n"
                f"Файл 1: {missing_keys_1}\n"
                f"Файл 2: {missing_keys_2}"
            )

        df1 = df1[[c for c in keep_cols if c in df1.columns]].copy()
        df2 = df2[[c for c in keep_cols if c in df2.columns]].copy()

        for c in keep_cols:
            if c not in df1.columns:
                df1[c] = np.nan
            if c not in df2.columns:
                df2[c] = np.nan

        # Ключи в строки "умно" (без ".0" у целых)
        for c in key_cols:
            df1[c] = self._pandas_key_series(df1[c])
            df2[c] = self._pandas_key_series(df2[c])

        self.log("Сортировка файлов по ключевым столбцам...")
        df1 = df1.sort_values(by=key_cols, kind="mergesort").reset_index(drop=True)
        df2 = df2.sort_values(by=key_cols, kind="mergesort").reset_index(drop=True)

        self.log("Нумерация дубликатов ключей...")
        df1[dup_col] = df1.groupby(key_cols, sort=False).cumcount() + 1
        df2[dup_col] = df2.groupby(key_cols, sort=False).cumcount() + 1

        df1[in_f1_col] = 1
        df2[in_f2_col] = 1

        merge_on = key_cols + [dup_col]

        self.log("Сопоставление строк по ключам...")
        merged = pd.merge(
            df1,
            df2,
            on=merge_on,
            how="outer",
            suffixes=("_ф1", "_ф2"),
        )

        merged[in_f1_col] = merged[in_f1_col].fillna(0)
        merged[in_f2_col] = merged[in_f2_col].fillna(0)

        only_f1 = (merged[in_f1_col] == 1) & (merged[in_f2_col] == 0)
        only_f2 = (merged[in_f1_col] == 0) & (merged[in_f2_col] == 1)
        both = (merged[in_f1_col] == 1) & (merged[in_f2_col] == 1)

        self.log(f"Merge выполнен за {time.time() - t0:.2f}с")
        self.log(f"Результат: {len(merged):,} строк")

        self.after(0, lambda: self.progress_bar.set(0.4))
        self.update_status("Сравнение значений...", "orange")

        match_by_col = {}

        for col in compare_cols:
            cfg = cfg_by_name.get(col)

            v1_col = f"{col}_ф1" if f"{col}_ф1" in merged.columns else col
            v2_col = f"{col}_ф2" if f"{col}_ф2" in merged.columns else None

            if cfg and cfg.dtype == "number":
                tol = self._get_tolerance(cfg)

                if v1_col in merged.columns:
                    n1 = pd.to_numeric(merged[v1_col], errors="coerce")
                else:
                    n1 = pd.Series(np.nan, index=merged.index)

                if v2_col and v2_col in merged.columns:
                    n2 = pd.to_numeric(merged[v2_col], errors="coerce")
                else:
                    n2 = pd.Series(np.nan, index=merged.index)

                if tol > 0:
                    # МАТЕМАТИКА ДОПУСКА: модуль разности |v1 - v2| <= допуск + eps,
                    # знак разности (+/-) не учитывается.
                    # eps используется только здесь, в формуле, и никогда не выводится.
                    col_match = ((n1 - n2).abs() <= (tol + TOL_EPS)) | (n1.isna() & n2.isna())
                else:
                    col_match = (n1 == n2) | (n1.isna() & n2.isna())

            else:
                if v1_col in merged.columns:
                    s1 = merged[v1_col].fillna("").astype(str)
                else:
                    s1 = pd.Series("", index=merged.index)

                if v2_col and v2_col in merged.columns:
                    s2 = merged[v2_col].fillna("").astype(str)
                else:
                    s2 = pd.Series("", index=merged.index)

                if cfg and cfg.dtype == "date" and cfg.ignore_time.get():
                    original1 = s1.copy()
                    original2 = s2.copy()

                    src1 = merged[v1_col] if v1_col in merged.columns else pd.Series(None, index=merged.index)
                    src2 = merged[v2_col] if v2_col and v2_col in merged.columns else pd.Series(None, index=merged.index)

                    dt1 = pd.to_datetime(src1, errors="coerce")
                    dt2 = pd.to_datetime(src2, errors="coerce")

                    s1 = dt1.dt.strftime("%Y-%m-%d")
                    s2 = dt2.dt.strftime("%Y-%m-%d")

                    s1 = s1.where(dt1.notna(), original1)
                    s2 = s2.where(dt2.notna(), original2)

                if self.ignore_whitespace.get():
                    s1 = s1.str.strip()
                    s2 = s2.str.strip()

                if self.ignore_case.get():
                    s1 = s1.str.lower()
                    s2 = s2.str.lower()

                col_match = s1 == s2

            match_by_col[col] = col_match.fillna(False).astype(bool)

        all_match = pd.Series(True, index=merged.index)
        for s in match_by_col.values():
            all_match &= s

        row_statuses = np.select(
            [only_f1.values, only_f2.values, all_match.values],
            [
                "Только в файле 1",
                "Только в файле 2",
                "Сошлось",
            ],
            default="Есть расхождения",
        )

        self.after(0, lambda: self.progress_bar.set(0.6))
        self.update_status("Формирование результата...", "orange")

        result_df = pd.DataFrame(index=merged.index)

        # Ключи
        for c in key_cols:
            result_df[c] = merged[c]

        # Сравниваемые столбцы.
        # Правила вывода те же, что в Polars:
        #  Δ показывается ТОЛЬКО когда строка сошлась благодаря допуску
        #  (значения различаются, но разница уложилась в допуск).
        for col in compare_cols:
            cfg = cfg_by_name.get(col)

            v1_col = f"{col}_ф1" if f"{col}_ф1" in merged.columns else col
            v2_col = f"{col}_ф2" if f"{col}_ф2" in merged.columns else None
            col_match = match_by_col[col]

            if v1_col in merged.columns and v2_col and v2_col in merged.columns:
                v1_str = merged[v1_col].fillna("").astype(str)
                v2_str = merged[v2_col].fillna("").astype(str)

                plain_mismatch = v1_str + " -> " + v2_str

                if cfg and cfg.dtype == "number":
                    n1 = pd.to_numeric(merged[v1_col], errors="coerce")
                    n2 = pd.to_numeric(merged[v2_col], errors="coerce")
                    diff_r = (n1 - n2).abs().round(6)

                    # Текстовое представление Δ без научной записи и без "Δ 0.0"
                    delta_txt = diff_r.map(
                        lambda v: f"{v:.6f}".rstrip("0").rstrip(".")
                    )
                    delta_str = v1_str + " -> " + v2_str + " (Δ " + delta_txt + ")"

                    show_delta = col_match.values & (diff_r > 0).values

                    combined = np.where(
                        only_f1.values,
                        v1_str,
                        np.where(
                            only_f2.values,
                            v2_str,
                            np.where(
                                show_delta,
                                delta_str,
                                np.where(col_match.values, v1_str, plain_mismatch),
                            ),
                        ),
                    )
                else:
                    combined = np.where(
                        only_f1.values,
                        v1_str,
                        np.where(
                            only_f2.values,
                            v2_str,
                            np.where(col_match.values, v1_str, plain_mismatch),
                        ),
                    )

                result_df[col] = combined

            elif v1_col in merged.columns:
                result_df[col] = merged[v1_col]

            elif v2_col and v2_col in merged.columns:
                result_df[col] = merged[v2_col]

            else:
                result_df[col] = ""

        # Игнорируемые столбцы
        for col in ignored_cols:
            v1_col = f"{col}_ф1" if f"{col}_ф1" in merged.columns else col
            v2_col = f"{col}_ф2" if f"{col}_ф2" in merged.columns else None

            if v1_col in merged.columns and v2_col and v2_col in merged.columns:
                result_df[col] = merged[v1_col].where(
                    merged[v1_col].notna(),
                    merged[v2_col],
                )
            elif v1_col in merged.columns:
                result_df[col] = merged[v1_col]
            elif v2_col and v2_col in merged.columns:
                result_df[col] = merged[v2_col]
            else:
                result_df[col] = np.nan

        result_df["Статус"] = row_statuses

        status_series = pd.Series(row_statuses)
        counts = status_series.value_counts().to_dict()

        mismatch_counts = {
            col: int((both & ~match_by_col[col]).sum())
            for col in compare_cols
        }

        stats = {
            "total": len(result_df),
            "matches": int(counts.get("Сошлось", 0)),
            "mismatches": int(counts.get("Есть расхождения", 0)),
            "missing": int(counts.get("Только в файле 1", 0) + counts.get("Только в файле 2", 0)),
            "only_file_1": int(counts.get("Только в файле 1", 0)),
            "only_file_2": int(counts.get("Только в файле 2", 0)),
            "mismatch_counts": mismatch_counts,
        }

        self.log(f"Сравнение выполнено за {time.time() - t0:.2f}с")
        self.log(f"Итого строк: {len(result_df):,}")

        self.after(0, lambda: self.progress_bar.set(0.7))

        return result_df, stats

    # ==========================================================
    # СОХРАНЕНИЕ РЕЗУЛЬТАТА
    # ==========================================================

    def build_summary_df(self, stats):
        file1_name = os.path.basename(self.file1_path.get()) if self.file1_path.get() else "—"
        file2_name = os.path.basename(self.file2_path.get()) if self.file2_path.get() else "—"

        if self.output_format.get() == "excel":
            result_format = "Excel (2 листа)"
        else:
            result_format = "CSV (2 файла)"

        general_rows = [
            ("Файл 1", file1_name),
            ("Файл 2", file2_name),
            ("Дата и время", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            ("Формат результата", result_format),
            ("Движок сравнения", stats.get("engine", "—")),
            ("Ключевые столбцы", self._format_list_for_summary(stats.get("key_cols", []))),
            ("Сравниваемые столбцы", self._format_list_for_summary(stats.get("compare_cols", []))),
            ("Игнорируемые столбцы", self._format_list_for_summary(stats.get("ignored_cols", []))),
            ("Исключённые столбцы", self._format_list_for_summary(stats.get("excluded_cols", []))),
            ("Допуски (±)", self._format_list_for_summary(stats.get("tolerances", []))),
            ("Всего строк", stats.get("total", 0)),
            ("Сошлось", stats.get("matches", 0)),
            ("Есть расхождения", stats.get("mismatches", 0)),
            ("Только в файле 1", stats.get("only_file_1", 0)),
            ("Только в файле 2", stats.get("only_file_2", 0)),
            ("Только в одном файле", stats.get("missing", 0)),
        ]

        records = []

        for name, value in general_rows:
            records.append(("Общие", name, value))

        mismatch_counts = stats.get("mismatch_counts", {})

        if mismatch_counts:
            sorted_mismatches = sorted(
                mismatch_counts.items(),
                key=lambda x: (-int(x[1]), x[0]),
            )

            for col, cnt in sorted_mismatches:
                records.append(("Расхождения по столбцам", col, cnt))
        else:
            records.append(("Расхождения по столбцам", "Нет сравниваемых столбцов", 0))

        # Легенда заливки и обозначений
        records.append(("Оформление", "Красная заливка строки", "Есть расхождения"))
        records.append(("Оформление", "Жёлтая заливка строки", "Только в одном из файлов"))
        records.append(("Оформление", "Без заливки", "Сошлось"))
        records.append((
            "Оформление",
            "Δ в ячейке",
            "Значения различаются, но сошлись благодаря допуску",
        ))

        summary_df = pd.DataFrame(
            records,
            columns=["Раздел", "Показатель", "Значение"],
        )

        return summary_df

    def _cell_value(self, v):
        """Приводит значение к типу, который корректно пишет xlsxwriter."""
        # Быстрый путь для самых частых типов
        t = type(v)
        if t is str or t is int or t is bool:
            return v
        if t is float:
            if v != v:  # NaN
                return None
            return v
        if v is None:
            return None

        try:
            if HAS_PANDAS and (v is pd.NA or v is pd.NaT):
                return None
        except Exception:
            pass

        # numpy-скаляры -> python-скаляры
        if hasattr(v, "item"):
            try:
                return v.item()
            except Exception:
                pass

        # даты/время -> строка
        if hasattr(v, "strftime"):
            try:
                if hasattr(v, "hour"):
                    return v.strftime("%Y-%m-%d %H:%M:%S")
                return v.strftime("%Y-%m-%d")
            except Exception:
                return str(v)

        return v

    # ---------- работа с блокировками файлов ----------

    def _is_file_locked(self, path):
        """Проверяет, занят ли файл другим процессом (например, открыт в Excel)."""
        if not os.path.exists(path):
            return False
        try:
            with open(path, "r+b"):
                pass
            return False
        except OSError:
            return True

    def _resolve_output_path(self, path):
        """
        Если файл занят (открыт в Excel) — возвращает альтернативное имя
        с меткой времени, чтобы результат никогда не терялся.
        """
        if not self._is_file_locked(path):
            if os.path.exists(path):
                self.log(f"Файл {os.path.basename(path)} существует — перезаписываю")
            return path

        base, ext = os.path.splitext(path)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        alt = f"{base}_{stamp}{ext}"

        self.log(
            f"Внимание: файл {os.path.basename(path)} открыт или занят другим процессом. "
            f"Сохраняю под именем: {os.path.basename(alt)}"
        )
        return alt

    def save_report(self, result_df, stats):
        import time

        t0 = time.time()

        out = self.output_path.get()
        out_dir = os.path.dirname(os.path.abspath(out))

        if out_dir and not os.path.exists(out_dir):
            os.makedirs(out_dir, exist_ok=True)

        summary_df = self.build_summary_df(stats)
        fmt = self.output_format.get()

        # ==========================================================
        # CSV: два файла
        # ==========================================================
        if fmt == "csv":
            base = os.path.splitext(out)[0]

            summary_path = self._resolve_output_path(f"{base}_сводка.csv")
            result_path = self._resolve_output_path(f"{base}_сравнение.csv")

            summary_df.to_csv(summary_path, index=False, encoding="utf-8-sig", sep=";")
            result_df.to_csv(result_path, index=False, encoding="utf-8-sig", sep=";")

            size1 = os.path.getsize(summary_path) / 1024 / 1024
            size2 = os.path.getsize(result_path) / 1024 / 1024

            self.log(f"CSV сводка сохранена: {summary_path} ({size1:.1f} MB)")
            self.log(f"CSV сравнение сохранено: {result_path} ({size2:.1f} MB)")
            self.log(f"CSV сохранён за {time.time() - t0:.2f}с")

            return [summary_path, result_path]

        # ==========================================================
        # EXCEL: два листа (вплоть до лимита Excel)
        # ==========================================================

        excel_path = out

        if excel_path.lower().endswith(".csv"):
            excel_path = os.path.splitext(excel_path)[0] + ".xlsx"

        # Свыше лимита Excel автоматически уходим в CSV
        if len(result_df) > EXCEL_MAX_ROWS - 1:
            self.log(
                f"Внимание: строк {len(result_df):,} больше лимита Excel "
                f"({EXCEL_MAX_ROWS:,}). Сохраняю CSV вместо Excel."
            )
            base = os.path.splitext(excel_path)[0]
            summary_path = self._resolve_output_path(f"{base}_сводка.csv")
            result_path = self._resolve_output_path(f"{base}_сравнение.csv")
            summary_df.to_csv(summary_path, index=False, encoding="utf-8-sig", sep=";")
            result_df.to_csv(result_path, index=False, encoding="utf-8-sig", sep=";")
            return [summary_path, result_path]

        if len(result_df) > 200_000:
            self.log(
                f"Внимание: строк много ({len(result_df):,}). "
                f"Запись Excel с заливкой может занять несколько минут."
            )

        excel_path = self._resolve_output_path(excel_path)

        if HAS_XLSXWRITER:
            try:
                self._write_excel_manual(excel_path, summary_df, result_df)
            except Exception:
                # Убираем частично записанный (битый) файл
                try:
                    if os.path.exists(excel_path):
                        os.remove(excel_path)
                        self.log(f"Частично записанный файл удалён: {excel_path}")
                except OSError:
                    pass
                raise
        else:
            # Запасной вариант без xlsxwriter (без заливки)
            with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
                summary_df.to_excel(writer, sheet_name="Сводка", index=False)
                result_df.to_excel(writer, sheet_name="Сравнение", index=False)

        size_mb = os.path.getsize(excel_path) / 1024 / 1024
        self.log(f"Excel сохранён: {excel_path} ({size_mb:.1f} MB)")
        self.log(f"Excel сохранён за {time.time() - t0:.2f}с")

        return [excel_path]

    def _write_excel_manual(self, excel_path, summary_df, result_df):
        """
        Ручная запись xlsx через xlsxwriter.

        - каждый лист полностью настраивается и записывается ДО перехода
          к следующему листу;
        - после начала записи строк лист больше НЕ трогаем;
        - заливка строк статическая (пишется сразу), без условных форматов.
        """
        import xlsxwriter

        workbook = xlsxwriter.Workbook(
            excel_path,
            {"constant_memory": True, "default_date_format": "YYYY-MM-DD"},
        )

        try:
            header_fmt = workbook.add_format({
                "bold": True,
                "bg_color": "#4472C4",
                "font_color": "white",
                "border": 1,
                "align": "center",
                "valign": "vcenter",
            })
            red_fmt = workbook.add_format({"bg_color": "#FFC7CE"})
            yellow_fmt = workbook.add_format({"bg_color": "#FFEB9C"})

            # ---------- Лист 1: Сводка (полностью завершаем здесь) ----------
            ws_sum = workbook.add_worksheet("Сводка")
            ws_sum.set_column(0, 0, 26)
            ws_sum.set_column(1, 1, 42)
            ws_sum.set_column(2, 2, 95)

            ws_sum.write_row(0, 0, list(summary_df.columns), header_fmt)

            r = 1
            for row in summary_df.itertuples(index=False, name=None):
                ws_sum.write_row(r, 0, [self._cell_value(v) for v in row])
                r += 1

            # ---------- Лист 2: Сравнение ----------
            ws_res = workbook.add_worksheet("Сравнение")

            columns = list(result_df.columns)

            for i, col in enumerate(columns):
                width = min(max(len(str(col)) + 2, 12), 45)
                ws_res.set_column(i, i, width)

            ws_res.freeze_panes(1, 0)

            if len(result_df) > 0:
                ws_res.autofilter(0, 0, len(result_df), len(columns) - 1)

            ws_res.write_row(0, 0, columns, header_fmt)

            status_idx = columns.index("Статус") if "Статус" in columns else None

            r = 1
            for row in result_df.itertuples(index=False, name=None):
                fmt = None

                if status_idx is not None:
                    st = row[status_idx]
                    if st == "Есть расхождения":
                        fmt = red_fmt
                    elif st in ("Только в файле 1", "Только в файле 2"):
                        fmt = yellow_fmt

                values = [self._cell_value(v) for v in row]

                if fmt is not None:
                    ws_res.write_row(r, 0, values, fmt)
                else:
                    ws_res.write_row(r, 0, values)

                r += 1

                if r % 200_000 == 0:
                    self.log(f"Записано строк в Excel: {r:,}")
        finally:
            try:
                workbook.close()
            except Exception:
                pass


# ==========================================================
# ЗАПУСК
# ==========================================================

if __name__ == "__main__":
    app = ExcelComparatorApp()
    app.mainloop()