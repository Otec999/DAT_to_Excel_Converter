#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DAT Flat File → Excel Converter & Business Remover — GUI версия
================================================================
Графический интерфейс на PyQt6 для конвертации DAT-файлов в Excel
с возможностью удаления записей о компаниях/бизнесах.

Запуск:
    python dat_to_excel_gui.py
"""

import sys
import os
import re
import logging
from pathlib import Path
from datetime import datetime

import pandas as pd
import chardet

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFileDialog, QTextEdit, QCheckBox,
    QLineEdit, QGroupBox, QStatusBar, QTableWidget, QTableWidgetItem,
    QHeaderView, QSplitter, QMessageBox, QProgressBar, QFrame,
    QComboBox, QSpinBox, QTabWidget, QGridLayout
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QTimer
from PyQt6.QtGui import QFont, QIcon, QAction, QColor, QPalette


# ═══════════════════════════════════════════════════════════════
# Логгер
# ═══════════════════════════════════════════════════════════════
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-8s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("DAT2Excel_GUI")


# ═══════════════════════════════════════════════════════════════
# Базовые ключевые слова
# ═══════════════════════════════════════════════════════════════
BUSINESS_KEYWORDS = {
    # Русские
    "ооо", "зао", "оао", "пао", "ао", "ип", "aoо", "ooo",
    "общество с ограниченной ответственностью",
    "акционерное общество", "публичное акционерное общество",
    "индивидуальный предприниматель",
    "компания", "корпорация", "фирма", "предприятие",
    "организация", "холдинг", "концерн", "ассоциация",
    "торговый дом", "торговая компания",
    "производственное объединение",
    "научно-производственное", "научно-исследовательский",
    # English
    "llc", "ltd", "inc", "corp", "corporation", "company",
    "limited", "incorporated", "enterprise", "group",
    "holdings", "partnership", "cooperative",
    "gmbh", "ag", "kg", "sarl", "sas", "srl", "bv", "nv",
    # Ukrainian
    "тов", "пп", "фоп", "ат", "прат", "дп",
    # Kazakh
    "тоо", "ао", "ип",
}

BUSINESS_ABBREVIATIONS = {
    "ООО", "ЗАО", "ОАО", "ПАО", "АО", "ИП",
    "ТОВ", "ПП", "ФОП", "АТ", "ДП",
    "ТОО", "ТД", "ПО", "НПО", "НИИ",
    "ОА", "ЗА", "ПА", "АК", "ЧП",
    "ОФ", "ООД", "ЕООД", "АД", "ЕАД",
    "КФХ", "СПК", "СНТ", "ДНТ", "ТСН",
    "LLC", "LTD", "INC", "CORP", "GMBH",
    "SARL", "SAS", "SRL", "BV", "NV",
    "KG", "AG", "EOOD", "AD", "EAD",
    "LP", "GP", "LLP", "PLC", "PC",
    "PTY", "SDN", "BHD", "SDN BHD",
}


# ═══════════════════════════════════════════════════════════════
# Поток для фоновой обработки
# ═══════════════════════════════════════════════════════════════
class WorkerThread(QThread):
    """Выполняет обработку DAT-файла в отдельном потоке."""
    
    progress = pyqtSignal(int, str)
    finished = pyqtSignal(object)
    error = pyqtSignal(str)
    
    def __init__(self, file_path, remove_businesses, extra_keywords, parent=None):
        super().__init__(parent)
        self.file_path = file_path
        self.remove_businesses_flag = remove_businesses
        self.extra_keywords = extra_keywords or set()
    
    def run(self):
        try:
            self.progress.emit(10, "Определение кодировки...")
            encoding = self._detect_encoding(self.file_path)
            
            self.progress.emit(20, "Определение разделителя...")
            delimiter = self._detect_delimiter(self.file_path, encoding)
            
            self.progress.emit(30, "Чтение файла...")
            df = self._read_file(self.file_path, encoding, delimiter)
            
            self.progress.emit(60, f"Загружено {len(df)} строк(и), {len(df.columns)} колонок")
            
            if self.remove_businesses_flag:
                self.progress.emit(70, "Удаление бизнесов/компаний...")
                df = self._remove_businesses(df)
            
            self.progress.emit(90, "Подготовка данных...")
            
            # Статистика
            stats = {
                "encoding": encoding,
                "delimiter": delimiter,
                "total_rows": len(df),
                "columns": len(df.columns),
                "column_names": list(df.columns),
            }
            
            self.progress.emit(100, "Готово!")
            self.finished.emit((df, stats))
            
        except Exception as e:
            self.error.emit(str(e))
    
    def _detect_encoding(self, file_path):
        with open(file_path, "rb") as f:
            raw = f.read(100_000)
        result = chardet.detect(raw)
        encoding = result.get("encoding", "utf-8")
        if encoding and encoding.lower() in ("ascii",):
            encoding = "utf-8"
        if encoding and "windows-125" in encoding.lower():
            encoding = "cp1251"
        return encoding
    
    def _detect_delimiter(self, file_path, encoding):
        delimiters = ["|", ",", ";", "\t"]
        best_delim = "|"
        best_count = 0
        with open(file_path, "r", encoding=encoding, errors="replace") as f:
            for _ in range(10):
                line = f.readline()
                if not line:
                    break
                for delim in delimiters:
                    count = line.count(delim)
                    if count > best_count:
                        best_count = count
                        best_delim = delim
        return best_delim
    
    def _read_file(self, file_path, encoding, delimiter):
        try:
            df = pd.read_csv(
                file_path,
                delimiter=delimiter,
                encoding=encoding,
                engine="python",
                on_bad_lines="warn",
                dtype=str,
            )
        except Exception:
            rows = []
            with open(file_path, "r", encoding=encoding, errors="replace") as f:
                for line in f:
                    line = line.strip()
                    if line:
                        rows.append(line.split(delimiter))
            if not rows:
                raise ValueError("Файл пуст или не содержит данных!")
            df = pd.DataFrame(rows[1:], columns=rows[0] if rows[0] else None)
        
        df = df.dropna(axis=1, how="all")
        df = df.dropna(how="all").reset_index(drop=True)
        return df
    
    def _remove_businesses(self, df):
        all_keywords = BUSINESS_KEYWORDS | self.extra_keywords
        
        def is_business(row):
            for val in row:
                if isinstance(val, str):
                    val_lower = val.lower().strip()
                    words = set(re.findall(r"[а-яёa-z]+", val_lower))
                    if words & all_keywords:
                        return True
                    if re.search(r"\b[А-ЯA-Z]{2,}\b", val):
                        abbr = val.strip().upper()
                        if len(abbr) <= 5 and abbr.isalpha():
                            if abbr in BUSINESS_ABBREVIATIONS:
                                return True
            return False
        
        mask = df.apply(lambda row: is_business(row), axis=1)
        return df[~mask].copy()


# ═══════════════════════════════════════════════════════════════
# Главное окно
# ═══════════════════════════════════════════════════════════════
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("DAT → Excel Converter & Business Remover")
        self.setMinimumSize(1100, 700)
        
        # Данные
        self.df = None
        self.current_file = None
        self.stats = None
        
        # UI
        self._setup_ui()
        self._setup_menu()
        
        # Статус бар
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.status_bar.showMessage("Готов к работе | Ready")
        
        # Стиль
        self._apply_style()
    
    def _apply_style(self):
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f5f5f5;
            }
            QGroupBox {
                font-weight: bold;
                border: 2px solid #cccccc;
                border-radius: 8px;
                margin-top: 10px;
                padding-top: 15px;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top left;
                padding: 2px 10px;
            }
            QPushButton {
                background-color: #4a90d9;
                color: white;
                border: none;
                border-radius: 5px;
                padding: 8px 16px;
                font-size: 13px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #357abd;
            }
            QPushButton:pressed {
                background-color: #2a5f9e;
            }
            QPushButton:disabled {
                background-color: #cccccc;
                color: #888888;
            }
            QPushButton#btnSelect {
                background-color: #5cb85c;
            }
            QPushButton#btnSelect:hover {
                background-color: #4cae4c;
            }
            QPushButton#btnExport {
                background-color: #f0ad4e;
            }
            QPushButton#btnExport:hover {
                background-color: #ec971f;
            }
            QPushButton#btnRemove {
                background-color: #d9534f;
            }
            QPushButton#btnRemove:hover {
                background-color: #c9302c;
            }
            QTableWidget {
                background-color: white;
                gridline-color: #e0e0e0;
                border: 1px solid #cccccc;
                border-radius: 4px;
            }
            QTableWidget::item {
                padding: 4px 8px;
            }
            QHeaderView::section {
                background-color: #4a90d9;
                color: white;
                padding: 6px;
                font-weight: bold;
                border: none;
            }
            QTextEdit {
                background-color: #2b2b2b;
                color: #a9d0f5;
                font-family: 'Consolas', 'Courier New', monospace;
                border-radius: 4px;
                padding: 5px;
            }
            QStatusBar {
                background-color: #e8e8e8;
                border-top: 1px solid #cccccc;
            }
            QProgressBar {
                border: 1px solid #cccccc;
                border-radius: 4px;
                text-align: center;
                height: 20px;
            }
            QProgressBar::chunk {
                background-color: #5cb85c;
                border-radius: 3px;
            }
            QCheckBox {
                font-size: 13px;
            }
            QLineEdit {
                border: 1px solid #cccccc;
                border-radius: 4px;
                padding: 5px;
                background-color: white;
            }
            QComboBox {
                border: 1px solid #cccccc;
                border-radius: 4px;
                padding: 5px;
                background-color: white;
            }
        """)
    
    def _setup_menu(self):
        menubar = self.menuBar()
        
        # File menu
        file_menu = menubar.addMenu("📁 Файл")
        
        open_action = QAction("📂 Открыть DAT-файл", self)
        open_action.setShortcut("Ctrl+O")
        open_action.triggered.connect(self._select_file)
        file_menu.addAction(open_action)
        
        file_menu.addSeparator()
        
        export_action = QAction("💾 Экспорт в Excel", self)
        export_action.setShortcut("Ctrl+E")
        export_action.triggered.connect(self._export_excel)
        file_menu.addAction(export_action)
        
        file_menu.addSeparator()
        
        exit_action = QAction("🚪 Выход", self)
        exit_action.setShortcut("Ctrl+Q")
        exit_action.triggered.connect(self.close)
        file_menu.addAction(exit_action)
        
        # Process menu
        process_menu = menubar.addMenu("⚙️ Обработка")
        
        remove_action = QAction("🏢 Удалить бизнесы", self)
        remove_action.setShortcut("Ctrl+R")
        remove_action.triggered.connect(self._remove_businesses_action)
        process_menu.addAction(remove_action)
        
        # Help menu
        help_menu = menubar.addMenu("❓ Помощь")
        
        about_action = QAction("ℹ️ О программе", self)
        about_action.triggered.connect(self._show_about)
        help_menu.addAction(about_action)
    
    def _setup_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)
        main_layout.setSpacing(10)
        main_layout.setContentsMargins(15, 10, 15, 10)
        
        # ═══ Верхняя панель управления ═══
        control_group = QGroupBox("📋 Управление | Controls")
        control_layout = QVBoxLayout()
        
        # Строка 1: выбор файла
        file_row = QHBoxLayout()
        
        self.lbl_file = QLabel("Файл не выбран")
        self.lbl_file.setStyleSheet("color: #888888; font-style: italic;")
        
        self.btn_select = QPushButton("📂 Выбрать DAT-файл")
        self.btn_select.setObjectName("btnSelect")
        self.btn_select.clicked.connect(self._select_file)
        
        file_row.addWidget(self.lbl_file, 1)
        file_row.addWidget(self.btn_select)
        control_layout.addLayout(file_row)
        
        # Строка 2: настройки обработки
        options_row = QHBoxLayout()
        
        self.chk_remove = QCheckBox("🏢 Удалять бизнесы/компании")
        self.chk_remove.setChecked(True)
        options_row.addWidget(self.chk_remove)
        
        options_row.addWidget(QLabel("Доп. ключевые слова:"))
        self.txt_extra = QLineEdit()
        self.txt_extra.setPlaceholderText("магазин,сеть,салон,...")
        options_row.addWidget(self.txt_extra, 1)
        
        options_row.addStretch()
        
        self.btn_process = QPushButton("🚀 Обработать")
        self.btn_process.setObjectName("btnRemove")
        self.btn_process.clicked.connect(self._process_file)
        self.btn_process.setEnabled(False)
        options_row.addWidget(self.btn_process)
        
        control_layout.addLayout(options_row)
        
        # Прогресс
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        control_layout.addWidget(self.progress_bar)
        
        control_group.setLayout(control_layout)
        main_layout.addWidget(control_group)
        
        # ═══ Таблица и логи ═══
        splitter = QSplitter(Qt.Orientation.Vertical)
        
        # Таблица данных
        data_widget = QWidget()
        data_layout = QVBoxLayout(data_widget)
        data_layout.setContentsMargins(0, 0, 0, 0)
        
        table_header = QHBoxLayout()
        table_header.addWidget(QLabel("📊 Данные | Data"))
        table_header.addStretch()
        self.lbl_row_count = QLabel("")
        self.lbl_row_count.setStyleSheet("color: #666666;")
        table_header.addWidget(self.lbl_row_count)
        data_layout.addLayout(table_header)
        
        self.table = QTableWidget()
        self.table.setAlternatingRowColors(True)
        data_layout.addWidget(self.table)
        
        splitter.addWidget(data_widget)
        
        # Лог
        log_widget = QWidget()
        log_layout = QVBoxLayout(log_widget)
        log_layout.setContentsMargins(0, 0, 0, 0)
        log_layout.addWidget(QLabel("📝 Лог | Log"))
        
        self.log_output = QTextEdit()
        self.log_output.setReadOnly(True)
        self.log_output.setMaximumHeight(150)
        log_layout.addWidget(self.log_output)
        
        splitter.addWidget(log_widget)
        splitter.setSizes([500, 150])
        
        main_layout.addWidget(splitter, 1)
        
        # ═══ Нижняя панель ═══
        bottom_layout = QHBoxLayout()
        bottom_layout.addStretch()
        
        self.btn_export = QPushButton("💾 Экспорт в Excel")
        self.btn_export.setObjectName("btnExport")
        self.btn_export.clicked.connect(self._export_excel)
        self.btn_export.setEnabled(False)
        bottom_layout.addWidget(self.btn_export)
        
        self.btn_clear = QPushButton("🗑️ Очистить")
        self.btn_clear.clicked.connect(self._clear_data)
        bottom_layout.addWidget(self.btn_clear)
        
        main_layout.addLayout(bottom_layout)
    
    # ══════════════════════════════════════════════════════
    # Методы
    # ══════════════════════════════════════════════════════
    
    def log(self, message, level="info"):
        """Добавляет сообщение в лог."""
        timestamp = datetime.now().strftime("%H:%M:%S")
        colors = {
            "info": "#a9d0f5",
            "warn": "#f0ad4e",
            "error": "#d9534f",
            "success": "#5cb85c",
        }
        color = colors.get(level, "#a9d0f5")
        self.log_output.append(
            f'<span style="color: {color};">[{timestamp}] {message}</span>'
        )
    
    def _select_file(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите DAT-файл | Select DAT file",
            "",
            "DAT Files (*.dat *.DAT);;All Files (*.*)"
        )
        if file_path:
            self.current_file = file_path
            self.lbl_file.setText(f"📄 {Path(file_path).name}")
            self.lbl_file.setStyleSheet("color: #333333; font-weight: bold;")
            self.btn_process.setEnabled(True)
            self.log(f"Выбран файл: {file_path}", "info")
    
    def _process_file(self):
        if not self.current_file:
            QMessageBox.warning(self, "Ошибка", "Сначала выберите DAT-файл!")
            return
        
        # Отключаем кнопки
        self.btn_process.setEnabled(False)
        self.btn_select.setEnabled(False)
        self.btn_export.setEnabled(False)
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        
        # Получаем доп. ключевые слова
        extra_keywords = set()
        extra_text = self.txt_extra.text().strip()
        if extra_text:
            extra_keywords = {kw.strip().lower() for kw in extra_text.split(",") if kw.strip()}
            self.log(f"Дополнительные ключевые слова: {extra_keywords}", "info")
        
        # Запускаем поток
        self.worker = WorkerThread(
            self.current_file,
            self.chk_remove.isChecked(),
            extra_keywords,
        )
        self.worker.progress.connect(self._update_progress)
        self.worker.finished.connect(self._on_processed)
        self.worker.error.connect(self._on_error)
        self.worker.start()
    
    def _update_progress(self, value, message):
        self.progress_bar.setValue(value)
        self.log(message, "info")
        self.status_bar.showMessage(message)
    
    def _on_processed(self, result):
        df, stats = result
        self.df = df
        self.stats = stats
        
        # Заполняем таблицу
        self._fill_table(df)
        
        # Включаем кнопки
        self.btn_process.setEnabled(True)
        self.btn_select.setEnabled(True)
        self.btn_export.setEnabled(True)
        self.progress_bar.setVisible(False)
        
        # Статус
        removed = stats.get("removed", 0)
        self.lbl_row_count.setText(f"Строк: {len(df)} | Колонок: {len(df.columns)}")
        
        self.log(
            f"✅ Готово! Кодировка: {stats['encoding']}, "
            f"Разделитель: {stats['delimiter']}, "
            f"Строк: {len(df)}",
            "success"
        )
        self.status_bar.showMessage(f"✅ Загружено {len(df)} строк(и)", 5000)
    
    def _on_error(self, error_msg):
        self.btn_process.setEnabled(True)
        self.btn_select.setEnabled(True)
        self.progress_bar.setVisible(False)
        
        QMessageBox.critical(self, "❌ Ошибка", f"Ошибка обработки:\n{error_msg}")
        self.log(f"❌ {error_msg}", "error")
        self.status_bar.showMessage("❌ Ошибка обработки")
    
    def _fill_table(self, df):
        """Заполняет QTableWidget данными из DataFrame."""
        if df is None or df.empty:
            self.table.setRowCount(0)
            self.table.setColumnCount(0)
            return
        
        rows, cols = df.shape
        self.table.setRowCount(min(rows, 1000))  # Лимит для производительности
        self.table.setColumnCount(cols)
        self.table.setHorizontalHeaderLabels(list(df.columns))
        
        for i in range(min(rows, 1000)):
            for j in range(cols):
                val = str(df.iloc[i, j]) if pd.notna(df.iloc[i, j]) else ""
                item = QTableWidgetItem(val)
                item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.table.setItem(i, j, item)
        
        self.table.resizeColumnsToContents()
        # Ограничение ширины колонок
        for col in range(cols):
            if self.table.columnWidth(col) > 400:
                self.table.setColumnWidth(col, 400)
        
        # Подсказка, если данных больше 1000 строк
        if rows > 1000:
            self.log(
                f"⚠️ Показаны первые 1000 из {rows} строк "
                f"(все данные сохранены для экспорта)",
                "warn"
            )
    
    def _export_excel(self):
        if self.df is None or self.df.empty:
            QMessageBox.warning(self, "Ошибка", "Нет данных для экспорта!")
            return
        
        # Предлагаем имя по умолчанию
        default_name = f"clean_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        if self.current_file:
            default_name = f"clean_{Path(self.current_file).stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить как Excel | Save as Excel",
            default_name,
            "Excel Files (*.xlsx);;All Files (*.*)"
        )
        
        if not file_path:
            return
        
        if not file_path.endswith((".xlsx", ".xls")):
            file_path += ".xlsx"
        
        try:
            with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
                self.df.to_excel(writer, sheet_name="CleanData", index=False)
                
                # Автоширина
                worksheet = writer.sheets["CleanData"]
                import openpyxl.utils
                for col_idx, col_name in enumerate(self.df.columns, 1):
                    max_len = len(str(col_name))
                    col_data = self.df[col_name].astype(str)
                    if len(col_data) > 0:
                        max_data_len = col_data.str.len().max()
                        max_len = max(max_len, max_data_len)
                    worksheet.column_dimensions[
                        openpyxl.utils.get_column_letter(col_idx)
                    ].width = min(max_len + 2, 60)
            
            self.log(f"✅ Экспортирован: {file_path} ({len(self.df)} строк)", "success")
            QMessageBox.information(
                self,
                "✅ Успех",
                f"Файл сохранён:\n{file_path}\n\n"
                f"Строк: {len(self.df)}\n"
                f"Колонок: {len(self.df.columns)}"
            )
        except Exception as e:
            QMessageBox.critical(self, "❌ Ошибка", f"Не удалось сохранить:\n{e}")
            self.log(f"❌ Ошибка экспорта: {e}", "error")
    
    def _remove_businesses_action(self):
        """Запускает обработку из меню."""
        self.chk_remove.setChecked(True)
        self._process_file()
    
    def _clear_data(self):
        """Очищает всё."""
        self.df = None
        self.current_file = None
        self.stats = None
        self.table.setRowCount(0)
        self.table.setColumnCount(0)
        self.lbl_file.setText("Файл не выбран")
        self.lbl_file.setStyleSheet("color: #888888; font-style: italic;")
        self.lbl_row_count.setText("")
        self.btn_process.setEnabled(False)
        self.btn_export.setEnabled(False)
        self.log_output.clear()
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(False)
        self.status_bar.showMessage("Очищено | Cleared")
    
    def _show_about(self):
        QMessageBox.about(
            self,
            "ℹ️ О программе | About",
            """<h2>📊 DAT → Excel Converter</h2>
            <p><b>Версия:</b> 1.0.0</p>
            <p><b>Автор:</b> Otec999</p>
            <hr>
            <p>Конвертирует DAT-файлы (плоский формат) в Excel<br>
            с возможностью удаления записей о компаниях/бизнесах.</p>
            <p><b>Возможности:</b></p>
            <ul>
                <li>Автоопределение кодировки (UTF-8, CP1251, Latin-1)</li>
                <li>Автоопределение разделителя (| , ; TAB)</li>
                <li>Удаление бизнесов по ключевым словам</li>
                <li>Экспорт в .xlsx с автошириной колонок</li>
            </ul>
            <hr>
            <p><b>English:</b></p>
            <p>Converts DAT flat files to Excel with business/company removal.</p>
            """
        )


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    
    window = MainWindow()
    window.show()
    
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
