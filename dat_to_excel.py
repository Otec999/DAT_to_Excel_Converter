#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DAT Flat File → Excel Converter & Business Remover
===================================================
Конвертирует DAT-файл (плоский формат) в Excel,
с возможностью удаления записей о компаниях/бизнесах.

Возможности:
  - Автоопределение разделителя (| , ; TAB)
  - Автоопределение кодировки (UTF-8, CP1251, Latin-1)
  - Просмотр первых строк перед обработкой
  - Удаление строк по ключевым словам (бизнесы, компании)
  - Экспорт в .xlsx (Excel)
  - Логирование операций

Использование:
  python dat_to_excel.py <входной.dat> [выходной.xlsx]

  Или просто запустите без аргументов для интерактивного режима.
"""

import sys
import os
import csv
import re
import logging
import argparse
from pathlib import Path
from datetime import datetime

import pandas as pd
import chardet


# ═══════════════════════════════════════════════════════════════
# Настройка логгера
# ═══════════════════════════════════════════════════════════════
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-8s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("DAT2Excel")


# ═══════════════════════════════════════════════════════════════
# Ключевые слова для определения бизнеса/компании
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
    "тов", "пп", "фоп", "ат", "прАТ", "дп",
    # Kazakh
    "тоо", "ао", "ип",
}


# ═══════════════════════════════════════════════════════════════
# Вспомогательные функции
# ═══════════════════════════════════════════════════════════════

def detect_encoding(file_path: str) -> str:
    """Определяет кодировку файла."""
    with open(file_path, "rb") as f:
        raw = f.read(100_000)  # читаем первые ~100KB
    result = chardet.detect(raw)
    encoding = result.get("encoding", "utf-8")
    # Корректируем вероятные неточности
    if encoding and encoding.lower() in ("ascii",):
        encoding = "utf-8"
    if encoding and "windows-125" in encoding.lower():
        encoding = "cp1251"
    logger.info(f"Определена кодировка: {encoding} (уверенность: {result.get('confidence', 0):.0%})")
    return encoding


def detect_delimiter(file_path: str, encoding: str, sample_lines: int = 10) -> str:
    """
    Определяет разделитель в плоском файле.
    Проверяет: | (pipe) , (запятая) ; (точка с запятой) \\t (табуляция)
    """
    delimiters = ["|", ",", ";", "\t"]
    best_delim = "|"
    best_count = 0

    with open(file_path, "r", encoding=encoding, errors="replace") as f:
        for _ in range(sample_lines):
            line = f.readline()
            if not line:
                break
            for delim in delimiters:
                count = line.count(delim)
                if count > best_count:
                    best_count = count
                    best_delim = delim

    delim_names = {"|": "PIPE (|)", ",": "COMMA (,)", ";": "SEMICOLON (;)", "\t": "TAB"}
    logger.info(f"Определён разделитель: {delim_names.get(best_delim, repr(best_delim))}")
    return best_delim


def preview_data(df: pd.DataFrame, rows: int = 5) -> None:
    """Выводит первые строки датафрейма в читаемом виде."""
    print("\n" + "═" * 70)
    print(f"📋 ПРЕДПРОСМОТР ДАННЫХ (первые {rows} строк):")
    print("═" * 70)
    if df.empty:
        print("⚠️  Файл пуст!")
    else:
        print(f"   Строк: {len(df)}, Колонок: {len(df.columns)}")
        print(f"   Колонки: {list(df.columns)}")
        print()
        print(df.head(rows).to_string(index=False))
    print("═" * 70 + "\n")


def is_business_row(row: pd.Series, keywords: set) -> bool:
    """
    Проверяет, содержит ли строка признаки бизнеса/компании.
    Сканирует все текстовые колонки на наличие ключевых слов.
    """
    for val in row:
        if isinstance(val, str):
            val_lower = val.lower().strip()
            # Точное совпадение слова
            words = set(re.findall(r"[а-яёa-z]+", val_lower))
            if words & keywords:
                return True
            # Дополнительно: наличие сокращений с точкой (ООО, ОАО и т.п.)
            if re.search(r"\b[А-ЯA-Z]{2,}\b", val):
                # Проверим, не является ли это обычной аббревиатурой
                abbr = val.strip().upper()
                if len(abbr) <= 5 and abbr.isalpha():
                    # Распространённые бизнес-аббревиатуры
                    if abbr in {"ООО", "ЗАО", "ОАО", "ПАО", "АО", "ИП",
                                "ТОВ", "ПП", "ФОП", "АТ", "ДП",
                                "ТОО", "ТД", "ПО", "НПО", "НИИ",
                                "ОА", "ЗА", "ПА", "АК", "ЧП",
                                "ОФ", "ООД", "ЕООД", "АД", "ЕАД",
                                "КФХ", "СПК", "СНТ", "ДНТ", "ТСН",
                                "LLC", "LTD", "INC", "CORP", "GMBH",
                                "SARL", "SAS", "SRL", "BV", "NV",
                                "KG", "AG", "EOOD", "AD", "EAD",
                                "LP", "GP", "LLP", "PLC", "PC",
                                "PTY", "SDN", "BHD", "SDN BHD"}:
                        return True
    return False


def remove_businesses(
    df: pd.DataFrame,
    keywords: set = BUSINESS_KEYWORDS,
    extra_keywords: set = None,
) -> pd.DataFrame:
    """
    Удаляет строки, содержащие признаки бизнеса/компании.
    
    Параметры:
        df - исходный DataFrame
        keywords - базовый набор ключевых слов
        extra_keywords - дополнительные ключевые слова от пользователя
    
    Возвращает:
        DataFrame без строк-бизнесов
    """
    all_keywords = keywords | (extra_keywords or set())

    mask_business = df.apply(lambda row: is_business_row(row, all_keywords), axis=1)
    removed_count = mask_business.sum()
    df_clean = df[~mask_business].copy()

    logger.info(f"Удалено строк с бизнесами: {removed_count}")
    logger.info(f"Осталось строк: {len(df_clean)}")

    return df_clean


def read_dat_file(file_path: str) -> pd.DataFrame:
    """
    Читает DAT-файл (плоский формат) и возвращает DataFrame.
    Авто-определяет кодировку и разделитель.
    """
    file_path = str(file_path)
    if not os.path.exists(file_path):
        logger.error(f"Файл не найден: {file_path}")
        sys.exit(1)

    # Размер файла
    file_size = os.path.getsize(file_path)
    logger.info(f"Файл: {file_path} ({file_size / 1024:.1f} KB)")

    # Кодировка
    encoding = detect_encoding(file_path)

    # Разделитель
    delimiter = detect_delimiter(file_path, encoding)

    # Чтение
    logger.info("Чтение файла...")
    try:
        # Сначала попробуем прочитать через pandas
        df = pd.read_csv(
            file_path,
            delimiter=delimiter,
            encoding=encoding,
            engine="python",
            on_bad_lines="warn",
            dtype=str,  # читаем всё как строки для безопасности
        )
    except Exception as e:
        # Fallback: читаем построчно
        logger.warning(f"Pandas не смог прочитать: {e}")
        logger.info("Пробуем построчное чтение...")
        
        rows = []
        with open(file_path, "r", encoding=encoding, errors="replace") as f:
            for line in f:
                line = line.strip()
                if line:
                    rows.append(line.split(delimiter))
        
        if not rows:
            logger.error("Файл пуст или не содержит данных!")
            sys.exit(1)
        
        df = pd.DataFrame(rows[1:], columns=rows[0] if rows[0] else None)

    # Удаляем пустые колонки
    df = df.dropna(axis=1, how="all")
    
    # Удаляем полностью пустые строки
    df = df.dropna(how="all").reset_index(drop=True)

    logger.info(f"Прочитано строк: {len(df)}, колонок: {len(df.columns)}")
    return df


def export_to_excel(df: pd.DataFrame, output_path: str) -> str:
    """
    Экспортирует DataFrame в Excel (.xlsx).
    Автоматически подбирает имя, если не указано.
    """
    if not output_path:
        base = Path(output_path) if output_path else Path.cwd()
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = f"output_clean_{timestamp}.xlsx"

    output_path = str(output_path)
    if not output_path.endswith((".xlsx", ".xls")):
        output_path += ".xlsx"

    logger.info(f"Экспорт в Excel: {output_path}")

    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="CleanData", index=False)

            # Автоширина колонок
            worksheet = writer.sheets["CleanData"]
            for col_idx, col_name in enumerate(df.columns, 1):
                max_len = len(str(col_name))
                # Проверяем длину значений
                col_data = df[col_name].astype(str)
                if len(col_data) > 0:
                    max_data_len = col_data.str.len().max()
                    max_len = max(max_len, max_data_len)
                # Ограничиваем ширину до разумных пределов
                worksheet.column_dimensions[
                    openpyxl.utils.get_column_letter(col_idx)
                ].width = min(max_len + 2, 60)

    except NameError:
        # Если openpyxl не импортирован отдельно
        df.to_excel(output_path, sheet_name="CleanData", index=False)

    logger.info(f"✅ Готово! Файл сохранён: {output_path}")
    return output_path


def interactive_mode():
    """Интерактивный режим с пошаговыми вопросами."""
    print("\n" + "█" * 60)
    print("  DAT → EXCEL CONVERTER & BUSINESS REMOVER")
    print("  (Интерактивный режим)")
    print("█" * 60)

    # 1. Входной файл
    while True:
        dat_path = input("\n📁 Введите путь к DAT-файлу: ").strip().strip("\"'")
        if os.path.exists(dat_path):
            break
        print(f"❌ Файл не найден: {dat_path}")

    # 2. Чтение
    df = read_dat_file(dat_path)
    preview_data(df)

    # 3. Удаление бизнесов?
    print("\n🔍 Хотите удалить строки, содержащие бизнесы/компании?")
    remove = input("   [Y/n]: ").strip().lower() or "y"

    if remove in ("y", "yes", "да", "д"):
        # Дополнительные ключевые слова
        extra = input(
            "   Введите дополнительные ключевые слова через запятую\n"
            "   (или оставьте пустым для стандартного набора): "
        ).strip()
        extra_keywords = set()
        if extra:
            extra_keywords = {kw.strip().lower() for kw in extra.split(",") if kw.strip()}

        df = remove_businesses(df, extra_keywords=extra_keywords)
        print(f"\n✅ После удаления бизнесов осталось строк: {len(df)}")
        preview_data(df)

    # 4. Выходной файл
    default_out = f"clean_{Path(dat_path).stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    out_path = input(f"\n💾 Путь для сохранения Excel\n"
                     f"   (Enter для '{default_out}'): ").strip().strip("\"'") or default_out

    # 5. Экспорт
    # Импортируем openpyxl.utils для автоширины колонок
    import openpyxl.utils
    export_to_excel(df, out_path)

    print("\n🎉 Программа завершена!")


def main():
    parser = argparse.ArgumentParser(
        description="DAT Flat File → Excel Converter & Business Remover",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Примеры:
  python dat_to_excel.py data.dat
  python dat_to_excel.py data.dat output.xlsx
  python dat_to_excel.py data.dat --remove
  python dat_to_excel.py data.dat --remove --extra "сеть,магазин,салон"
  python dat_to_excel.py data.dat --preview-only
        """,
    )
    parser.add_argument("input", nargs="?", help="Путь к входному DAT-файлу")
    parser.add_argument("output", nargs="?", help="Путь к выходному Excel-файлу")
    parser.add_argument(
        "--remove", "-r",
        action="store_true",
        help="Удалять строки с бизнесами/компаниями",
    )
    parser.add_argument(
        "--extra", "-e",
        type=str,
        default="",
        help="Дополнительные ключевые слова через запятую",
    )
    parser.add_argument(
        "--preview-only", "-p",
        action="store_true",
        help="Только показать предпросмотр, без сохранения",
    )
    parser.add_argument(
        "--no-preview",
        action="store_true",
        help="Не показывать предпросмотр",
    )

    args = parser.parse_args()

    # Если нет аргументов — интерактивный режим
    if not args.input:
        interactive_mode()
        return

    # Режим командной строки
    df = read_dat_file(args.input)

    if not args.no_preview:
        preview_data(df)

    if args.remove:
        extra_keywords = set()
        if args.extra:
            extra_keywords = {kw.strip().lower() for kw in args.extra.split(",") if kw.strip()}
        df = remove_businesses(df, extra_keywords=extra_keywords)

    if args.preview_only:
        logger.info("Режим предпросмотра. Выходной файл не создан.")
        return

    # Определяем выходной файл
    output = args.output
    if not output:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output = f"clean_{Path(args.input).stem}_{timestamp}.xlsx"

    import openpyxl.utils
    export_to_excel(df, output)


if __name__ == "__main__":
    main()
