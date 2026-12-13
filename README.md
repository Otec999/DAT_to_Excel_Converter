<img src="./assets/banner.svg" width="100%" alt="DAT to Excel">

[English](README_EN.md) · **Русский** · [Azərbaycan](README_AZ.md)

<div align="center">

# 📊 DAT to Excel Converter

### Convert DAT flat files to Excel • Удаление бизнесов/компаний

![Python](https://img.shields.io/badge/Python-3.9+-blue?logo=python)
![PyQt6](https://img.shields.io/badge/GUI-PyQt6-green)
![Pandas](https://img.shields.io/badge/Data-Pandas-150458?logo=pandas)
![License](https://img.shields.io/badge/License-MIT-orange)

<br>

[🇷🇺 Русский](#-русский) •
[🇬🇧 English](#-english)

---

<img src="https://img.shields.io/badge/⭐_Star_if_you_like_it!-brightgreen?style=for-the-badge">

</div>

---

# 🇷🇺 Русский

## 📝 Описание

**DAT to Excel Converter** — это программа для конвертации DAT-файлов (плоский формат, flat file) в Excel (`.xlsx`). 
Главная особенность — **интеллектуальное удаление записей о компаниях и бизнесах**, 
оставляя только физических лиц.

### 🎯 Для чего это нужно?

- 📋 Обработка клиентских баз данных
- 🔍 Очистка списков контактов от юридических лиц
- 📊 Подготовка данных для анализа в Excel
- 🔄 Конвертация legacy-форматов в современный `.xlsx`

---

## ✨ Возможности

| Функция | Описание |
|---------|----------|
| 📂 **Чтение DAT** | Автоопределение кодировки (UTF-8, CP1251, Latin-1) |
| 🔀 **Разделители** | Автоопределение ( `\|` `,` `;` `TAB` ) |
| 🏢 **Удаление бизнесов** | Распознаёт >50 юридических форм на 4 языках |
| 🎯 **Точность** | Проверка каждой ячейки, а не только одной колонки |
| 🖥️ **GUI** | Удобный графический интерфейс на PyQt6 |
| ⌨️ **CLI** | Командная строка для автоматизации |
| 👁️ **Предпросмотр** | Просмотр данных перед обработкой |
| 📊 **Экспорт в Excel** | Автоширина колонок, чистый формат |
| 🔌 **Доп. ключевые слова** | Расширение набора фильтров |
| 📝 **Логирование** | Подробный лог всех операций |

---

## 🖥️ Интерфейс

### 🎮 GUI-режим (рекомендуется)

```bash
python dat_to_excel_gui.py
```

Программа открывает окно с:

| Элемент | Описание |
|---------|----------|
| 📂 **Выбор файла** | Кнопка выбора DAT-файла |
| 🏢 **Чекбокс** | Включение/отключение удаления бизнесов |
| 🔤 **Поле ввода** | Дополнительные ключевые слова |
| 🚀 **Обработать** | Запуск обработки |
| 📊 **Таблица** | Предпросмотр данных |
| 💾 **Экспорт** | Сохранение в Excel |
| 📝 **Лог** | История операций |

#### Горячие клавиши

| Клавиша | Действие |
|---------|----------|
| `Ctrl+O` | Открыть DAT-файл |
| `Ctrl+R` | Удалить бизнесы |
| `Ctrl+E` | Экспорт в Excel |
| `Ctrl+Q` | Выход |

---

### ⌨️ CLI-режим (для автоматизации)

```bash
# Интерактивный режим (с подсказками)
python dat_to_excel.py

# Простая конвертация
python dat_to_excel.py data.dat output.xlsx

# Конвертация с удалением бизнесов
python dat_to_excel.py data.dat output.xlsx --remove

# Только предпросмотр
python dat_to_excel.py data.dat --preview-only

# С дополнительными ключевыми словами
python dat_to_excel.py data.dat output.xlsx --remove --extra "магазин,сеть,салон"

# Без предпросмотра
python dat_to_excel.py data.dat --remove --no-preview
```

---

## 🧠 Как это работает

```
┌─────────────┐     ┌──────────────┐     ┌──────────────┐     ┌─────────────┐
│   DAT File  │ ──▶ │  Encoding    │ ──▶ │  Delimiter   │ ──▶ │  Read CSV   │
│  (flat file)│     │  Detection   │     │  Detection   │     │  (pandas)   │
└─────────────┘     └──────────────┘     └──────────────┘     └──────┬──────┘
                                                                     ▼
┌─────────────┐     ┌──────────────┐     ┌──────────────┐     ┌──────────────┐
│  Excel file │ ◀── │  Auto-width  │ ◀── │  Export to   │ ◀── │  Remove      │
│  (.xlsx)    │     │  Columns     │     │  .xlsx       │     │  Businesses  │
└─────────────┘     └──────────────┘     └──────────────┘     └──────────────┘
```

### 📌 Алгоритм удаления бизнесов

1. **Сканирование** — проверяется **каждая ячейка** каждой строки
2. **Поиск слов** — поиск ключевых слов в нижнем регистре
3. **Поиск аббревиатур** — распознавание сокращений (ООО, LLC, GmbH...)
4. **Мультиязычность** — словари на русском, английском, украинском, казахском

---

## 🔑 Ключевые слова (полный список)

### 🇷🇺 Русский
| Слово | Тип |
|-------|-----|
| ООО, ЗАО, ОАО, ПАО, АО, ИП | Организационно-правовые формы |
| компания, корпорация, фирма | Общие термины |
| предприятие, организация, холдинг | Бизнес-структуры |
| торговый дом, торговая компания | Специализированные |

### 🇬🇧 English
| Word | Type |
|------|------|
| LLC, LTD, Inc, Corp, GmbH | Business entities |
| Company, Corporation, Enterprise | General terms |
| Limited, Incorporated, Group | Legal forms |
| Partnership, Cooperative, Holdings | Structures |

### 🇺🇦 Украинська
- ТОВ, ПП, ФОП, АТ, прАТ, ДП

### 🇰🇿 Қазақ
- ТОО, АО, ИП

---

## 🚀 Установка

```bash
# Клонирование
git clone https://github.com/Otec999/DAT_to_Excel_Converter.git
cd DAT_to_Excel_Converter

# Установка зависимостей
pip install -r requirements.txt

# Запуск GUI
python dat_to_excel_gui.py

# Или CLI
python dat_to_excel.py
```

---

## 📦 Зависимости

| Пакет | Версия | Для чего |
|-------|--------|----------|
| **pandas** | ≥1.5.0 | Работа с данными |
| **openpyxl** | ≥3.0.0 | Создание Excel-файлов |
| **chardet** | ≥5.0.0 | Определение кодировки |
| **PyQt6** | ≥6.5.0 | Графический интерфейс |

---

## 📁 Структура проекта

```
DAT_to_Excel_Converter/
├── dat_to_excel.py          # CLI-версия (командная строка)
├── dat_to_excel_gui.py      # GUI-версия (графический интерфейс)
├── sample_data.dat          # Пример DAT-файла для тестирования
├── requirements.txt         # Зависимости
└── README.md                # Документация
```

---

## 💻 Пример использования

### Исходный DAT-файл (`sample_data.dat`):
```
ID|Name|Phone|Email|Category|Address
1|Иван Петров|+7-912-555-01-01|ivan@mail.ru|Физ.лицо|ул. Ленина, 10
2|ООО "Рога и Копыта"|+7-495-123-45-67|info@rogacomp.ru|Компания|ул. Промышленная, 5
3|Мария Сидорова|+7-912-555-02-02|maria@yandex.ru|Физ.лицо|ул. Садовая, 20
```

### Результат (после удаления бизнесов):
```
ID|Name|Phone|Email|Category|Address
1|Иван Петров|+7-912-555-01-01|ivan@mail.ru|Физ.лицо|ул. Ленина, 10
3|Мария Сидорова|+7-912-555-02-02|maria@yandex.ru|Физ.лицо|ул. Садовая, 20
```

➡️ **Строка 2 с "ООО" была удалена**

---

## ⚠️ Возможные проблемы

| Проблема | Решение |
|----------|---------|
| Не определяется разделитель | Убедитесь, что файл использует `\|` `,` `;` или `TAB` |
| Неправильная кодировка | Скрипт автоопределяет, но можно указать вручную |
| Большие файлы (>1 млн строк) | Используйте CLI-режим (он быстрее) |
| Не устанавливается PyQt6 | `pip install PyQt6 --upgrade` |

---

## 🤝 Как внести вклад

1. Fork проекта
2. Создайте ветку (`git checkout -b feature/amazing`)
3. Commit изменений (`git commit -m 'Add amazing feature'`)
4. Push (`git push origin feature/amazing`)
5. Откройте Pull Request

---

## 📄 Лицензия

MIT License — подробнее в файле LICENSE

---

<div align="center">

### ⭐ Если проект полезен, поставьте звезду!

**Автор: [Otec999](https://github.com/Otec999)**

</div>

---

---

# 🇬🇧 English

## 📝 Description

**DAT to Excel Converter** converts DAT flat files to Excel (`.xlsx`) format.
The key feature is **intelligent removal of business/company records**, 
keeping only individuals.

### 🎯 Use Cases

- 📋 Processing client databases
- 🔍 Cleaning contact lists from legal entities
- 📊 Preparing data for analysis in Excel
- 🔄 Converting legacy formats to modern `.xlsx`

---

## ✨ Features

| Feature | Description |
|---------|-------------|
| 📂 **DAT Reading** | Auto-detect encoding (UTF-8, CP1251, Latin-1) |
| 🔀 **Delimiters** | Auto-detect ( `\|` `,` `;` `TAB` ) |
| 🏢 **Business Removal** | Recognizes >50 legal forms in 4 languages |
| 🎯 **Accuracy** | Checks every cell, not just one column |
| 🖥️ **GUI** | Beautiful PyQt6 graphical interface |
| ⌨️ **CLI** | Command-line mode for automation |
| 👁️ **Preview** | See data before processing |
| 📊 **Excel Export** | Auto-width columns, clean format |
| 🔌 **Extra Keywords** | Extend the filter set |
| 📝 **Logging** | Detailed operation log |

---

## 🖥️ Interface

### 🎮 GUI Mode (recommended)

```bash
python dat_to_excel_gui.py
```

| Element | Description |
|---------|-------------|
| 📂 **File Select** | Choose DAT file |
| 🏢 **Checkbox** | Enable/disable business removal |
| 🔤 **Input Field** | Additional keywords |
| 🚀 **Process** | Start processing |
| 📊 **Table** | Data preview |
| 💾 **Export** | Save to Excel |
| 📝 **Log** | Operation history |

#### Hotkeys

| Key | Action |
|-----|--------|
| `Ctrl+O` | Open DAT file |
| `Ctrl+R` | Remove businesses |
| `Ctrl+E` | Export to Excel |
| `Ctrl+Q` | Exit |

---

### ⌨️ CLI Mode (for automation)

```bash
# Interactive mode (with prompts)
python dat_to_excel.py

# Simple conversion
python dat_to_excel.py data.dat output.xlsx

# With business removal
python dat_to_excel.py data.dat output.xlsx --remove

# Preview only
python dat_to_excel.py data.dat --preview-only

# With extra keywords
python dat_to_excel.py data.dat output.xlsx --remove --extra "shop,store,chain"

# No preview
python dat_to_excel.py data.dat --remove --no-preview
```

---

## 🧠 How It Works

```
┌─────────────┐     ┌──────────────┐     ┌──────────────┐     ┌─────────────┐
│   DAT File  │ ──▶ │  Encoding    │ ──▶ │  Delimiter   │ ──▶ │  Read CSV   │
│  (flat file)│     │  Detection   │     │  Detection   │     │  (pandas)   │
└─────────────┘     └──────────────┘     └──────────────┘     └──────┬──────┘
                                                                     ▼
┌─────────────┐     ┌──────────────┐     ┌──────────────┐     ┌──────────────┐
│  Excel file │ ◀── │  Auto-width  │ ◀── │  Export to   │ ◀── │  Remove      │
│  (.xlsx)    │     │  Columns     │     │  .xlsx       │     │  Businesses  │
└─────────────┘     └──────────────┘     └──────────────┘     └──────────────┘
```

### 📌 Business Removal Algorithm

1. **Scanning** — checks **every cell** in every row
2. **Word Search** — looks for keywords in lowercase
3. **Abbreviation Recognition** — detects acronyms (LLC, Ltd, GmbH...)
4. **Multilingual** — dictionaries in Russian, English, Ukrainian, Kazakh

---

## 🔑 Keywords (complete list)

### 🇷🇺 Russian
- ООО, ЗАО, ОАО, ПАО, АО, ИП (Legal forms)
- компания, корпорация, фирма (General terms)
- предприятие, организация, холдинг (Business structures)

### 🇬🇧 English
- LLC, LTD, Inc, Corp, GmbH (Business entities)
- Company, Corporation, Enterprise (General terms)
- Limited, Incorporated, Group (Legal forms)
- Partnership, Cooperative, Holdings (Structures)

### 🇺🇦 Ukrainian
- ТОВ, ПП, ФОП, АТ, прАТ, ДП

### 🇰🇿 Kazakh
- ТОО, АО, ИП

---

## 🚀 Installation

```bash
# Clone
git clone https://github.com/Otec999/DAT_to_Excel_Converter.git
cd DAT_to_Excel_Converter

# Install dependencies
pip install -r requirements.txt

# Run GUI
python dat_to_excel_gui.py

# Or CLI
python dat_to_excel.py
```

---

## 📦 Dependencies

| Package | Version | Purpose |
|---------|---------|---------|
| **pandas** | ≥1.5.0 | Data manipulation |
| **openpyxl** | ≥3.0.0 | Excel file creation |
| **chardet** | ≥5.0.0 | Encoding detection |
| **PyQt6** | ≥6.5.0 | Graphical interface |

---

## 📁 Project Structure

```
DAT_to_Excel_Converter/
├── dat_to_excel.py          # CLI version (command line)
├── dat_to_excel_gui.py      # GUI version (graphical interface)
├── sample_data.dat          # Sample DAT file for testing
├── requirements.txt         # Dependencies
└── README.md                # Documentation
```

---

## 💻 Usage Example

### Source DAT file (`sample_data.dat`):
```
ID|Name|Phone|Email|Category|Address
1|John Smith|+1-555-0100|john@gmail.com|Individual|123 Main St
2|TechCorp LLC|+1-555-0200|info@techcorp.com|Business|456 Oak Ave
3|Jane Doe|+1-555-0300|jane@gmail.com|Individual|789 Market St
```

### Result (after business removal):
```
ID|Name|Phone|Email|Category|Address
1|John Smith|+1-555-0100|john@gmail.com|Individual|123 Main St
3|Jane Doe|+1-555-0300|jane@gmail.com|Individual|789 Market St
```

➡️ **Row 2 with "LLC" was removed**

---

## ⚠️ Troubleshooting

| Issue | Solution |
|-------|----------|
| Delimiter not detected | Ensure file uses `\|` `,` `;` or `TAB` |
| Wrong encoding | Script auto-detects, but can be set manually |
| Large files (>1M rows) | Use CLI mode (it's faster) |
| PyQt6 install fails | `pip install PyQt6 --upgrade` |

---

## 🤝 Contributing

1. Fork the project
2. Create branch (`git checkout -b feature/amazing`)
3. Commit changes (`git commit -m 'Add amazing feature'`)
4. Push (`git push origin feature/amazing`)
5. Open Pull Request

---

## 📄 License

MIT License — see LICENSE file for details

---

<div align="center">

### ⭐ Star if you like it!

**Author: [Otec999](https://github.com/Otec999)**

</div>
