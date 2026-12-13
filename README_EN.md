<img src="./assets/banner.svg" width="100%" alt="DAT to Excel">

**English** · [Русский](README_RU.md) · [Azərbaycan](README_AZ.md)

<div align="center">

# 📊 DAT to Excel Converter

### Convert DAT flat files to Excel • Business and company removal

![Python](https://img.shields.io/badge/Python-3.9+-blue?logo=python)
![PyQt6](https://img.shields.io/badge/GUI-PyQt6-green)
![Pandas](https://img.shields.io/badge/Data-Pandas-150458?logo=pandas)
![License](https://img.shields.io/badge/License-MIT-orange)

<br>

<img src="https://img.shields.io/badge/⭐_Star_if_you_like_it!-brightgreen?style=for-the-badge">

</div>

---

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
