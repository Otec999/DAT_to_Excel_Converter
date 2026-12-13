<img src="./assets/banner.svg" width="100%" alt="DAT to Excel">

[English](README_EN.md) · [Русский](README_RU.md) · **Azərbaycan**

<div align="center">

# 📊 DAT to Excel Converter

### DAT düz fayllarının Excel-ə çevrilməsi • Biznes və şirkət qeydlərinin silinməsi

![Python](https://img.shields.io/badge/Python-3.9+-blue?logo=python)
![PyQt6](https://img.shields.io/badge/GUI-PyQt6-green)
![Pandas](https://img.shields.io/badge/Data-Pandas-150458?logo=pandas)
![License](https://img.shields.io/badge/License-MIT-orange)

<br>

<img src="https://img.shields.io/badge/⭐_Star_if_you_like_it!-brightgreen?style=for-the-badge">

</div>

---

## 📝 Təsvir

**DAT to Excel Converter** DAT düz fayllarını Excel (`.xlsx`) formatına çevirir.
Əsas xüsusiyyət **biznes və şirkət qeydlərinin ağıllı silinməsidir**: yalnız fiziki şəxslər qalır.

### 🎯 İstifadə halları

- 📋 Müştəri verilənlər bazalarının işlənməsi
- 🔍 Əlaqə siyahılarının hüquqi şəxslərdən təmizlənməsi
- 📊 Excel-də analiz üçün məlumatın hazırlanması
- 🔄 Köhnə formatların müasir `.xlsx` formatına çevrilməsi

---

## ✨ İmkanlar

| Funksiya | Təsvir |
|---------|-------------|
| 📂 **DAT oxunması** | Kodlaşdırmanın avtomatik təyini (UTF-8, CP1251, Latin-1) |
| 🔀 **Ayırıcılar** | Avtomatik təyin ( `\|` `,` `;` `TAB` ) |
| 🏢 **Bizneslərin silinməsi** | 4 dildə 50-dən çox hüquqi formanı tanıyır |
| 🎯 **Dəqiqlik** | Yalnız bir sütunu yox, hər xananı yoxlayır |
| 🖥️ **GUI** | Səliqəli PyQt6 qrafik interfeysi |
| ⌨️ **CLI** | Avtomatlaşdırma üçün əmr sətri rejimi |
| 👁️ **Önbaxış** | Emaldan əvvəl məlumatı görmək |
| 📊 **Excel ixracı** | Sütunların avtomatik eni, təmiz format |
| 🔌 **Əlavə açar sözlər** | Süzgəc dəstini genişləndirmək |
| 📝 **Jurnal** | Əməliyyatların ətraflı jurnalı |

---

## 🖥️ İnterfeys

### 🎮 GUI rejimi (tövsiyə olunur)

```bash
python dat_to_excel_gui.py
```

| Element | Təsvir |
|---------|-------------|
| 📂 **Fayl seçimi** | DAT faylını seçmək |
| 🏢 **Qeyd xanası** | Bizneslərin silinməsini açmaq və ya bağlamaq |
| 🔤 **Daxiletmə sahəsi** | Əlavə açar sözlər |
| 🚀 **Emal** | Emalı başlatmaq |
| 📊 **Cədvəl** | Məlumatın önbaxışı |
| 💾 **İxrac** | Excel-ə saxlamaq |
| 📝 **Jurnal** | Əməliyyat tarixçəsi |

#### İsti düymələr

| Düymə | Əməliyyat |
|-----|--------|
| `Ctrl+O` | DAT faylını açmaq |
| `Ctrl+R` | Biznesləri silmək |
| `Ctrl+E` | Excel-ə ixrac |
| `Ctrl+Q` | Çıxış |

---

### ⌨️ CLI rejimi (avtomatlaşdırma üçün)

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

## 🧠 Necə işləyir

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

### 📌 Bizneslərin silinməsi alqoritmi

1. **Skanlama** — hər sətirdə **hər xana** yoxlanılır
2. **Söz axtarışı** — açar sözlər kiçik hərflə axtarılır
3. **Abbreviatura tanıma** — qısaltmaları tapır (LLC, Ltd, GmbH...)
4. **Çoxdillilik** — lüğətlər rus, ingilis, ukrayna və qazax dillərindədir

---

## 🔑 Açar sözlər (tam siyahı)

### 🇷🇺 Rus dili
- ООО, ЗАО, ОАО, ПАО, АО, ИП (Hüquqi formalar)
- компания, корпорация, фирма (Ümumi terminlər)
- предприятие, организация, холдинг (Biznes strukturları)

### 🇬🇧 İngilis dili
- LLC, LTD, Inc, Corp, GmbH (Biznes subyektləri)
- Company, Corporation, Enterprise (Ümumi terminlər)
- Limited, Incorporated, Group (Hüquqi formalar)
- Partnership, Cooperative, Holdings (Strukturlar)

### 🇺🇦 Ukrayna dili
- ТОВ, ПП, ФОП, АТ, прАТ, ДП

### 🇰🇿 Qazax dili
- ТОО, АО, ИП

---

## 🚀 Quraşdırma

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

## 📦 Asılılıqlar

| Paket | Versiya | Təyinat |
|---------|---------|---------|
| **pandas** | ≥1.5.0 | Məlumatla iş |
| **openpyxl** | ≥3.0.0 | Excel faylının yaradılması |
| **chardet** | ≥5.0.0 | Kodlaşdırmanın təyini |
| **PyQt6** | ≥6.5.0 | Qrafik interfeys |

---

## 📁 Layihənin strukturu

```
DAT_to_Excel_Converter/
├── dat_to_excel.py          # CLI version (command line)
├── dat_to_excel_gui.py      # GUI version (graphical interface)
├── sample_data.dat          # Sample DAT file for testing
├── requirements.txt         # Dependencies
└── README.md                # Documentation
```

---

## 💻 İstifadə nümunəsi

### Mənbə DAT faylı (`sample_data.dat`):
```
ID|Name|Phone|Email|Category|Address
1|John Smith|+1-555-0100|john@gmail.com|Individual|123 Main St
2|TechCorp LLC|+1-555-0200|info@techcorp.com|Business|456 Oak Ave
3|Jane Doe|+1-555-0300|jane@gmail.com|Individual|789 Market St
```

### Nəticə (bizneslər silindikdən sonra):
```
ID|Name|Phone|Email|Category|Address
1|John Smith|+1-555-0100|john@gmail.com|Individual|123 Main St
3|Jane Doe|+1-555-0300|jane@gmail.com|Individual|789 Market St
```

➡️ **"LLC" olan 2-ci sətir silindi**

---

## ⚠️ Mümkün problemlər

| Problem | Həll |
|-------|----------|
| Ayırıcı tapılmır | Faylın `\|` `,` `;` və ya `TAB` istifadə etdiyinə əmin olun |
| Yanlış kodlaşdırma | Skript onu avtomatik təyin edir, lazım olsa əl ilə də göstərmək olar |
| Böyük fayllar (1 milyondan çox sətir) | CLI rejimindən istifadə edin (daha sürətlidir) |
| PyQt6 quraşdırılmır | `pip install PyQt6 --upgrade` |

---

## 🤝 Töhfə

1. Layihəni fork edin
2. Budaq yaradın (`git checkout -b feature/amazing`)
3. Dəyişiklikləri commit edin (`git commit -m 'Add amazing feature'`)
4. Push edin (`git push origin feature/amazing`)
5. Pull Request açın

---

## 📄 Lisenziya

MIT License — təfərrüatlar LICENSE faylındadır

---

<div align="center">

### ⭐ Bəyəndinizsə, ulduz qoyun!

**Müəllif: [Otec999](https://github.com/Otec999)**

</div>
