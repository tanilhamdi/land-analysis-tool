# Land Analysis Tool

A comprehensive land and property analysis tool with GUI interface. Built with Python, Tkinter, and Pandas for analyzing Turkish real estate data.

## Features

- 📊 Excel dosya analizi
- 📍 İlçe sayısı hesaplama
- 🔢 TAD Portal numara analizi  
- 🏞️ Arazi vasfı dağılımı
- ✅ Durum dağılımı (kabul/red)
- 👥 Kimde görünüyor analizi
- 📏 Metrekare hesaplama
- 📐 BÜYÜKOVA sayısı

## Installation

### For Users (Windows)
1. Download `gui.exe` from [Releases](https://github.com/tanilhamdi/land-analysis-tool/releases)
2. Run the executable - no installation required!

### For Developers
```bash
pip install pandas openpyxl tkinter
python gui.py
```

## Usage

1. Click "📁 EXCEL DOSYASI SEÇ" to load your Excel file
2. Select year or use "Tüm Yıllar" for all data
3. Click any analysis button to see results
4. Results appear in the bottom text area

## Supported Excel Formats
- `.xlsx` files
- Must contain columns: YIL, İLÇE, TADPORTAL NO, ARAZİ VASFI, DURUM, KİMDE, BÜYÜKOVA

## Build Executable

```bash
pip install pyinstaller
pyinstaller --onefile --windowed gui.py
```

## License

MIT License