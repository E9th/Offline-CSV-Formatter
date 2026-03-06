# Offline CSV Formatter

A **privacy-first** desktop application that converts messy CSV files into clean, formatted Excel (.xlsx) files — completely offline, no internet required.

## Features

- **UTF-8 Encoding Enforcement** — Auto-detects file encoding (including Thai/BOM) and converts to UTF-8
- **Leading Zero Preservation** — Detects phone numbers, postal codes, and IDs; keeps leading zeros intact
- **Smart Date Formatting** — Configurable date format output (DD/MM/YYYY, MM/DD/YYYY, YYYY-MM-DD)
- **Drag & Drop** — Simply drag a CSV file into the app window
- **Progress Indicator** — Visual progress bar during conversion
- **Offline-Only** — No network calls, your data never leaves your machine
- **Auto Column Width** — Automatically sizes Excel columns for readability
- **Multi-Delimiter Support** — Handles comma, semicolon, tab, and pipe delimited files

## Tech Stack

| Component | Technology |
|-----------|-----------|
| Language | Python 3.10+ |
| UI Framework | CustomTkinter |
| Data Engine | Pandas + openpyxl |
| Encoding Detection | chardet |
| Drag & Drop | tkinterdnd2 |
| Packaging | PyInstaller |

## Quick Start

### 1. Install Dependencies

```bash
pip install -r requirements.txt
```

### 2. Run the Application

```bash
python main.py
```

### 3. Build Standalone Executable

```bash
# Windows / macOS / Linux
pyinstaller build.spec
```

The output will be in `dist/OfflineCSVFormatter/`.

## Project Structure

```
Offline-CSV-Formatter/
├── main.py              # Entry point
├── build.spec           # PyInstaller build config
├── requirements.txt     # Python dependencies
├── src/
│   ├── __init__.py
│   ├── engine.py        # Core CSV→XLSX conversion engine
│   └── app.py           # CustomTkinter UI application
├── tests/
│   ├── __init__.py
│   └── test_engine.py   # Unit tests for the engine
└── README.md
```

## Usage

1. Launch the app (`python main.py`)
2. **Drag & drop** a CSV file onto the window, or click **Upload CSV** to browse
3. Adjust settings (date format, output location) via the **⚙️ Settings** button
4. Click **🚀 Convert to XLSX**
5. The formatted Excel file is saved alongside the original (or to your chosen folder)

## Running Tests

```bash
pip install pytest
pytest tests/ -v
```

## License

MIT