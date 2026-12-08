# 🧰 PDF Toolbox (PDF Unlocker & Office Converter)

[繁體中文](README.md) | **English**

A **100% local, offline** Windows desktop application for **batch PDF password & restriction removal** and **batch PDF conversion to Word (`.docx`), Excel (`.xlsx`), and PowerPoint (`.pptx`)**. Features **instant 4-language live switching** (Traditional Chinese, Simplified Chinese, English, Japanese) and native Windows Drag & Drop.

---

## ✨ Key Features

- **🌐 Live 4-Language UI**: Switch seamlessly between **繁體中文**, **简体中文**, **English**, and **日本語** from the top bar without restarting. Automatically detects OS locale and remembers your choice in `~/.pdf_toolbox_config.json`.
- **🔓 Batch Unlock PDF**: Remove known open passwords and print/copy/edit restrictions across **RC4-40, RC4-128, AES-128, and AES-256** PDFs. Includes a built-in Windows native CNG (`bcrypt.dll`) hardware-accelerated AES backend requiring zero unsigned third-party native DLLs.
- **📝 PDF to Word (`.docx`)**: Dual-engine conversion:
  - **Microsoft Word High-Fidelity Engine (Auto-preferred)**: Uses installed Microsoft Word via COM automation to preserve complex tables, columns, and rich layouts (encrypted PDFs are decrypted automatically with no popup prompts).
  - **Built-in Fast Offline Engine**: 100% pure-Python OpenXML generator that works even without Microsoft Word, exporting headings, embedded PNG/JPEG images, and page breaks.
- **📊 PDF to Excel (`.xlsx`)**: Pure-Python OpenXML workbook generator with `(X, Y)` coordinate-based column alignment, automatic numeric detection (while preserving leading-zero IDs like `00123`), styled header rows, and **Per-Page Sheets** or **Single Merged Sheet** modes.
- **📽️ PDF to PowerPoint (`.pptx`)**:
  - **Exact Visual Layout (Default)**: Uses Windows 11's native `Windows.Data.Pdf` renderer for 100% pixel-exact slide fidelity preserving charts, tables, fonts, backgrounds, and exact PDF aspect ratio (or `16:9` / `4:3`).
  - **Editable Positioned Text Boxes**: Maps original PDF `(X, Y)` coordinates and scaled font sizes into editable PowerPoint text boxes alongside extracted images.
- **📥 Native Windows Drag & Drop**: Drag multiple PDFs or entire folders directly into the window (built on Microsoft-signed `user32.dll` / `shell32.dll` `WM_DROPFILES`). Encrypted PDFs can be converted directly to Word/Excel/PPT in one step.
- **☕ Voluntary Support**: All features are 100% free, offline, and ad-free. If this tool saves you time, you can optionally buy the developer a coffee via the in-app **Support** dialog or [PayPal.Me](https://www.paypal.me/ChengHsuehChing).

---

## 🚀 Quick Start

### Option 1: Double-Click Launcher (Recommended on Windows)
Double-click **`啟動PDF解鎖工具.bat`** in the project folder, or run from PowerShell:

```powershell
cd C:\Users\denis\.gemini\antigravity\scratch\pdf-unlocker
.\啟動PDF解鎖工具.bat
```

### Option 2: Run from Source
```powershell
git clone https://github.com/denisjen/PDFUnlocker.git
cd PDFUnlocker
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe main.py
```

### Option 3: Build / Run Standalone `.exe`
Run `build_exe.bat` (or `.\.venv\Scripts\python.exe -m PyInstaller --clean --noconfirm pdf_unlocker.spec`) to build `dist\PDFUnlocker.exe`.

> **Note for Windows 11 Smart App Control users**: Windows 11 Smart App Control blocks unsigned self-built `.exe` binaries unless commercially code-signed. On machines with Smart App Control enabled, use **Option 1 (`啟動PDF解鎖工具.bat`)**, which runs through the officially signed `pythonw.exe` interpreter with full GUI, icon, and Drag & Drop support.

### Option 4: Command-Line Interface (CLI)
```powershell
# Batch unlock PDFs
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" -p "your_password" -o "C:\path\to\unlocked"

# Batch convert PDFs to Word (.docx)
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" --to-word -p "your_password" -o "C:\path\to\word"

# Batch convert PDFs to Excel (.xlsx) (add --merge-sheets for a single worksheet)
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" --to-excel -p "your_password" -o "C:\path\to\excel"

# Batch convert PDFs to PowerPoint (.pptx) (--ppt-mode visual_exact | editable_positioned)
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" --to-ppt -p "your_password" -o "C:\path\to\ppt"
```

---

## 🛠️ Project Structure

```text
pdf-unlocker/
├── main.py                      # GUI entry point
├── 啟動PDF解鎖工具.bat           # Windows double-click launcher
├── build_exe.bat                # One-click PyInstaller build script
├── pdf_unlocker.spec            # PyInstaller spec
├── assets/app.ico               # Multi-resolution app icon
├── pdf_unlocker/
│   ├── __init__.py              # Package version & CNG AES bootstrap
│   ├── i18n.py                  # 4-language catalogs (zh_TW, zh_CN, en, ja) & preferences
│   ├── donation.py              # Voluntary PayPal donation URL builder & validation
│   ├── engine.py                # Core PDF inspection, decryption & batch unlock engine
│   ├── word_converter.py        # Dual-engine PDF to Word (.docx) converter
│   ├── office_converters.py     # PDF to Excel (.xlsx) & PowerPoint (.pptx) converters
│   ├── cng_aes.py               # Windows CNG (bcrypt.dll) hardware-accelerated AES backend
│   ├── win_dnd.py               # Native Windows WM_DROPFILES Drag & Drop hook
│   ├── gui.py                   # CustomTkinter 4-mode multi-language desktop GUI
│   └── cli.py                   # CLI tool
└── tests/
    ├── test_donation.py
    ├── test_engine.py
    ├── test_gui.py
    ├── test_i18n.py
    ├── test_office_converters.py
    └── test_word_converter.py
```

---

## 🧪 Running Tests

```powershell
.\.venv\Scripts\python.exe -m pytest -v
```

---

## ☕ Support the Project

If you find PDF Toolbox helpful, voluntary donations via PayPal are always appreciated:
👉 https://www.paypal.me/ChengHsuehChing

---

## 🔒 Privacy & Responsible Use

- All PDF inspection, decryption, and Office conversions run **100% locally on your computer** — no files or passwords are ever uploaded.
- Please use this tool only on PDF documents you own or are authorized to access.
