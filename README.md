# 🧰 PDF 全能工具箱 / PDF Toolbox

**繁體中文** | **简体中文** | **English** | **日本語** — 一款 **100% 本機離線執行** 的 Windows 桌面應用程式，整合 **批次移除 PDF 密碼／權限鎖定** 以及 **批次轉換為 Word（`.docx`）、Excel（`.xlsx`）、PowerPoint（`.pptx`）** 四大功能，內建 **繁體中文／简体中文／English／日本語 即時切換**（免重啟並自動記憶語系）與原生滑鼠拖放。

A **100% local, offline** Windows desktop application for **batch PDF password/restriction removal** and **batch PDF conversion to Word (`.docx`), Excel (`.xlsx`), and PowerPoint (`.pptx`)**, featuring **live Traditional Chinese / Simplified Chinese / English / Japanese switching** and native Windows Drag & Drop.

---

## ✨ 主要功能 / Key Features

- **🌐 多語言即時切換（Multi-language UI）**：視窗右上角隨時在 **繁體中文**、**简体中文**、**English** 與 **日本語** 之間免重啟即時切換，並自動偵測系統語系及保存偏好於 `~/.pdf_toolbox_config.json`。
- **🔓 移除密碼（Unlock PDF）**：批次移除已知開啟密碼與禁止列印／複製／編輯權限鎖定（RC4-40／RC4-128／AES-128／AES-256），內建 Windows 原生 CNG (`bcrypt.dll`) 硬體加速 AES 解密。
- **📝 轉 Word（`.docx`）**：雙引擎支援——優先使用本機 **Microsoft Word 高保真排版引擎**，並內建**純 Python 離線引擎**（免裝 Word，擷取標題、內嵌圖片與分頁）。
- **📊 轉 Excel（`.xlsx`）**：依 PDF 文字座標自動對齊欄位與辨識數值（保留前導零如 `00123`），支援「每頁一個工作表」或「合併至單一工作表」。
- **📽️ 轉 PPT（`.pptx`）**：
  - **高保真原排版（Exact Visual Layout，預設）**：透過 Windows 11 原生 `Windows.Data.Pdf` 引擎 100% 像素級還原原始版面、圖表、表格與中文字型，自動配合原 PDF 頁面比例。
  - **座標還原可編輯版面（Editable Positioned）**：依 PDF 原始 `(X, Y)` 座標與字級建立可編輯文字框並匯出圖片。
- **📥 原生滑鼠拖放（Native Drag & Drop）**：直接拖放多個 PDF 或整個資料夾進視窗；加密 PDF 亦可直接帶密碼轉換成 Word／Excel／PPT。
- **☕ 自願贊助支持（Voluntary PayPal Support）**：所有功能保持 100% 免費，視窗右上角提供「☕ 贊助支持」按鈕，可選擇建議金額（`$3` / `$5` / `$10` / 自訂）或一鍵複製連結，透過官方瀏覽器前往 PayPal 贊助開發者。

### 設定您自己的 PayPal 收款連結
修改 `pdf_unlocker/donation.py` 中的 `DEFAULT_PAYPAL_URL`：
- PayPal.Me 連結（支援自動帶入建議金額）：`https://www.paypal.com/paypalme/你的帳號`
- 或 PayPal Donate 按鈕網址：`https://www.paypal.com/donate/?hosted_button_id=你的按鈕ID`

---

## 🚀 快速啟動 / Quick Start

### Windows 本機啟動（推薦 / Recommended）
雙擊專案內的 **`啟動PDF解鎖工具.bat`**，或在 PowerShell 執行：

```powershell
cd C:\Users\denis\.gemini\antigravity\scratch\pdf-unlocker
.\啟動PDF解鎖工具.bat
```

### 獨立執行檔（Standalone `.exe`）
開啟 `dist\PDFUnlocker.exe` 即可使用（若 Windows 11 啟用了「智慧型應用程式控制 / Smart App Control」，請改用上方 `啟動PDF解鎖工具.bat`，透過官方簽章的 `pythonw.exe` 執行）。

### 命令列模式（CLI）

```powershell
# Unlock PDFs
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" -p "password" -o "C:\path\to\unlocked"

# Convert PDFs to Word / Excel / PowerPoint
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" --to-word -p "password" -o "C:\path\to\word"
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" --to-excel -p "password" -o "C:\path\to\excel"
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" --to-ppt -p "password" -o "C:\path\to\ppt"
```

---

## 🛠️ 專案結構 / Project Structure

```text
pdf-unlocker/
├── main.py                      # GUI entry point
├── 啟動PDF解鎖工具.bat           # Windows double-click launcher
├── build_exe.bat                # One-click PyInstaller build script
├── pdf_unlocker.spec            # PyInstaller spec
├── assets/app.ico               # Multi-resolution app icon
├── pdf_unlocker/
│   ├── __init__.py              # Package version & CNG AES bootstrap
│   ├── i18n.py                  # Multi-language catalogs (zh_TW, en) & preferences
│   ├── engine.py                # Core PDF inspection, decryption & batch unlock
│   ├── word_converter.py        # Dual-engine PDF to Word (.docx)
│   ├── office_converters.py     # PDF to Excel (.xlsx) & PPT (.pptx)
│   ├── cng_aes.py               # Windows CNG (bcrypt.dll) AES backend
│   ├── win_dnd.py               # Native Windows WM_DROPFILES drag & drop
│   ├── gui.py                   # CustomTkinter 4-mode multi-language GUI
│   └── cli.py                   # CLI tool
└── tests/
    ├── test_engine.py
    ├── test_i18n.py
    ├── test_word_converter.py
    ├── test_office_converters.py
    └── test_gui.py
```

---

## 🧪 執行測試 / Running Tests

```powershell
cd C:\Users\denis\.gemini\antigravity\scratch\pdf-unlocker
.\.venv\Scripts\python.exe -m pytest -v
```
