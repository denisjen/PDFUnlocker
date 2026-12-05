# 🧰 PDF 全能工具箱（解鎖 ＆ 轉 Word／Excel／PPT）

一款 **100% 本機離線執行** 的 Windows 桌面應用程式，整合 **批次移除 PDF 密碼／權限鎖定** 以及 **批次轉換為 Word（`.docx`）、Excel（`.xlsx`）、PowerPoint（`.pptx`）** 四大功能，支援原生滑鼠拖放與加密 PDF 直接帶密碼轉換。

## ✨ 主要功能

- **四大模式一鍵切換**：
  - `🔓 移除密碼`：批次移除已知開啟密碼與禁止列印／複製／編輯權限鎖定（RC4-40／RC4-128／AES-128／AES-256）。
  - `📝 轉 Word (.docx)`：雙引擎支援——優先使用本機 **Microsoft Word 高保真排版引擎**，並內建**純 Python 離線引擎**（免裝 Word，自動擷取標題、內嵌圖片與分頁）。
  - `📊 轉 Excel (.xlsx)`：依 PDF 文字座標自動對齊表格欄位、智慧辨識數字格式（保留前導零編號如 `00123`）、自動套用標題列樣式，並支援「每頁一個工作表」或「合併至單一工作表」。
  - `📽️ 轉 PPT (.pptx)`：提供兩種按原排版還原的模式，並自動配合原 PDF 頁面比例（或指定 `16:9`／`4:3`）：
    - **高保真原排版（預設）**：透過 Windows 11 原生 `Windows.Data.Pdf` 引擎 100% 像素級還原原始 PDF 的圖表、表格、中文字型、背景與版面配置。
    - **座標還原可編輯版面**：依 PDF 原始 `(X, Y)` 座標與字級將各文字區塊精準建立為可編輯的 PowerPoint 文字框，並匯出內嵌圖片。
- **加密 PDF 免先解鎖也能直轉**：任何轉檔模式只要填入共用密碼或單檔密碼，就會自動解密並輸出對應的 Office 檔案。
- **原生 Windows 滑鼠拖放（Drag & Drop）**：直接拖放多個 PDF 檔案或整個資料夾進視窗即可加入批次清單。
- **深色／淺色／跟隨系統主題切換**與即時進度條、取消作業支援。

---

## 🚀 快速啟動

### 方法一：雙擊腳本啟動（推薦於本機使用）

雙擊專案資料夾中的 **`啟動PDF解鎖工具.bat`**（或在 PowerShell 執行 `.\啟動PDF解鎖工具.bat`）。

### 方法二：執行獨立 `.exe` 執行檔

開啟 `dist\PDFUnlocker.exe` 即可使用（不需安裝 Python）。

> **提示**：若 Windows 啟用了「智慧型應用程式控制（Smart App Control）」而攔截未簽章的自建 `.exe`，請使用「方法一：`啟動PDF解鎖工具.bat`」。

### 方法三：命令列批次模式（CLI）

```powershell
cd C:\Users\denis\.gemini\antigravity\scratch\pdf-unlocker

# 1. 批次移除 PDF 密碼
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" -p "你的密碼" -o "C:\path\to\unlocked"

# 2. 批次轉 Word (.docx)
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" --to-word -p "你的密碼" -o "C:\path\to\word"

# 3. 批次轉 Excel (.xlsx)（可加 --merge-sheets 合併為單一工作表）
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" --to-excel -p "你的密碼" -o "C:\path\to\excel"

# 4. 批次轉 PowerPoint (.pptx)（可加 --slide-ratio 16:9 或 4:3）
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" --to-ppt -p "你的密碼" -o "C:\path\to\ppt"
```

---

## 🛠️ 專案結構

```text
pdf-unlocker/
├── main.py                      # GUI 主程式入口
├── 啟動PDF解鎖工具.bat           # Windows 雙擊快速啟動腳本
├── build_exe.bat                # 一鍵重新打包 PDFUnlocker.exe
├── pdf_unlocker.spec            # PyInstaller 打包設定檔
├── assets/app.ico               # 多解析度應用程式圖示
├── pdf_unlocker/
│   ├── __init__.py              # 套件初始化與自動啟用 AES 解密後端
│   ├── engine.py                # 核心 PDF 檢查、解密與批次處理引擎
│   ├── word_converter.py        # 雙引擎 PDF 轉 Word (.docx)
│   ├── office_converters.py     # 純 Python PDF 轉 Excel (.xlsx) ＆ PPT (.pptx)
│   ├── cng_aes.py               # Windows CNG (bcrypt.dll) 硬體加速 AES 支援
│   ├── win_dnd.py               # 原生 Windows WM_DROPFILES 滑鼠拖放掛鉤
│   ├── gui.py                   # CustomTkinter 四模式現代化桌面介面
│   └── cli.py                   # 命令列工具
├── dist/PDFUnlocker.exe         # 打包完成的單一獨立執行檔
└── tests/
    ├── test_engine.py           # 解密引擎與批次測試
    ├── test_word_converter.py   # PDF 轉 Word 測試
    ├── test_office_converters.py# PDF 轉 Excel ＆ PPT 測試
    └── test_gui.py              # 四模式 GUI 與即時拖放整合測試
```

---

## 🧪 執行測試

```powershell
cd C:\Users\denis\.gemini\antigravity\scratch\pdf-unlocker
.\.venv\Scripts\python.exe -m pytest -v
```
