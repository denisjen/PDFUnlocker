# 🧰 PDF 全能工具箱（PDF Toolbox）

**繁體中文** | [English](README.en.md)

一款 **100% 本機離線執行** 的 Windows 桌面應用程式，整合 **批次移除 PDF 密碼／權限鎖定** 以及 **批次轉換為 Word（`.docx`）、Excel（`.xlsx`）、PowerPoint（`.pptx`）** 四大功能，內建 **繁體中文／简体中文／English／日本語 即時切換**（免重啟並自動記憶語系）與原生滑鼠拖放。

---

## ✨ 主要功能

- **🌐 四國語言即時切換**：視窗右上角隨時在 **繁體中文**、**简体中文**、**English** 與 **日本語** 之間免重啟即時切換，自動偵測系統語系並於 `~/.pdf_toolbox_config.json` 記憶偏好。
- **🔓 移除密碼（Unlock PDF）**：批次移除已知開啟密碼與禁止列印／複製／編輯權限鎖定（支援 RC4-40／RC4-128／AES-128／AES-256），內建 Windows 原生 CNG (`bcrypt.dll`) 硬體加速 AES 解密。
- **📝 轉 Word（`.docx`）**：雙引擎支援——優先使用本機 **Microsoft Word 高保真排版引擎**，並內建**純 Python 離線引擎**（免裝 Word，自動擷取標題、內嵌圖片與分頁）。
- **📊 轉 Excel（`.xlsx`）**：依 PDF 文字座標自動對齊表格欄位並辨識數值格式（保留前導零如 `00123`），支援「每頁一個工作表」或「合併至單一工作表」。
- **📽️ 轉 PPT（`.pptx`）**：
  - **高保真原排版（預設）**：透過 Windows 11 原生 `Windows.Data.Pdf` 引擎 100% 像素級還原原始 PDF 的圖表、表格、中文字型、背景與版面配置，自動配合原 PDF 頁面比例（或指定 `16:9`／`4:3`）。
  - **座標還原可編輯版面**：依 PDF 原始 `(X, Y)` 座標與字級將文字區塊精準建立為可編輯文字框，並匯出內嵌圖片。
- **📥 原生滑鼠拖放（Drag & Drop）**：直接拖放多個 PDF 檔案或整個資料夾進視窗；加密 PDF 亦可直接帶密碼轉換成 Word／Excel／PPT。
- **☕ 自願贊助支持**：所有功能 100% 免費、無廣告、不上傳檔案；若本工具對您有幫助，歡迎透過介面右上角「☕ 贊助支持」按鈕或 [PayPal.Me](https://www.paypal.me/ChengHsuehChing) 自願請作者喝杯咖啡。

---

## 🚀 快速啟動

### 方法一：雙擊腳本啟動（推薦於 Windows 本機使用）
雙擊專案內的 **`啟動PDF解鎖工具.bat`**，或在 PowerShell 執行：

```powershell
cd C:\Users\denis\.gemini\antigravity\scratch\pdf-unlocker
.\啟動PDF解鎖工具.bat
```

### 方法二：從原始碼安裝與執行
```powershell
git clone https://github.com/denisjen/PDFUnlocker.git
cd PDFUnlocker
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe main.py
```

### 方法三：獨立執行檔（`.exe`）
直接執行 `dist\PDFUnlocker.exe` 即可使用（若 Windows 11 啟用了「智慧型應用程式控制 / Smart App Control」攔截未簽章的自建 `.exe`，請改用上方 `啟動PDF解鎖工具.bat` 透過官方簽章的 `pythonw.exe` 啟動）。

### 方法四：命令列批次模式（CLI）
```powershell
# 批次移除 PDF 密碼
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" -p "你的密碼" -o "C:\path\to\unlocked"

# 批次轉 Word (.docx)
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" --to-word -p "你的密碼" -o "C:\path\to\word"

# 批次轉 Excel (.xlsx)（可加 --merge-sheets 合併為單一工作表）
.\.venv\Scripts\python.exe -m pdf_unlocker.cli "C:\path\to\pdfs" --to-excel -p "你的密碼" -o "C:\path\to\excel"

# 批次轉 PowerPoint (.pptx)（--ppt-mode 可選 visual_exact 或 editable_positioned）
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
│   ├── __init__.py              # 套件版本與 CNG AES 初始化
│   ├── i18n.py                  # 四語系辭典（繁中／簡中／英／日）與偏好儲存
│   ├── donation.py              # PayPal 自願贊助連結設定與安全驗證
│   ├── engine.py                # 核心 PDF 檢查、解密與批次解鎖引擎
│   ├── word_converter.py        # 雙引擎 PDF 轉 Word (.docx)
│   ├── office_converters.py     # PDF 轉 Excel (.xlsx) ＆ PPT (.pptx)
│   ├── cng_aes.py               # Windows CNG (bcrypt.dll) 硬體加速 AES 後端
│   ├── win_dnd.py               # 原生 Windows WM_DROPFILES 滑鼠拖放掛鉤
│   ├── gui.py                   # CustomTkinter 四模式多語系桌面介面
│   └── cli.py                   # 命令列工具
└── tests/
    ├── test_donation.py
    ├── test_engine.py
    ├── test_gui.py
    ├── test_i18n.py
    ├── test_office_converters.py
    └── test_word_converter.py
```

---

## 🧪 執行測試

```powershell
.\.venv\Scripts\python.exe -m pytest -v
```

---

## 🔒 隱私與合法使用聲明

- 所有解密與轉檔均 100% 在您的本機電腦完成，**絕不上傳任何檔案或密碼至網際網路**。
- 請僅對您擁有合法權限或已知密碼的 PDF 檔案使用本工具。
