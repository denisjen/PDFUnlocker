"""Internationalization (i18n) catalog and preference storage for PDF Toolbox."""

from __future__ import annotations

import json
import locale
from pathlib import Path
from typing import Any

DEFAULT_LANGUAGE = "zh_TW"

SUPPORTED_LANGUAGES: dict[str, str] = {
    "zh_TW": "繁體中文",
    "zh_CN": "简体中文",
    "en": "English",
    "ja": "日本語",
}

TRANSLATIONS: dict[str, dict[str, str]] = {
    "zh_TW": {
        # Window & Header
        "app_title": "PDF 全能工具箱（解鎖 ＆ 轉 Word／Excel／PPT）  v{version}",
        "header_title": "🧰 PDF 全能工具箱",
        "pill_offline": "100% 本機離線處理",
        "pill_dnd": "📥 支援滑鼠拖放",
        "header_subtitle": "批次移除 PDF 密碼與權限鎖定，並支援批次轉換為 Word (.docx)、Excel (.xlsx) 與 PowerPoint (.pptx)",
        # Theme switcher
        "theme_dark": "深色",
        "theme_light": "淺色",
        "theme_system": "系統",
        # 4 Function Modes
        "mode_unlock": "🔓 移除密碼",
        "mode_to_word": "📝 轉 Word (.docx)",
        "mode_to_excel": "📊 轉 Excel (.xlsx)",
        "mode_to_ppt": "📽️ 轉 PPT (.pptx)",
        # Toolbar
        "btn_add_files": "＋ 新增 PDF 檔案",
        "btn_add_folder": "📁 加入資料夾",
        "cb_include_subfolders": "包含子資料夾",
        "btn_rescan": "🔄 重新檢查",
        "btn_clear_done": "清除已完成",
        "btn_clear_all": "清空清單",
        # Queue Table Header & Empty State
        "col_files": "PDF 檔案清單",
        "col_status": "鎖定狀態",
        "col_per_file_pw": "個別密碼（選填）",
        "col_actions": "操作",
        "empty_title": "📥 直接將 PDF 檔案或資料夾拖放到這裡",
        "empty_subtitle": "支援一次拖入多個 PDF 或整個資料夾，或點擊上方「＋ 新增 PDF 檔案」／「📁 加入資料夾」開始批次處理",
        # Row Badges
        "badge_unlocked": "🔓 無密碼",
        "badge_owner_locked": "🛡️ 僅權限鎖定",
        "badge_user_locked": "🔒 需開啟密碼",
        "badge_invalid": "⚠️ 無法讀取",
        "badge_processing": "⏳ 處理中...",
        "badge_success": "✅ 解鎖成功",
        "badge_converted": "✅ 轉換成功",
        "badge_already_unlocked": "⏭️ 已略過",
        "badge_wrong_password": "❌ 密碼錯誤",
        "badge_needs_password": "🔑 請輸入密碼",
        "badge_error": "❌ 處理失敗",
        "badge_cancelled": "⏹ 已取消",
        # Row placeholders & details
        "row_pw_global": "使用共用密碼",
        "row_pw_optional": "免填密碼（可選）",
        "row_pw_none": "不需密碼",
        "row_pages": "{count} 頁",
        "row_processing_unlock": "正在移除密碼與加密限制...",
        "row_processing_convert": "正在轉換為 {format_name} ({ext})...",
        # Password Card
        "pw_card_title": "🔑 共用密碼設定",
        "pw_placeholder": "輸入 PDF 開啟密碼（若各檔密碼不同可在上方個別填寫）",
        "cb_show_pw": "顯示密碼",
        "pw_hint_unlock": "提示：僅有限制列印／複製（🛡️ 僅權限鎖定）的檔案不需密碼即可直接移除限制。",
        "pw_hint_word": "提示：若 PDF 設有密碼，填入後將自動解密並轉為 Word (.docx)；無密碼檔案留空即可。",
        "pw_hint_excel": "提示：會自動依 PDF 文字座標對齊欄位並辨識數字轉為 Excel (.xlsx)；加密檔填入密碼即可直轉。",
        "pw_hint_ppt": "提示：每頁 PDF 自動轉為 PowerPoint (.pptx) 投影片；加密檔填入密碼即可直轉。",
        # Unlock Settings Card
        "unlock_card_title": "💾 解鎖輸出設定",
        "cb_skip_unlocked": "略過未加密檔案",
        "rb_same_folder": "原資料夾另存",
        "rb_custom_folder": "指定輸出資料夾",
        "rb_overwrite": "直接覆寫原檔",
        "lbl_suffix": "檔名後綴：",
        "hint_suffix": "例：合約.pdf → 合約_unlocked.pdf",
        "ph_custom_dir": "尚未選擇輸出資料夾...",
        "btn_browse": "瀏覽...",
        "warn_overwrite": "⚠️ 注意：解鎖成功後將直接取代原始 PDF 檔案，無法還原！",
        # Word Settings Card
        "word_card_title": "📝 Word (.docx) 轉換設定",
        "word_engine_auto": "自動（優先 Word 高保真）",
        "word_engine_msword": "Microsoft Word 高保真排版",
        "word_engine_builtin": "內建極速離線引擎（免開 Word）",
        "rb_word_same": "原資料夾輸出 (.docx)",
        "cb_word_images": "匯出內嵌圖片",
        "cb_word_breaks": "保留原始分頁",
        "ph_word_dir": "尚未選擇 Word 輸出資料夾...",
        # Excel Settings Card
        "excel_card_title": "📊 Excel (.xlsx) 轉換設定",
        "excel_sheet_per_page": "每頁一個工作表",
        "excel_sheet_single": "合併至單一工作表",
        "rb_excel_same": "原資料夾輸出 (.xlsx)",
        "cb_excel_header": "自動套用標題列樣式與數值格式辨識",
        "ph_excel_dir": "尚未選擇 Excel 輸出資料夾...",
        # PPT Settings Card
        "ppt_card_title": "📽️ PowerPoint (.pptx) 轉換設定",
        "ppt_layout_visual": "高保真原排版（100% 還原）",
        "ppt_layout_editable": "座標還原可編輯版面",
        "ppt_ratio_auto": "依原 PDF 比例",
        "ppt_ratio_16_9": "寬螢幕 16:9",
        "ppt_ratio_4_3": "標準 4:3",
        "rb_ppt_same": "原資料夾輸出 (.pptx)",
        "ppt_hint_visual": "100% 像素級還原原始 PDF 版面、圖表、表格、中文字型與配色。",
        "cb_ppt_images": "按原始座標建立可編輯文字框，並匯出內嵌圖片",
        "ph_ppt_dir": "尚未選擇 PPT 輸出資料夾...",
        # Footer & Primary Buttons
        "btn_open_output": "📂 開啟輸出位置",
        "btn_stop": "⏹ 停止處理",
        "btn_start_unlock": "🔓 開始批次解鎖",
        "btn_start_word": "📝 開始批次轉 Word",
        "btn_start_excel": "📊 開始批次轉 Excel",
        "btn_start_ppt": "📽️ 開始批次轉 PPT",
        # Status messages
        "status_ready": "準備就緒：請加入或拖放 PDF 檔案以開始批次處理",
        "status_summary": "清單共 {total} 個檔案｜已勾選 {selected} 個（🔒 {user_locked} 個需密碼、🛡️ {owner_locked} 個權限鎖定、🔓 {unlocked} 個無密碼）",
        "status_already_in_list": "所選檔案皆已在清單中",
        "status_inspecting": "正在檢查 {count} 個 PDF 檔案...",
        "status_busy_drop": "目前正在批次處理中，請待完成後再拖放檔案",
        "status_drop_none": "拖放的項目中找不到 PDF 檔案（已略過 {ignored} 個非 PDF 項目）",
        "status_drop_added": "已透過拖放加入 {added} 個 PDF 檔案（已略過 {ignored} 個非 PDF 項目）",
        "status_stopping": "正在停止剩餘作業...",
        "status_starting_unlock": "開始批次解鎖 0 / {total} ...",
        "status_starting_convert": "開始批次轉 {format_name} 0 / {total} ...",
        "status_progress": "正在處理 {index} / {total}：{filename}（{message}）",
        # Localized outcome messages for rows & summary
        "msg_unlock_success": "解鎖成功（共 {pages} 頁）",
        "msg_unlock_already": "此檔案原本就沒有密碼（已略過）",
        "msg_unlock_wrong_pw": "密碼錯誤，無法解密",
        "msg_unlock_needs_pw": "此檔案需要開啟密碼",
        "msg_unlock_cancelled": "使用者已取消",
        "msg_convert_word_msword": "轉換成功（Word 高保真引擎，共 {pages} 頁）",
        "msg_convert_word_builtin": "轉換成功（內建離線引擎，共 {pages} 頁）",
        "msg_convert_excel": "轉換成功（共 {pages} 頁）",
        "msg_convert_ppt_visual": "轉換成功（高保真原排版，共 {pages} 張投影片）",
        "msg_convert_ppt_editable": "轉換成功（座標還原可編輯，共 {pages} 張投影片）",
        "msg_convert_wrong_pw": "密碼錯誤，無法解密轉換",
        "msg_convert_needs_pw": "此 PDF 需要開啟密碼才能轉換",
        "msg_convert_cancelled": "使用者已取消",
        # Summary parts
        "sum_unlock_prefix": "批次解鎖完成：",
        "sum_convert_prefix": "批次轉 {format_name} 完成：",
        "sum_ok_unlock": "✅ 成功 {count}",
        "sum_ok_convert": "✅ 成功轉換 {count} 個 {format_name} 檔",
        "sum_skipped": "⏭️ 略過 {count}",
        "sum_pw_issue": "🔑 密碼問題 {count}",
        "sum_failed": "❌ 失敗 {count}",
        "sum_cancelled": "⏹ 取消 {count}",
        # Dialogs & File pickers
        "dlg_open_folder_err_title": "無法開啟資料夾",
        "dlg_open_folder_err_body": "開啟路徑失敗：\n{error}",
        "dlg_choose_output_dir": "選擇輸出儲存資料夾",
        "dlg_pick_pdfs_title": "選擇要處理的 PDF 檔案",
        "dlg_filetype_pdf": "PDF 檔案",
        "dlg_filetype_all": "所有檔案",
        "dlg_pick_folder_title": "選擇包含 PDF 檔案的資料夾",
        "dlg_no_pdf_title": "找不到 PDF",
        "dlg_no_pdf_body": "在所選資料夾中找不到任何 .pdf 檔案：\n{folder}",
        "dlg_no_selected_title": "尚未選擇檔案",
        "dlg_no_selected_body": "請先加入並勾選至少一個 PDF 檔案。",
        "dlg_need_out_dir_title": "請選擇輸出資料夾",
        "dlg_need_out_dir_unlock": "您選擇了「指定輸出資料夾」，請先瀏覽並指定目標資料夾。",
        "dlg_need_out_dir_convert": "您選擇了「指定輸出資料夾」，請先瀏覽並指定 {format_name} 檔案的儲存位置。",
        "dlg_confirm_overwrite_title": "確認覆寫原檔案",
        "dlg_confirm_overwrite_body": "您選擇了「直接覆寫原檔」，將會直接覆蓋這 {count} 個 PDF 原檔案。\n\n確定要繼續嗎？",
        "dlg_missing_pw_title": "尚未輸入開啟密碼",
        "dlg_missing_pw_unlock": "有 {count} 個檔案需要開啟密碼，但您尚未填寫共用密碼或個別密碼。\n\n仍要繼續處理其他檔案嗎？（缺少密碼的檔案會標示為「請輸入密碼」）",
        "dlg_missing_pw_convert": "有 {count} 個加密 PDF 需要開啟密碼才能轉換為 {format_name}，但您尚未填寫密碼。\n\n仍要繼續轉換其他檔案嗎？",
        "dlg_unlock_partial_title": "批次處理完成（部分未成功）",
        "dlg_unlock_partial_body": "{summary}\n\n請檢查清單中標示為紅／橘色的項目，修正個別密碼後可再次點擊「開始批次解鎖」。",
        "dlg_unlock_done_title": "批次解鎖完成",
        "dlg_unlock_done_body": "{summary}\n\n可點擊「📂 開啟輸出位置」查看解鎖後的 PDF 檔案。",
        "dlg_convert_partial_title": "批次轉 {format_name} 完成（部分未成功）",
        "dlg_convert_partial_body": "{summary}\n\n請檢查清單中標示為紅／橘色的項目。",
        "dlg_convert_done_title": "批次轉 {format_name} 完成",
        "dlg_convert_done_body": "{summary}\n\n可點擊「📂 開啟輸出位置」查看產出的 {ext} 檔案。",
        "dlg_closing_busy_title": "正在處理中",
        "dlg_closing_busy_body": "目前仍在進行批次作業，確定要中止並關閉程式嗎？",
        # Voluntary PayPal Support Dialog
        "btn_support": "☕ 贊助支持",
        "support_title": "贊助支持開發者",
        "support_heading": "☕ 喜歡 PDF 全能工具箱嗎？",
        "support_body": "本軟件所有功能 100% 免費且本機離線運行、無廣告也不上傳檔案。\n如果它幫您省下了寶貴時間，歡迎透過 PayPal 自願請作者喝杯咖啡，支持持續維護與更新！",
        "support_amount_label": "選擇建議贊助金額（純屬自願，美元 USD）：",
        "support_amt_3": "☕ $3 喝杯咖啡",
        "support_amt_5": "🍰 $5 鼓勵開發",
        "support_amt_10": "🚀 $10 大力支持",
        "support_amt_custom": "💛 自訂金額",
        "support_url_label": "PayPal 連結：",
        "support_btn_paypal": "💙 前往 PayPal 贊助",
        "support_btn_copy": "📋 複製連結",
        "support_copied": "✅ 已複製 PayPal 贊助連結！",
        "support_btn_close": "下次再說",
        "support_footer_note": "提示：點擊「前往 PayPal 贊助」會透過您的瀏覽器開啟官方 PayPal 頁面，本程式不會接觸任何付款資訊。",
    },
    "en": {
        # Window & Header
        "app_title": "PDF Toolbox (Unlock & Convert to Word / Excel / PPT)  v{version}",
        "header_title": "🧰 PDF Toolbox",
        "pill_offline": "100% Local Offline",
        "pill_dnd": "📥 Drag & Drop",
        "header_subtitle": "Batch remove PDF passwords & restrictions, and convert PDFs to Word (.docx), Excel (.xlsx), and PowerPoint (.pptx)",
        # Theme switcher
        "theme_dark": "Dark",
        "theme_light": "Light",
        "theme_system": "System",
        # 4 Function Modes
        "mode_unlock": "🔓 Unlock PDF",
        "mode_to_word": "📝 To Word (.docx)",
        "mode_to_excel": "📊 To Excel (.xlsx)",
        "mode_to_ppt": "📽️ To PPT (.pptx)",
        # Toolbar
        "btn_add_files": "+ Add PDF Files",
        "btn_add_folder": "📁 Add Folder",
        "cb_include_subfolders": "Include Subfolders",
        "btn_rescan": "🔄 Rescan",
        "btn_clear_done": "Clear Done",
        "btn_clear_all": "Clear All",
        # Queue Table Header & Empty State
        "col_files": "PDF File Queue",
        "col_status": "Lock Status",
        "col_per_file_pw": "Per-File Password (Optional)",
        "col_actions": "Actions",
        "empty_title": "📥 Drag & Drop PDF Files or Folders Here",
        "empty_subtitle": "Drop multiple PDFs or entire folders at once, or click '+ Add PDF Files' / 'Add Folder' above to begin",
        # Row Badges
        "badge_unlocked": "🔓 Unlocked",
        "badge_owner_locked": "🛡️ Restricted Only",
        "badge_user_locked": "🔒 Password Needed",
        "badge_invalid": "⚠️ Unreadable",
        "badge_processing": "⏳ Processing...",
        "badge_success": "✅ Unlocked",
        "badge_converted": "✅ Converted",
        "badge_already_unlocked": "⏭️ Skipped",
        "badge_wrong_password": "❌ Wrong Password",
        "badge_needs_password": "🔑 Enter Password",
        "badge_error": "❌ Failed",
        "badge_cancelled": "⏹ Cancelled",
        # Row placeholders & details
        "row_pw_global": "Use shared password",
        "row_pw_optional": "No password needed",
        "row_pw_none": "Not required",
        "row_pages": "{count} pages",
        "row_processing_unlock": "Removing password and restrictions...",
        "row_processing_convert": "Converting to {format_name} ({ext})...",
        # Password Card
        "pw_card_title": "🔑 Shared Password",
        "pw_placeholder": "Enter PDF open password (or set per-file passwords above)",
        "cb_show_pw": "Show",
        "pw_hint_unlock": "Tip: Permission-restricted PDFs (🛡️ Restricted Only) unlock automatically without a password.",
        "pw_hint_word": "Tip: For encrypted PDFs, enter the password to decrypt and convert directly to Word (.docx).",
        "pw_hint_excel": "Tip: Aligns PDF text coordinates into Excel (.xlsx) columns with numeric detection; encrypted PDFs supported.",
        "pw_hint_ppt": "Tip: Converts each PDF page into a PowerPoint (.pptx) slide; encrypted PDFs supported.",
        # Unlock Settings Card
        "unlock_card_title": "💾 Unlock Output Settings",
        "cb_skip_unlocked": "Skip already unlocked",
        "rb_same_folder": "Save alongside",
        "rb_custom_folder": "Custom output folder",
        "rb_overwrite": "Overwrite original",
        "lbl_suffix": "Filename suffix:",
        "hint_suffix": "e.g. report.pdf → report_unlocked.pdf",
        "ph_custom_dir": "No output folder selected...",
        "btn_browse": "Browse...",
        "warn_overwrite": "⚠️ Warning: Original PDF files will be overwritten directly and cannot be undone!",
        # Word Settings Card
        "word_card_title": "📝 Word (.docx) Settings",
        "word_engine_auto": "Auto (Prefer MS Word Fidelity)",
        "word_engine_msword": "Microsoft Word High Fidelity",
        "word_engine_builtin": "Built-in Fast Offline Engine",
        "rb_word_same": "Save in source folder (.docx)",
        "cb_word_images": "Export embedded images",
        "cb_word_breaks": "Keep page breaks",
        "ph_word_dir": "No Word output folder selected...",
        # Excel Settings Card
        "excel_card_title": "📊 Excel (.xlsx) Settings",
        "excel_sheet_per_page": "One sheet per page",
        "excel_sheet_single": "Merge into single sheet",
        "rb_excel_same": "Save in source folder (.xlsx)",
        "cb_excel_header": "Style header row & detect numbers",
        "ph_excel_dir": "No Excel output folder selected...",
        # PPT Settings Card
        "ppt_card_title": "📽️ PowerPoint (.pptx) Settings",
        "ppt_layout_visual": "Exact Visual Layout (100% Fidelity)",
        "ppt_layout_editable": "Editable Positioned Text Boxes",
        "ppt_ratio_auto": "Match PDF Ratio",
        "ppt_ratio_16_9": "Widescreen 16:9",
        "ppt_ratio_4_3": "Standard 4:3",
        "rb_ppt_same": "Save in source folder (.pptx)",
        "ppt_hint_visual": "Pixel-exact original PDF layout preserving charts, tables, fonts, and colors.",
        "cb_ppt_images": "Position editable text boxes by PDF coordinates & export images",
        "ph_ppt_dir": "No PPT output folder selected...",
        # Footer & Primary Buttons
        "btn_open_output": "📂 Open Output",
        "btn_stop": "⏹ Stop",
        "btn_start_unlock": "🔓 Unlock Batch",
        "btn_start_word": "📝 Convert to Word",
        "btn_start_excel": "📊 Convert to Excel",
        "btn_start_ppt": "📽️ Convert to PPT",
        # Status messages
        "status_ready": "Ready: Add or drag & drop PDF files to start batch processing",
        "status_summary": "Total {total} files | Selected {selected} (🔒 {user_locked} password, 🛡️ {owner_locked} restricted, 🔓 {unlocked} open)",
        "status_already_in_list": "Selected files are already in the queue",
        "status_inspecting": "Inspecting {count} PDF file(s)...",
        "status_busy_drop": "Batch processing is running. Please wait before dropping more files.",
        "status_drop_none": "No PDF files found in dropped items ({ignored} non-PDF item(s) ignored)",
        "status_drop_added": "Added {added} PDF file(s) via drag & drop ({ignored} non-PDF item(s) ignored)",
        "status_stopping": "Stopping remaining tasks...",
        "status_starting_unlock": "Starting batch unlock 0 / {total} ...",
        "status_starting_convert": "Starting batch {format_name} conversion 0 / {total} ...",
        "status_progress": "Processing {index} / {total}: {filename} ({message})",
        # Localized outcome messages for rows & summary
        "msg_unlock_success": "Unlocked ({pages} pages)",
        "msg_unlock_already": "Already unlocked (skipped)",
        "msg_unlock_wrong_pw": "Incorrect password",
        "msg_unlock_needs_pw": "Open password required",
        "msg_unlock_cancelled": "Cancelled by user",
        "msg_convert_word_msword": "Converted (MS Word engine, {pages} pages)",
        "msg_convert_word_builtin": "Converted (Offline engine, {pages} pages)",
        "msg_convert_excel": "Converted ({pages} pages)",
        "msg_convert_ppt_visual": "Converted (Exact layout, {pages} slides)",
        "msg_convert_ppt_editable": "Converted (Editable layout, {pages} slides)",
        "msg_convert_wrong_pw": "Incorrect password",
        "msg_convert_needs_pw": "Password required to convert",
        "msg_convert_cancelled": "Cancelled by user",
        # Summary parts
        "sum_unlock_prefix": "Batch unlock finished: ",
        "sum_convert_prefix": "Batch {format_name} conversion finished: ",
        "sum_ok_unlock": "✅ Succeeded {count}",
        "sum_ok_convert": "✅ Converted {count} {format_name} file(s)",
        "sum_skipped": "⏭️ Skipped {count}",
        "sum_pw_issue": "🔑 Password issues {count}",
        "sum_failed": "❌ Failed {count}",
        "sum_cancelled": "⏹ Cancelled {count}",
        # Dialogs & File pickers
        "dlg_open_folder_err_title": "Cannot Open Folder",
        "dlg_open_folder_err_body": "Failed to open path:\n{error}",
        "dlg_choose_output_dir": "Select Output Folder",
        "dlg_pick_pdfs_title": "Select PDF Files",
        "dlg_filetype_pdf": "PDF Files",
        "dlg_filetype_all": "All Files",
        "dlg_pick_folder_title": "Select Folder Containing PDF Files",
        "dlg_no_pdf_title": "No PDF Found",
        "dlg_no_pdf_body": "No .pdf files were found in the selected folder:\n{folder}",
        "dlg_no_selected_title": "No Files Selected",
        "dlg_no_selected_body": "Please add and check at least one PDF file first.",
        "dlg_need_out_dir_title": "Select Output Folder",
        "dlg_need_out_dir_unlock": "You chose 'Custom output folder'. Please browse and select a destination folder.",
        "dlg_need_out_dir_convert": "You chose 'Custom output folder'. Please browse and select a destination folder for {format_name} files.",
        "dlg_confirm_overwrite_title": "Confirm Overwrite",
        "dlg_confirm_overwrite_body": "You selected 'Overwrite original'. This will replace {count} original PDF file(s).\n\nAre you sure you want to continue?",
        "dlg_missing_pw_title": "Missing Open Password",
        "dlg_missing_pw_unlock": "{count} file(s) require an open password, but no shared or per-file password was entered.\n\nContinue processing the remaining files anyway?",
        "dlg_missing_pw_convert": "{count} encrypted PDF(s) require an open password to convert to {format_name}.\n\nContinue converting the remaining files anyway?",
        "dlg_unlock_partial_title": "Batch Completed (With Issues)",
        "dlg_unlock_partial_body": "{summary}\n\nPlease review the highlighted items, fix passwords if needed, and run again.",
        "dlg_unlock_done_title": "Batch Unlock Completed",
        "dlg_unlock_done_body": "{summary}\n\nClick 'Open Output' to view your unlocked PDF files.",
        "dlg_convert_partial_title": "{format_name} Conversion Completed (With Issues)",
        "dlg_convert_partial_body": "{summary}\n\nPlease review the highlighted items in the list.",
        "dlg_convert_done_title": "{format_name} Conversion Completed",
        "dlg_convert_done_body": "{summary}\n\nClick 'Open Output' to view the generated {ext} files.",
        "dlg_closing_busy_title": "Operation In Progress",
        "dlg_closing_busy_body": "Batch processing is still running. Abort and close the application?",
        # Voluntary PayPal Support Dialog
        "btn_support": "☕ Support",
        "support_title": "Support the Developer",
        "support_heading": "☕ Enjoying PDF Toolbox?",
        "support_body": "All features are 100% free, local offline, and ad-free.\nIf this tool saves you time, consider making a voluntary donation via PayPal to support ongoing updates!",
        "support_amount_label": "Choose an optional suggested amount (USD):",
        "support_amt_3": "☕ $3 Coffee",
        "support_amt_5": "🍰 $5 Supporter",
        "support_amt_10": "🚀 $10 Super Fan",
        "support_amt_custom": "💛 Custom Amount",
        "support_url_label": "PayPal Link:",
        "support_btn_paypal": "💙 Donate with PayPal",
        "support_btn_copy": "📋 Copy Link",
        "support_copied": "✅ PayPal link copied to clipboard!",
        "support_btn_close": "Maybe Later",
        "support_footer_note": "Note: Clicking 'Donate with PayPal' opens the official PayPal page in your browser. This app never handles payment details.",
    },
    "zh_CN": {
        # Window & Header
        "app_title": "PDF 全能工具箱（解锁 ＆ 转 Word／Excel／PPT）  v{version}",
        "header_title": "🧰 PDF 全能工具箱",
        "pill_offline": "100% 本地离线处理",
        "pill_dnd": "📥 支持鼠标拖放",
        "header_subtitle": "批量移除 PDF 密码与权限锁定，并支持批量转换为 Word (.docx)、Excel (.xlsx) 与 PowerPoint (.pptx)",
        # Theme switcher
        "theme_dark": "深色",
        "theme_light": "浅色",
        "theme_system": "系统",
        # 4 Function Modes
        "mode_unlock": "🔓 移除密码",
        "mode_to_word": "📝 转 Word (.docx)",
        "mode_to_excel": "📊 转 Excel (.xlsx)",
        "mode_to_ppt": "📽️ 转 PPT (.pptx)",
        # Toolbar
        "btn_add_files": "＋ 添加 PDF 文件",
        "btn_add_folder": "📁 添加文件夹",
        "cb_include_subfolders": "包含子文件夹",
        "btn_rescan": "🔄 重新检查",
        "btn_clear_done": "清除已完成",
        "btn_clear_all": "清空列表",
        # Queue Table Header & Empty State
        "col_files": "PDF 文件列表",
        "col_status": "锁定状态",
        "col_per_file_pw": "单独密码（选填）",
        "col_actions": "操作",
        "empty_title": "📥 直接将 PDF 文件或文件夹拖放到这里",
        "empty_subtitle": "支持一次拖入多个 PDF 或整个文件夹，或点击上方「＋ 添加 PDF 文件」／「📁 添加文件夹」开始批量处理",
        # Row Badges
        "badge_unlocked": "🔓 无密码",
        "badge_owner_locked": "🛡️ 仅权限锁定",
        "badge_user_locked": "🔒 需打开密码",
        "badge_invalid": "⚠️ 无法读取",
        "badge_processing": "⏳ 处理中...",
        "badge_success": "✅ 解锁成功",
        "badge_converted": "✅ 转换成功",
        "badge_already_unlocked": "⏭️ 已跳过",
        "badge_wrong_password": "❌ 密码错误",
        "badge_needs_password": "🔑 请输入密码",
        "badge_error": "❌ 处理失败",
        "badge_cancelled": "⏹ 已取消",
        # Row placeholders & details
        "row_pw_global": "使用通用密码",
        "row_pw_optional": "免填密码（可选）",
        "row_pw_none": "无需密码",
        "row_pages": "{count} 页",
        "row_processing_unlock": "正在移除密码与加密限制...",
        "row_processing_convert": "正在转换为 {format_name} ({ext})...",
        # Password Card
        "pw_card_title": "🔑 通用密码设置",
        "pw_placeholder": "输入 PDF 打开密码（若各文件密码不同可在上方单独填写）",
        "cb_show_pw": "显示密码",
        "pw_hint_unlock": "提示：仅限制打印／复制（🛡️ 仅权限锁定）的文件无需密码即可直接移除限制。",
        "pw_hint_word": "提示：若 PDF 设有密码，填入后将自动解密并转为 Word (.docx)；无密码文件留空即可。",
        "pw_hint_excel": "提示：会自动按 PDF 文字坐标对齐列并识别数字转为 Excel (.xlsx)；加密文件填入密码即可直转。",
        "pw_hint_ppt": "提示：每页 PDF 自动转为 PowerPoint (.pptx) 幻灯片；加密文件填入密码即可直转。",
        # Unlock Settings Card
        "unlock_card_title": "💾 解锁输出设置",
        "cb_skip_unlocked": "跳过未加密文件",
        "rb_same_folder": "原文件夹另存",
        "rb_custom_folder": "指定输出文件夹",
        "rb_overwrite": "直接覆盖原文件",
        "lbl_suffix": "文件名后缀：",
        "hint_suffix": "例：合同.pdf → 合同_unlocked.pdf",
        "ph_custom_dir": "尚未选择输出文件夹...",
        "btn_browse": "浏览...",
        "warn_overwrite": "⚠️ 注意：解锁成功后将直接替换原始 PDF 文件，无法恢复！",
        # Word Settings Card
        "word_card_title": "📝 Word (.docx) 转换设置",
        "word_engine_auto": "自动（优先 Word 高保真）",
        "word_engine_msword": "Microsoft Word 高保真排版",
        "word_engine_builtin": "内置极速离线引擎（免开 Word）",
        "rb_word_same": "原文件夹输出 (.docx)",
        "cb_word_images": "导出嵌入图片",
        "cb_word_breaks": "保留原始分页",
        "ph_word_dir": "尚未选择 Word 输出文件夹...",
        # Excel Settings Card
        "excel_card_title": "📊 Excel (.xlsx) 转换设置",
        "excel_sheet_per_page": "每页一个工作表",
        "excel_sheet_single": "合并至单个工作表",
        "rb_excel_same": "原文件夹输出 (.xlsx)",
        "cb_excel_header": "自动应用标题行样式与数值格式识别",
        "ph_excel_dir": "尚未选择 Excel 输出文件夹...",
        # PPT Settings Card
        "ppt_card_title": "📽️ PowerPoint (.pptx) 转换设置",
        "ppt_layout_visual": "高保真原排版（100% 还原）",
        "ppt_layout_editable": "坐标还原可编辑版面",
        "ppt_ratio_auto": "按原 PDF 比例",
        "ppt_ratio_16_9": "宽屏 16:9",
        "ppt_ratio_4_3": "标准 4:3",
        "rb_ppt_same": "原文件夹输出 (.pptx)",
        "ppt_hint_visual": "100% 像素级还原原始 PDF 版面、图表、表格、字体与配色。",
        "cb_ppt_images": "按原始坐标创建可编辑文本框，并导出嵌入图片",
        "ph_ppt_dir": "尚未选择 PPT 输出文件夹...",
        # Footer & Primary Buttons
        "btn_open_output": "📂 打开输出位置",
        "btn_stop": "⏹ 停止处理",
        "btn_start_unlock": "🔓 开始批量解锁",
        "btn_start_word": "📝 开始批量转 Word",
        "btn_start_excel": "📊 开始批量转 Excel",
        "btn_start_ppt": "📽️ 开始批量转 PPT",
        # Status messages
        "status_ready": "准备就绪：请添加或拖放 PDF 文件以开始批量处理",
        "status_summary": "列表共 {total} 个文件｜已勾选 {selected} 个（🔒 {user_locked} 个需密码、🛡️ {owner_locked} 个权限锁定、🔓 {unlocked} 个无密码）",
        "status_already_in_list": "所选文件均已在列表中",
        "status_inspecting": "正在检查 {count} 个 PDF 文件...",
        "status_busy_drop": "当前正在批量处理中，请待完成后再拖放文件",
        "status_drop_none": "拖放的项目中找不到 PDF 文件（已跳过 {ignored} 个非 PDF 项目）",
        "status_drop_added": "已通过拖放添加 {added} 个 PDF 文件（已跳过 {ignored} 个非 PDF 项目）",
        "status_stopping": "正在停止剩余任务...",
        "status_starting_unlock": "开始批量解锁 0 / {total} ...",
        "status_starting_convert": "开始批量转 {format_name} 0 / {total} ...",
        "status_progress": "正在处理 {index} / {total}：{filename}（{message}）",
        # Localized outcome messages for rows & summary
        "msg_unlock_success": "解锁成功（共 {pages} 页）",
        "msg_unlock_already": "此文件原本就没有密码（已跳过）",
        "msg_unlock_wrong_pw": "密码错误，无法解密",
        "msg_unlock_needs_pw": "此文件需要打开密码",
        "msg_unlock_cancelled": "用户已取消",
        "msg_convert_word_msword": "转换成功（Word 高保真引擎，共 {pages} 页）",
        "msg_convert_word_builtin": "转换成功（内置离线引擎，共 {pages} 页）",
        "msg_convert_excel": "转换成功（共 {pages} 页）",
        "msg_convert_ppt_visual": "转换成功（高保真原排版，共 {pages} 页幻灯片）",
        "msg_convert_ppt_editable": "转换成功（坐标还原可编辑，共 {pages} 页幻灯片）",
        "msg_convert_wrong_pw": "密码错误，无法解密转换",
        "msg_convert_needs_pw": "此 PDF 需要打开密码才能转换",
        "msg_convert_cancelled": "用户已取消",
        # Summary parts
        "sum_unlock_prefix": "批量解锁完成：",
        "sum_convert_prefix": "批量转 {format_name} 完成：",
        "sum_ok_unlock": "✅ 成功 {count}",
        "sum_ok_convert": "✅ 成功转换 {count} 个 {format_name} 文件",
        "sum_skipped": "⏭️ 跳过 {count}",
        "sum_pw_issue": "🔑 密码问题 {count}",
        "sum_failed": "❌ 失败 {count}",
        "sum_cancelled": "⏹ 取消 {count}",
        # Dialogs & File pickers
        "dlg_open_folder_err_title": "无法打开文件夹",
        "dlg_open_folder_err_body": "打开路径失败：\n{error}",
        "dlg_choose_output_dir": "选择输出保存文件夹",
        "dlg_pick_pdfs_title": "选择要处理的 PDF 文件",
        "dlg_filetype_pdf": "PDF 文件",
        "dlg_filetype_all": "所有文件",
        "dlg_pick_folder_title": "选择包含 PDF 文件的文件夹",
        "dlg_no_pdf_title": "找不到 PDF",
        "dlg_no_pdf_body": "在所选文件夹中找不到任何 .pdf 文件：\n{folder}",
        "dlg_no_selected_title": "尚未选择文件",
        "dlg_no_selected_body": "请先添加并勾选至少一个 PDF 文件。",
        "dlg_need_out_dir_title": "请选择输出文件夹",
        "dlg_need_out_dir_unlock": "您选择了「指定输出文件夹」，请先浏览并指定目标文件夹。",
        "dlg_need_out_dir_convert": "您选择了「指定输出文件夹」，请先浏览并指定 {format_name} 文件的保存位置。",
        "dlg_confirm_overwrite_title": "确认覆盖原文件",
        "dlg_confirm_overwrite_body": "您选择了「直接覆盖原文件」，将会直接替换这 {count} 个 PDF 原文件。\n\n确定要继续吗？",
        "dlg_missing_pw_title": "尚未输入打开密码",
        "dlg_missing_pw_unlock": "有 {count} 个文件需要打开密码，但您尚未填写通用密码或单独密码。\n\n仍要继续处理其他文件吗？（缺少密码的文件会标记为「请输入密码」）",
        "dlg_missing_pw_convert": "有 {count} 个加密 PDF 需要打开密码才能转换为 {format_name}，但您尚未填写密码。\n\n仍要继续转换其他文件吗？",
        "dlg_unlock_partial_title": "批量处理完成（部分未成功）",
        "dlg_unlock_partial_body": "{summary}\n\n请检查列表中标记为红／橙色的项目，修正密码后可再次点击「开始批量解锁」。",
        "dlg_unlock_done_title": "批量解锁完成",
        "dlg_unlock_done_body": "{summary}\n\n可点击「📂 打开输出位置」查看解锁后的 PDF 文件。",
        "dlg_convert_partial_title": "批量转 {format_name} 完成（部分未成功）",
        "dlg_convert_partial_body": "{summary}\n\n请检查列表中标记为红／橙色的项目。",
        "dlg_convert_done_title": "批量转 {format_name} 完成",
        "dlg_convert_done_body": "{summary}\n\n可点击「📂 打开输出位置」查看生成的 {ext} 文件。",
        "dlg_closing_busy_title": "正在处理中",
        "dlg_closing_busy_body": "当前仍在进行批量处理，确定要中止并关闭程序吗？",
        # Voluntary PayPal Support Dialog
        "btn_support": "☕ 捐赠支持",
        "support_title": "捐赠支持开发者",
        "support_heading": "☕ 喜欢 PDF 全能工具箱吗？",
        "support_body": "本软件所有功能 100% 免费且本地离线运行、无广告也不上传文件。\n如果它为您节省了宝贵时间，欢迎通过 PayPal 自愿请作者喝杯咖啡，支持持续维护与更新！",
        "support_amount_label": "选择建议捐赠金额（纯属自愿，美元 USD）：",
        "support_amt_3": "☕ $3 喝杯咖啡",
        "support_amt_5": "🍰 $5 鼓励开发",
        "support_amt_10": "🚀 $10 大力支持",
        "support_amt_custom": "💛 自定义金额",
        "support_url_label": "PayPal 链接：",
        "support_btn_paypal": "💙 前往 PayPal 捐赠",
        "support_btn_copy": "📋 复制链接",
        "support_copied": "✅ 已复制 PayPal 捐赠链接！",
        "support_btn_close": "下次再说",
        "support_footer_note": "提示：点击「前往 PayPal 捐赠」会通过您的浏览器打开官方 PayPal 页面，本程序不会接触任何付款信息。",
    },
    "ja": {
        # Window & Header
        "app_title": "PDF ツールボックス（パスワード解除 ＆ Word／Excel／PPT 変換）  v{version}",
        "header_title": "🧰 PDF ツールボックス",
        "pill_offline": "100% ローカル処理",
        "pill_dnd": "📥 ドラッグ＆ドロップ対応",
        "header_subtitle": "PDF のパスワード・制限を一括解除し、Word (.docx)／Excel (.xlsx)／PowerPoint (.pptx) へ一括変換",
        # Theme switcher
        "theme_dark": "ダーク",
        "theme_light": "ライト",
        "theme_system": "システム",
        # 4 Function Modes
        "mode_unlock": "🔓 パスワード解除",
        "mode_to_word": "📝 Word 変換 (.docx)",
        "mode_to_excel": "📊 Excel 変換 (.xlsx)",
        "mode_to_ppt": "📽️ PPT 変換 (.pptx)",
        # Toolbar
        "btn_add_files": "＋ PDF を追加",
        "btn_add_folder": "📁 フォルダを追加",
        "cb_include_subfolders": "サブフォルダを含む",
        "btn_rescan": "🔄 再スキャン",
        "btn_clear_done": "完了を削除",
        "btn_clear_all": "すべてクリア",
        # Queue Table Header & Empty State
        "col_files": "PDF ファイル一覧",
        "col_status": "保護状態",
        "col_per_file_pw": "個別パスワード（任意）",
        "col_actions": "操作",
        "empty_title": "📥 PDF ファイルまたはフォルダをここにドラッグ＆ドロップ",
        "empty_subtitle": "複数の PDF やフォルダをまとめてドロップするか、上の「＋ PDF を追加」／「📁 フォルダを追加」から選択してください",
        # Row Badges
        "badge_unlocked": "🔓 保護なし",
        "badge_owner_locked": "🛡️ 権限制限のみ",
        "badge_user_locked": "🔒 パスワード必要",
        "badge_invalid": "⚠️ 読込不可",
        "badge_processing": "⏳ 処理中...",
        "badge_success": "✅ 解除完了",
        "badge_converted": "✅ 変換完了",
        "badge_already_unlocked": "⏭️ スキップ",
        "badge_wrong_password": "❌ パスワード誤り",
        "badge_needs_password": "🔑 パスワード入力",
        "badge_error": "❌ エラー",
        "badge_cancelled": "⏹ キャンセル",
        # Row placeholders & details
        "row_pw_global": "共通パスワードを使用",
        "row_pw_optional": "パスワード不要（任意）",
        "row_pw_none": "不要",
        "row_pages": "{count} ページ",
        "row_processing_unlock": "パスワードと制限を解除しています...",
        "row_processing_convert": "{format_name} ({ext}) へ変換しています...",
        # Password Card
        "pw_card_title": "🔑 共通パスワード設定",
        "pw_placeholder": "PDF の閲覧パスワードを入力（個別の場合は上の一覧で指定）",
        "cb_show_pw": "表示",
        "pw_hint_unlock": "ヒント：印刷・コピー制限のみ（🛡️ 権限制限のみ）の PDF はパスワードなしで解除できます。",
        "pw_hint_word": "ヒント：暗号化 PDF の場合はパスワードを入力すると自動で復号して Word (.docx) に変換します。",
        "pw_hint_excel": "ヒント：PDF の文字座標から列を自動整列し数値も認識して Excel (.xlsx) に変換します。",
        "pw_hint_ppt": "ヒント：PDF の各ページを PowerPoint (.pptx) スライドに変換します（暗号化 PDF 対応）。",
        # Unlock Settings Card
        "unlock_card_title": "💾 解除ファイルの出力設定",
        "cb_skip_unlocked": "暗号化なしをスキップ",
        "rb_same_folder": "同じフォルダに保存",
        "rb_custom_folder": "出力フォルダを指定",
        "rb_overwrite": "元ファイルを上書き",
        "lbl_suffix": "ファイル名接尾辞：",
        "hint_suffix": "例：資料.pdf → 資料_unlocked.pdf",
        "ph_custom_dir": "出力フォルダが未選択です...",
        "btn_browse": "参照...",
        "warn_overwrite": "⚠️ 注意：解除後に元の PDF ファイルを直接上書きします（元に戻せません）。",
        # Word Settings Card
        "word_card_title": "📝 Word (.docx) 変換設定",
        "word_engine_auto": "自動（MS Word 高精度優先）",
        "word_engine_msword": "Microsoft Word 高精度レイアウト",
        "word_engine_builtin": "内蔵オフライン高速エンジン",
        "rb_word_same": "元フォルダに出力 (.docx)",
        "cb_word_images": "埋め込み画像を書き出す",
        "cb_word_breaks": "改ページを保持する",
        "ph_word_dir": "Word の出力フォルダが未選択です...",
        # Excel Settings Card
        "excel_card_title": "📊 Excel (.xlsx) 変換設定",
        "excel_sheet_per_page": "ページごとにシート分割",
        "excel_sheet_single": "1 つのシートに結合",
        "rb_excel_same": "元フォルダに出力 (.xlsx)",
        "cb_excel_header": "見出し行スタイルと数値自動認識を適用",
        "ph_excel_dir": "Excel の出力フォルダが未選択です...",
        # PPT Settings Card
        "ppt_card_title": "📽️ PowerPoint (.pptx) 変換設定",
        "ppt_layout_visual": "高精度レイアウト再現（100%）",
        "ppt_layout_editable": "座標ベース編集可能レイアウト",
        "ppt_ratio_auto": "元 PDF 比率に合わせる",
        "ppt_ratio_16_9": "ワイド 16:9",
        "ppt_ratio_4_3": "標準 4:3",
        "rb_ppt_same": "元フォルダに出力 (.pptx)",
        "ppt_hint_visual": "元の PDF の図表・表・フォント・配色をピクセル単位で忠実に再現します。",
        "cb_ppt_images": "元の座標に合わせて編集可能なテキストボックスと画像を配置",
        "ph_ppt_dir": "PPT の出力フォルダが未選択です...",
        # Footer & Primary Buttons
        "btn_open_output": "📂 出力先を開く",
        "btn_stop": "⏹ 停止",
        "btn_start_unlock": "🔓 一括解除を開始",
        "btn_start_word": "📝 Word へ一括変換",
        "btn_start_excel": "📊 Excel へ一括変換",
        "btn_start_ppt": "📽️ PPT へ一括変換",
        # Status messages
        "status_ready": "準備完了：PDF ファイルを追加またはドラッグ＆ドロップしてください",
        "status_summary": "合計 {total} 件｜選択中 {selected} 件（🔒 パスワード {user_locked}、🛡️ 権限制限 {owner_locked}、🔓 保護なし {unlocked}）",
        "status_already_in_list": "選択されたファイルはすでに一覧にあります",
        "status_inspecting": "{count} 件の PDF を確認しています...",
        "status_busy_drop": "現在一括処理を実行中です。完了後にドロップしてください",
        "status_drop_none": "ドロップされた項目に PDF が見つかりません（非 PDF {ignored} 件を除外）",
        "status_drop_added": "ドロップにより {added} 件の PDF を追加しました（非 PDF {ignored} 件を除外）",
        "status_stopping": "残りの処理を停止しています...",
        "status_starting_unlock": "一括解除を開始 0 / {total} ...",
        "status_starting_convert": "{format_name} 一括変換を開始 0 / {total} ...",
        "status_progress": "処理中 {index} / {total}：{filename}（{message}）",
        # Localized outcome messages for rows & summary
        "msg_unlock_success": "解除成功（全 {pages} ページ）",
        "msg_unlock_already": "元々パスワード保護なし（スキップ）",
        "msg_unlock_wrong_pw": "パスワードが正しくありません",
        "msg_unlock_needs_pw": "閲覧パスワードが必要です",
        "msg_unlock_cancelled": "ユーザーによりキャンセル",
        "msg_convert_word_msword": "変換成功（MS Word エンジン・全 {pages} ページ）",
        "msg_convert_word_builtin": "変換成功（内蔵オフライン・全 {pages} ページ）",
        "msg_convert_excel": "変換成功（全 {pages} ページ）",
        "msg_convert_ppt_visual": "変換成功（高精度レイアウト・全 {pages} スライド）",
        "msg_convert_ppt_editable": "変換成功（編集可能レイアウト・全 {pages} スライド）",
        "msg_convert_wrong_pw": "パスワードが正しくありません",
        "msg_convert_needs_pw": "変換には閲覧パスワードが必要です",
        "msg_convert_cancelled": "ユーザーによりキャンセル",
        # Summary parts
        "sum_unlock_prefix": "一括解除が完了しました：",
        "sum_convert_prefix": "{format_name} 一括変換が完了しました：",
        "sum_ok_unlock": "✅ 成功 {count}",
        "sum_ok_convert": "✅ {format_name} 変換成功 {count} 件",
        "sum_skipped": "⏭️ スキップ {count}",
        "sum_pw_issue": "🔑 パスワード要確認 {count}",
        "sum_failed": "❌ 失敗 {count}",
        "sum_cancelled": "⏹ キャンセル {count}",
        # Dialogs & File pickers
        "dlg_open_folder_err_title": "フォルダを開けません",
        "dlg_open_folder_err_body": "パスを開けませんでした：\n{error}",
        "dlg_choose_output_dir": "出力先フォルダを選択",
        "dlg_pick_pdfs_title": "処理する PDF ファイルを選択",
        "dlg_filetype_pdf": "PDF ファイル",
        "dlg_filetype_all": "すべてのファイル",
        "dlg_pick_folder_title": "PDF が含まれるフォルダを選択",
        "dlg_no_pdf_title": "PDF が見つかりません",
        "dlg_no_pdf_body": "選択したフォルダに .pdf ファイルがありません：\n{folder}",
        "dlg_no_selected_title": "ファイル未選択",
        "dlg_no_selected_body": "先に 1 つ以上の PDF ファイルを追加・選択してください。",
        "dlg_need_out_dir_title": "出力フォルダを選択してください",
        "dlg_need_out_dir_unlock": "「出力フォルダを指定」が選択されています。保存先フォルダを指定してください。",
        "dlg_need_out_dir_convert": "「出力フォルダを指定」が選択されています。{format_name} ファイルの保存先を指定してください。",
        "dlg_confirm_overwrite_title": "上書きの確認",
        "dlg_confirm_overwrite_body": "「元ファイルを上書き」が選択されています。{count} 件の元 PDF ファイルを上書きします。\n\n続行してもよろしいですか？",
        "dlg_missing_pw_title": "パスワード未入力",
        "dlg_missing_pw_unlock": "{count} 件のファイルには閲覧パスワードが必要ですが未入力です。\n\n他のファイルの処理を続行しますか？",
        "dlg_missing_pw_convert": "{count} 件の暗号化 PDF を {format_name} に変換するにはパスワードが必要です。\n\n他のファイルの変換を続行しますか？",
        "dlg_unlock_partial_title": "一括処理完了（一部未完了）",
        "dlg_unlock_partial_body": "{summary}\n\n赤／オレンジ表示の項目を確認し、パスワードを修正して再実行してください。",
        "dlg_unlock_done_title": "一括解除完了",
        "dlg_unlock_done_body": "{summary}\n\n「📂 出力先を開く」から解除後の PDF を確認できます。",
        "dlg_convert_partial_title": "{format_name} 変換完了（一部未完了）",
        "dlg_convert_partial_body": "{summary}\n\n赤／オレンジ表示の項目をご確認ください。",
        "dlg_convert_done_title": "{format_name} 変換完了",
        "dlg_convert_done_body": "{summary}\n\n「📂 出力先を開く」から作成された {ext} ファイルを確認できます。",
        "dlg_closing_busy_title": "処理実行中",
        "dlg_closing_busy_body": "現在一括処理を実行中です。中止してアプリを閉じますか？",
        # Voluntary PayPal Support Dialog
        "btn_support": "☕ 応援する",
        "support_title": "開発者を応援する",
        "support_heading": "☕ PDF ツールボックスはお役に立ちましたか？",
        "support_body": "すべての機能は 100% 無料・完全ローカル処理・広告なしでご利用いただけます。\n作業時間の短縮に役立ちましたら、PayPal からの任意のご支援で今後の開発を応援していただけると嬉しいです！",
        "support_amount_label": "ご希望の応援金額を選択（任意・USD）：",
        "support_amt_3": "☕ $3 コーヒー1杯",
        "support_amt_5": "🍰 $5 開発を応援",
        "support_amt_10": "🚀 $10 たっぷり応援",
        "support_amt_custom": "💛 金額を自由入力",
        "support_url_label": "PayPal リンク：",
        "support_btn_paypal": "💙 PayPal で支援する",
        "support_btn_copy": "📋 リンクをコピー",
        "support_copied": "✅ PayPal リンクをコピーしました！",
        "support_btn_close": "また今度",
        "support_footer_note": "注：「PayPal で支援する」をクリックするとブラウザで公式 PayPal ページが開きます。本アプリは決済情報を一切扱いません。",
    },
}


def _default_config_path() -> Path:
    return Path.home() / ".pdf_toolbox_config.json"


def detect_system_language() -> str:
    """Detect preferred language from OS locale (zh_TW, zh_CN, ja, en)."""
    try:
        lang = (locale.getlocale()[0] or "").lower().replace("-", "_")
    except Exception:  # noqa: BLE001
        lang = ""
    if lang.startswith("zh_cn") or lang.startswith("zh_sg") or "hans" in lang or "chinese (simplified)" in lang:
        return "zh_CN"
    if lang.startswith("zh") or "chinese" in lang:
        return "zh_TW"
    if lang.startswith("ja") or "japanese" in lang:
        return "ja"
    if lang.startswith("en") or "english" in lang:
        return "en"
    return DEFAULT_LANGUAGE


def load_saved_language(config_path: Path | None = None) -> str:
    """Load persisted UI language preference, or fall back to system/default language."""
    cfg = config_path or _default_config_path()
    try:
        if cfg.exists():
            data = json.loads(cfg.read_text(encoding="utf-8"))
            lang = data.get("language")
            if isinstance(lang, str) and lang in SUPPORTED_LANGUAGES:
                return lang
    except Exception:  # noqa: BLE001
        pass
    return detect_system_language()


def save_language_preference(language: str, config_path: Path | None = None) -> None:
    """Persist user's chosen language preference cleanly."""
    if language not in SUPPORTED_LANGUAGES:
        return
    cfg = config_path or _default_config_path()
    try:
        existing: dict[str, Any] = {}
        if cfg.exists():
            try:
                parsed = json.loads(cfg.read_text(encoding="utf-8"))
                if isinstance(parsed, dict):
                    existing = parsed
            except Exception:  # noqa: BLE001
                existing = {}
        existing["language"] = language
        cfg.write_text(json.dumps(existing, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass


class Translator:
    """Lightweight translator bound to a selected language code."""

    def __init__(self, language: str | None = None) -> None:
        self._language = language if language in SUPPORTED_LANGUAGES else load_saved_language()

    @property
    def language(self) -> str:
        return self._language

    @property
    def language_label(self) -> str:
        return SUPPORTED_LANGUAGES[self._language]

    def set_language(self, language: str, persist: bool = True) -> bool:
        """Switch language by code ('zh_TW', 'en') or display label ('繁體中文', 'English')."""
        resolved = language
        if resolved not in SUPPORTED_LANGUAGES:
            for code, label in SUPPORTED_LANGUAGES.items():
                if label == language:
                    resolved = code
                    break
        if resolved not in SUPPORTED_LANGUAGES:
            return False
        self._language = resolved
        if persist:
            save_language_preference(resolved)
        return True

    def tr(self, key: str, **kwargs: Any) -> str:
        """Translate a message key with optional format placeholders."""
        catalog = TRANSLATIONS.get(self._language, TRANSLATIONS[DEFAULT_LANGUAGE])
        template = catalog.get(key)
        if template is None:
            template = TRANSLATIONS["en"].get(key) or TRANSLATIONS[DEFAULT_LANGUAGE].get(key) or key
        if kwargs:
            try:
                return template.format(**kwargs)
            except Exception:  # noqa: BLE001
                return template
        return template
