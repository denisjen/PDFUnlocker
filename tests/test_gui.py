"""End-to-end GUI test covering 4-mode switching, live i18n switching, and Win32 drag & drop."""

from __future__ import annotations

import ctypes
import struct
import threading
import time
from ctypes import wintypes
from pathlib import Path

from pypdf import PdfWriter

from pdf_unlocker.gui import (
    MODE_TO_EXCEL,
    MODE_TO_PPT,
    MODE_TO_WORD,
    MODE_UNLOCK,
    PdfUnlockerApp,
)
from pdf_unlocker.win_dnd import WM_DROPFILES


def test_gui_all_four_modes_live_i18n_and_drag_drop(tmp_path: Path) -> None:
    sample = tmp_path / "中文拖放測試.pdf"
    writer = PdfWriter()
    writer.add_blank_page(width=595, height=842)
    writer.encrypt("pass", algorithm="AES-256")
    with sample.open("wb") as f:
        writer.write(f)

    ignored = tmp_path / "readme.txt"
    ignored.write_text("hi", encoding="utf-8")

    # Real Win32 DROPFILES HDROP payload containing one PDF + one non-PDF
    path_bytes = (f"{sample}\x00{ignored}\x00\x00").encode("utf-16-le")
    payload = struct.pack("<IiiII", 20, 10, 10, 0, 1) + path_bytes

    k32 = ctypes.windll.kernel32
    k32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    k32.GlobalAlloc.restype = ctypes.c_void_p
    k32.GlobalLock.argtypes = [ctypes.c_void_p]
    k32.GlobalLock.restype = ctypes.c_void_p
    k32.GlobalUnlock.argtypes = [ctypes.c_void_p]

    hdrop = k32.GlobalAlloc(0x0042, len(payload))
    ptr = k32.GlobalLock(hdrop)
    ctypes.memmove(ptr, payload, len(payload))
    k32.GlobalUnlock(hdrop)

    app = PdfUnlockerApp(language="zh_TW")
    observed_names: list[str] = []
    mode_checks_zh: list[str] = []
    mode_checks_en: list[str] = []
    lang_checks: dict[str, str] = {}
    drop_posted = threading.Event()

    def poster() -> None:
        deadline = time.monotonic() + 3.0
        while time.monotonic() < deadline:
            if app._drop_target is not None and app._drop_target.is_installed:
                break
            time.sleep(0.05)
        assert app._drop_target is not None and app._drop_target.is_installed
        hwnd = app._drop_target._hwnd
        u32 = ctypes.windll.user32
        u32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, ctypes.c_size_t, ctypes.c_ssize_t]
        u32.PostMessageW.restype = wintypes.BOOL
        u32.PostMessageW(hwnd, WM_DROPFILES, hdrop, 0)
        drop_posted.set()

    deadline_main = time.monotonic() + 4.0

    def check_done() -> None:
        if (drop_posted.is_set() and app.rows) or time.monotonic() >= deadline_main:
            observed_names.extend(r.source_path.name for r in app.rows)

            # Verify Open Output button enables as soon as files are queued
            lang_checks["open_btn_state"] = str(app.open_output_btn.cget("state"))
            lang_checks["open_target"] = str(app._resolve_open_output_target())

            # Verify 4 modes in Traditional Chinese
            for mode in (MODE_TO_WORD, MODE_TO_EXCEL, MODE_TO_PPT, MODE_UNLOCK):
                app.select_mode(mode)
                mode_checks_zh.append(app.start_btn.cget("text"))
            lang_checks["zh_badge"] = app.rows[0].badge_label.cget("text")
            lang_checks["zh_title"] = app.title()

            # Switch live to Simplified Chinese
            app.set_language("zh_CN", persist=False)
            lang_checks["zh_cn_badge"] = app.rows[0].badge_label.cget("text")
            lang_checks["zh_cn_btn"] = app.add_files_btn.cget("text")

            # Switch live to Japanese
            app.set_language("ja", persist=False)
            lang_checks["ja_title"] = app.title()
            lang_checks["ja_badge"] = app.rows[0].badge_label.cget("text")

            # Switch live to English and verify all elements + row badge update
            app.set_language("en", persist=False)
            lang_checks["en_badge"] = app.rows[0].badge_label.cget("text")
            lang_checks["en_title"] = app.title()
            for mode in (MODE_TO_WORD, MODE_TO_EXCEL, MODE_TO_PPT, MODE_UNLOCK):
                app.select_mode(mode)
                mode_checks_en.append(app.start_btn.cget("text"))

            # Switch live back to Traditional Chinese
            app.set_language("zh_TW", persist=False)
            lang_checks["back_zh_title"] = app.title()

            # Open SupportDialog, switch preset amounts, verify PayPal URL updates, and close cleanly
            dlg = app._open_support_dialog()
            dlg._select_amount(10)
            lang_checks["paypal_url_10"] = dlg.current_url
            dlg._select_amount(None)
            lang_checks["paypal_url_custom"] = dlg.current_url
            dlg.destroy()

            app.word_out_mode_var.set("custom_folder")
            app._update_word_output_controls()
            app.excel_out_mode_var.set("custom_folder")
            app._update_excel_output_controls()
            app.ppt_out_mode_var.set("custom_folder")
            app._update_ppt_output_controls()
            app.update_idletasks()
            app._on_close()
        else:
            app.after(80, check_done)

    app.after(150, check_done)
    threading.Thread(target=poster, daemon=True).start()
    app.mainloop()

    assert observed_names == ["中文拖放測試.pdf"]
    assert lang_checks["open_btn_state"] == "normal"
    assert Path(lang_checks["open_target"]).resolve() == tmp_path.resolve()
    assert any("Word" in t for t in mode_checks_zh)
    assert any("Excel" in t for t in mode_checks_zh)
    assert any("PPT" in t for t in mode_checks_zh)
    assert any("解鎖" in t for t in mode_checks_zh)

    assert "PDF 全能工具箱" in lang_checks["zh_title"]
    assert "需開啟密碼" in lang_checks["zh_badge"]

    assert "需打开密码" in lang_checks["zh_cn_badge"]
    assert "添加 PDF 文件" in lang_checks["zh_cn_btn"]

    assert "PDF ツールボックス" in lang_checks["ja_title"]
    assert "パスワード必要" in lang_checks["ja_badge"]

    assert "PDF Toolbox" in lang_checks["en_title"]
    assert "Password Needed" in lang_checks["en_badge"]
    assert any("Convert to Word" in t for t in mode_checks_en)
    assert any("Convert to Excel" in t for t in mode_checks_en)
    assert any("Convert to PPT" in t for t in mode_checks_en)
    assert any("Unlock Batch" in t for t in mode_checks_en)

    assert "PDF 全能工具箱" in lang_checks["back_zh_title"]
    assert lang_checks["paypal_url_10"].endswith("/10USD")
    assert lang_checks["paypal_url_custom"].startswith("https://")
    assert app._drop_target is not None
    assert app._drop_target.is_installed is False
