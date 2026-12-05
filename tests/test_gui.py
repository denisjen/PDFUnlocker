"""End-to-end GUI test covering 4-mode switching and live Win32 WM_DROPFILES drag & drop."""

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


def test_gui_all_four_modes_and_live_drag_drop(tmp_path: Path) -> None:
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

    app = PdfUnlockerApp()
    observed_names: list[str] = []
    mode_checks: list[str] = []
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
            for mode in (MODE_TO_WORD, MODE_TO_EXCEL, MODE_TO_PPT, MODE_UNLOCK):
                app.app_mode_switch.set(mode)
                app._on_app_mode_changed(mode)
                mode_checks.append(app.start_btn.cget("text"))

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
    assert any("Word" in t for t in mode_checks)
    assert any("Excel" in t for t in mode_checks)
    assert any("PPT" in t for t in mode_checks)
    assert any("解鎖" in t for t in mode_checks)
    assert app._drop_target is not None
    assert app._drop_target.is_installed is False
