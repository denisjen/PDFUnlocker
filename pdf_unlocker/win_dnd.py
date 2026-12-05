"""Native Windows Drag & Drop (WM_DROPFILES) hook for Tkinter / CustomTkinter.

Uses only Microsoft-signed Windows system DLLs (``user32.dll`` and
``shell32.dll``) via ``ctypes`` — avoiding unsigned third-party native DLLs
that may be blocked by Windows Application Control policies and simplifying
PyInstaller packaging.

IMPORTANT: Never invoke any Tkinter/Tcl method (such as ``widget.after``) from
inside a Win32 ``WNDPROC`` callback while ``mainloop()`` is active, because
``_tkinter`` releases the GIL around ``Tcl_DoOneEvent`` / ``DispatchMessageW``
and re-entering ``_tkinter`` from the callback causes a fatal GIL/thread-state
crash. Instead, ``_wndproc`` only appends extracted paths to a pure-Python
``deque``, which is drained safely by a Tkinter ``after()`` timer on the main
event loop.
"""

from __future__ import annotations

import ctypes
import sys
from collections import deque
from ctypes import wintypes
from pathlib import Path
from typing import Callable

WM_DROPFILES = 0x0233
WM_DESTROY = 0x0002
GWLP_WNDPROC = -4
MSGFLT_ADD = 1
WM_COPYGLOBALDATA = 0x0049

# Pointer-sized integer types for 32-bit / 64-bit Windows compatibility
LRESULT = ctypes.c_ssize_t
LONG_PTR = ctypes.c_ssize_t
WPARAM = ctypes.c_size_t
LPARAM = ctypes.c_ssize_t

WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wintypes.HWND, wintypes.UINT, WPARAM, LPARAM)


def _get_toplevel_hwnd(widget) -> int:
    """Resolve the outer Win32 HWND for a Tk top-level window."""
    user32 = ctypes.windll.user32
    user32.GetParent.argtypes = [wintypes.HWND]
    user32.GetParent.restype = wintypes.HWND

    inner_hwnd = int(widget.winfo_id())
    parent_hwnd = user32.GetParent(inner_hwnd)
    return int(parent_hwnd) if parent_hwnd else inner_hwnd


def _allow_uipi_drop_messages(hwnd: int) -> None:
    """Allow WM_DROPFILES across UIPI boundaries if running elevated."""
    user32 = ctypes.windll.user32
    try:
        change_filter = user32.ChangeWindowMessageFilterEx
    except AttributeError:
        return

    change_filter.argtypes = [
        wintypes.HWND,
        wintypes.UINT,
        wintypes.DWORD,
        ctypes.c_void_p,
    ]
    change_filter.restype = wintypes.BOOL
    for msg in (WM_DROPFILES, WM_COPYGLOBALDATA):
        change_filter(hwnd, msg, MSGFLT_ADD, None)


def _extract_dropped_paths(hdrop: int) -> list[Path]:
    """Extract all Unicode file/folder paths from an HDROP handle."""
    shell32 = ctypes.windll.shell32
    dropped: list[Path] = []
    try:
        count = shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
        for index in range(count):
            length = shell32.DragQueryFileW(hdrop, index, None, 0)
            if length <= 0:
                continue
            buf = ctypes.create_unicode_buffer(length + 1)
            shell32.DragQueryFileW(hdrop, index, buf, length + 1)
            if buf.value:
                dropped.append(Path(buf.value))
    finally:
        shell32.DragFinish(hdrop)
    return dropped


class WindowsDropTarget:
    """Attach a WM_DROPFILES handler to a Tkinter / CustomTkinter top-level window."""

    def __init__(
        self,
        window,
        on_drop: Callable[[list[Path]], None],
        poll_interval_ms: int = 80,
    ) -> None:
        self._window = window
        self._on_drop = on_drop
        self._poll_interval_ms = poll_interval_ms
        self._hwnd: int | None = None
        self._orig_wndproc: int | None = None
        self._proc_ref: WNDPROC | None = None  # Keep reference alive for GC safety
        self._installed = False
        self._pending_drops: deque[list[Path]] = deque()
        self._poll_after_id: str | None = None

    @property
    def is_installed(self) -> bool:
        return self._installed

    def install(self) -> bool:
        """Install the native Windows file-drop hook. Returns True on success."""
        if sys.platform != "win32" or self._installed:
            return self._installed

        self._window.update_idletasks()
        hwnd = _get_toplevel_hwnd(self._window)
        if not hwnd:
            return False

        user32 = ctypes.windll.user32
        shell32 = ctypes.windll.shell32

        is_64bit = ctypes.sizeof(ctypes.c_void_p) == 8
        set_wndproc = user32.SetWindowLongPtrW if is_64bit else user32.SetWindowLongW
        set_wndproc.argtypes = [wintypes.HWND, ctypes.c_int, LONG_PTR]
        set_wndproc.restype = LONG_PTR

        call_window_proc = user32.CallWindowProcW
        call_window_proc.argtypes = [
            LONG_PTR,
            wintypes.HWND,
            wintypes.UINT,
            WPARAM,
            LPARAM,
        ]
        call_window_proc.restype = LRESULT

        shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
        shell32.DragAcceptFiles.restype = None
        shell32.DragQueryFileW.argtypes = [
            ctypes.c_void_p,
            wintypes.UINT,
            wintypes.LPWSTR,
            wintypes.UINT,
        ]
        shell32.DragQueryFileW.restype = wintypes.UINT
        shell32.DragFinish.argtypes = [ctypes.c_void_p]
        shell32.DragFinish.restype = None

        _allow_uipi_drop_messages(hwnd)
        shell32.DragAcceptFiles(hwnd, True)

        pending = self._pending_drops

        def _wndproc(h: int, msg: int, wparam: int, lparam: int) -> int:
            orig = self._orig_wndproc
            if msg == WM_DROPFILES:
                try:
                    paths = _extract_dropped_paths(wparam)
                    if paths:
                        pending.append(paths)
                except Exception:  # noqa: BLE001
                    pass
                return 0
            if msg == WM_DESTROY:
                self._restore_wndproc()
            if orig:
                return call_window_proc(orig, h, msg, wparam, lparam)
            return 0

        self._proc_ref = WNDPROC(_wndproc)
        proc_addr = ctypes.cast(self._proc_ref, ctypes.c_void_p).value
        if not proc_addr:
            return False

        prev = set_wndproc(hwnd, GWLP_WNDPROC, proc_addr)
        if not prev:
            self._proc_ref = None
            return False

        self._hwnd = hwnd
        self._orig_wndproc = int(prev)
        self._installed = True
        self._schedule_poll()
        return True

    def _schedule_poll(self) -> None:
        if not self._installed:
            return
        try:
            self._poll_after_id = self._window.after(
                self._poll_interval_ms,
                self._poll_pending_drops,
            )
        except Exception:  # noqa: BLE001
            self._poll_after_id = None

    def _poll_pending_drops(self) -> None:
        self._poll_after_id = None
        if not self._installed:
            return
        try:
            while self._pending_drops:
                paths = self._pending_drops.popleft()
                self._on_drop(paths)
        finally:
            self._schedule_poll()

    def _restore_wndproc(self) -> None:
        if not self._installed or not self._hwnd or not self._orig_wndproc:
            return
        try:
            user32 = ctypes.windll.user32
            shell32 = ctypes.windll.shell32
            is_64bit = ctypes.sizeof(ctypes.c_void_p) == 8
            set_wndproc = user32.SetWindowLongPtrW if is_64bit else user32.SetWindowLongW
            set_wndproc.argtypes = [wintypes.HWND, ctypes.c_int, LONG_PTR]
            set_wndproc.restype = LONG_PTR
            set_wndproc(self._hwnd, GWLP_WNDPROC, self._orig_wndproc)
            shell32.DragAcceptFiles(self._hwnd, False)
        except Exception:  # noqa: BLE001
            pass
        finally:
            self._installed = False
            self._orig_wndproc = None

    def uninstall(self) -> None:
        """Stop polling and restore the original WndProc before closing the window."""
        if self._poll_after_id is not None:
            try:
                self._window.after_cancel(self._poll_after_id)
            except Exception:  # noqa: BLE001
                pass
            self._poll_after_id = None
        self._restore_wndproc()
        self._proc_ref = None


def enable_windows_drag_drop(
    window,
    on_drop: Callable[[list[Path]], None],
) -> WindowsDropTarget:
    """Enable native Windows file/folder Drag & Drop on a Tk/CTk window."""
    target = WindowsDropTarget(window, on_drop)
    target.install()
    return target
