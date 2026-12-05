"""Modern CustomTkinter desktop GUI for batch PDF password removal and PDF-to-Word conversion."""

from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

from pdf_unlocker import __version__
from pdf_unlocker.engine import (
    PdfInspection,
    PdfLockState,
    UnlockResult,
    UnlockStatus,
    UnlockTask,
    discover_pdfs_in_folder,
    expand_input_paths,
    format_file_size,
    inspect_pdf,
    unlock_batch,
)
from pdf_unlocker.office_converters import (
    ExcelSheetMode,
    PptLayoutMode,
    SlideAspectRatio,
    convert_batch_to_excel,
    convert_batch_to_ppt,
)
from pdf_unlocker.win_dnd import WindowsDropTarget, enable_windows_drag_drop
from pdf_unlocker.word_converter import (
    ConvertEngine,
    ConvertResult,
    ConvertStatus,
    ConvertTask,
    convert_batch_to_word,
    is_msword_available,
)

UI_FONT = "Microsoft JhengHei UI"

MODE_UNLOCK = "🔓 移除密碼"
MODE_TO_WORD = "📝 轉 Word (.docx)"
MODE_TO_EXCEL = "📊 轉 Excel (.xlsx)"
MODE_TO_PPT = "📽️ 轉 PPT (.pptx)"

WORD_ENGINE_LABELS = {
    "自動（優先 Word 高保真）": ConvertEngine.AUTO,
    "Microsoft Word 高保真排版": ConvertEngine.MSWORD,
    "內建極速離線引擎（免開 Word）": ConvertEngine.BUILTIN,
}

EXCEL_SHEET_LABELS = {
    "每頁一個工作表": ExcelSheetMode.PER_PAGE,
    "合併至單一工作表": ExcelSheetMode.SINGLE_SHEET,
}

PPT_LAYOUT_LABELS = {
    "高保真原排版（100% 還原）": PptLayoutMode.VISUAL_EXACT,
    "座標還原可編輯版面": PptLayoutMode.EDITABLE_POSITIONED,
}

PPT_RATIO_LABELS = {
    "依原 PDF 比例": SlideAspectRatio.AUTO,
    "寬螢幕 16:9": SlideAspectRatio.WIDESCREEN_16_9,
    "標準 4:3": SlideAspectRatio.STANDARD_4_3,
}

STATUS_STYLES: dict[str, tuple[str, tuple[str, str], tuple[str, str]]] = {
    # key -> (label_text, fg_color(light, dark), text_color(light, dark))
    "unlocked": ("🔓 無密碼", ("#E5E7EB", "#2B303A"), ("#374151", "#CBD5E1")),
    "owner_locked": ("🛡️ 僅權限鎖定", ("#FEF3C7", "#423315"), ("#92400E", "#FCD34D")),
    "user_locked": ("🔒 需開啟密碼", ("#DBEAFE", "#172E4D"), ("#1E40AF", "#93C5FD")),
    "invalid": ("⚠️ 無法讀取", ("#FEE2E2", "#471D22"), ("#991B1B", "#FCA5A5")),
    "processing": ("⏳ 處理中...", ("#E0E7FF", "#232952"), ("#3730A3", "#A5B4FC")),
    "success": ("✅ 解鎖成功", ("#DCFCE7", "#143B27"), ("#166534", "#86EFAC")),
    "converted": ("✅ 轉換成功", ("#DCFCE7", "#143B27"), ("#166534", "#86EFAC")),
    "already_unlocked": ("⏭️ 已略過", ("#F3F4F6", "#2B303A"), ("#4B5563", "#9CA3AF")),
    "wrong_password": ("❌ 密碼錯誤", ("#FEE2E2", "#471D22"), ("#991B1B", "#FCA5A5")),
    "needs_password": ("🔑 請輸入密碼", ("#FFEDD5", "#4A2B13"), ("#9A3412", "#FDBA74")),
    "error": ("❌ 處理失敗", ("#FEE2E2", "#471D22"), ("#991B1B", "#FCA5A5")),
    "cancelled": ("⏹ 已取消", ("#F3F4F6", "#2B303A"), ("#6B7280", "#9CA3AF")),
}


def open_in_file_explorer(target_path: Path) -> None:
    """Open Windows Explorer and select a file, or open a directory."""
    try:
        resolved = target_path.resolve()
        if sys.platform == "win32":
            if resolved.is_file():
                subprocess.Popen(["explorer", f"/select,{resolved}"])
            elif resolved.is_dir():
                os.startfile(str(resolved))
        elif sys.platform == "darwin":
            subprocess.Popen(["open", "-R", str(resolved)])
        else:
            folder = resolved.parent if resolved.is_file() else resolved
            subprocess.Popen(["xdg-open", str(folder)])
    except Exception as exc:  # noqa: BLE001
        messagebox.showerror("無法開啟資料夾", f"開啟路徑失敗：\n{exc}")


class FileQueueRow(ctk.CTkFrame):
    """A single PDF entry row in the batch queue."""

    def __init__(
        self,
        master: ctk.CTkBaseClass,
        inspection: PdfInspection,
        show_password: bool,
        on_remove: callable,
        on_toggle: callable,
    ) -> None:
        super().__init__(
            master,
            corner_radius=10,
            fg_color=("#F8FAFC", "#1F242D"),
            border_width=1,
            border_color=("#E2E8F0", "#2E3543"),
        )
        self.inspection = inspection
        self.source_path = inspection.path
        self.output_path: Path | None = None
        self.last_status: UnlockStatus | ConvertStatus | None = None
        self._on_remove = on_remove
        self._on_toggle = on_toggle

        self.grid_columnconfigure(1, weight=3)
        self.grid_columnconfigure(2, weight=0)
        self.grid_columnconfigure(3, weight=1)
        self.grid_columnconfigure(4, weight=0)

        # 1. Include checkbox
        default_checked = inspection.state != PdfLockState.INVALID
        self.selected_var = ctk.BooleanVar(value=default_checked)
        self.checkbox = ctk.CTkCheckBox(
            self,
            text="",
            width=24,
            variable=self.selected_var,
            command=self._on_toggle,
        )
        self.checkbox.grid(row=0, column=0, padx=(12, 4), pady=10, sticky="w")

        # 2. File info (name + subtitle)
        info_frame = ctk.CTkFrame(self, fg_color="transparent")
        info_frame.grid(row=0, column=1, padx=6, pady=8, sticky="ew")
        info_frame.grid_columnconfigure(0, weight=1)

        self.name_label = ctk.CTkLabel(
            info_frame,
            text=self.source_path.name,
            font=ctk.CTkFont(family=UI_FONT, size=13, weight="bold"),
            anchor="w",
        )
        self.name_label.grid(row=0, column=0, sticky="ew")

        self.detail_label = ctk.CTkLabel(
            info_frame,
            text=self._build_detail_text(),
            font=ctk.CTkFont(family=UI_FONT, size=11),
            text_color=("#64748B", "#94A3B8"),
            anchor="w",
        )
        self.detail_label.grid(row=1, column=0, sticky="ew")

        # 3. Status badge
        self.badge_frame = ctk.CTkFrame(self, corner_radius=8)
        self.badge_frame.grid(row=0, column=2, padx=8, pady=10, sticky="w")
        self.badge_label = ctk.CTkLabel(
            self.badge_frame,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=11, weight="bold"),
            width=116,
        )
        self.badge_label.pack(padx=8, pady=4)

        # 4. Per-file password entry
        self.password_var = ctk.StringVar(value="")
        self.password_entry = ctk.CTkEntry(
            self,
            textvariable=self.password_var,
            placeholder_text="使用共用密碼",
            show="" if show_password else "•",
            width=165,
            height=30,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.password_entry.grid(row=0, column=3, padx=8, pady=10, sticky="ew")

        # 5. Row action buttons
        actions = ctk.CTkFrame(self, fg_color="transparent")
        actions.grid(row=0, column=4, padx=(4, 10), pady=10, sticky="e")

        self.open_btn = ctk.CTkButton(
            actions,
            text="📂",
            width=32,
            height=30,
            corner_radius=8,
            fg_color=("#E2E8F0", "#2B3240"),
            hover_color=("#CBD5E1", "#3B4456"),
            text_color=("#1E293B", "#E2E8F0"),
            font=ctk.CTkFont(family=UI_FONT, size=13),
            command=self._open_location,
        )
        self.open_btn.pack(side="left", padx=(0, 6))

        self.remove_btn = ctk.CTkButton(
            actions,
            text="✕",
            width=32,
            height=30,
            corner_radius=8,
            fg_color="transparent",
            hover_color=("#FEE2E2", "#471D22"),
            text_color=("#64748B", "#94A3B8"),
            font=ctk.CTkFont(family=UI_FONT, size=13, weight="bold"),
            command=lambda: self._on_remove(self),
        )
        self.remove_btn.pack(side="left")

        self.apply_inspection(inspection)

    def _build_detail_text(self, extra_message: str = "") -> str:
        parent_str = str(self.source_path.parent)
        if len(parent_str) > 48:
            parent_str = "..." + parent_str[-45:]
        parts = [format_file_size(self.inspection.file_size)]
        if self.inspection.page_count is not None:
            parts.append(f"{self.inspection.page_count} 頁")
        parts.append(parent_str)
        base = "  •  ".join(parts)
        if extra_message:
            return f"{extra_message}  ｜  {base}"
        if self.inspection.error:
            return f"{self.inspection.error}  ｜  {base}"
        return base

    def _set_badge(self, style_key: str) -> None:
        text, fg_color, text_color = STATUS_STYLES[style_key]
        self.badge_frame.configure(fg_color=fg_color)
        self.badge_label.configure(text=text, text_color=text_color)

    def apply_inspection(self, inspection: PdfInspection) -> None:
        self.inspection = inspection
        self.last_status = None
        self.output_path = None
        self._set_badge(inspection.state.value)
        self.detail_label.configure(text=self._build_detail_text())

        if inspection.state == PdfLockState.USER_LOCKED:
            self.password_entry.configure(state="normal", placeholder_text="使用共用密碼")
        elif inspection.state == PdfLockState.OWNER_LOCKED:
            self.password_entry.configure(state="normal", placeholder_text="免填密碼（可選）")
        else:
            self.password_entry.configure(state="disabled", placeholder_text="不需密碼")

    def set_processing(self, message: str = "正在移除密碼與加密限制...") -> None:
        self._set_badge("processing")
        self.detail_label.configure(text=self._build_detail_text(message))

    def apply_result(self, result: UnlockResult) -> None:
        self.last_status = result.status
        self.output_path = result.output_path
        self._set_badge(result.status.value)
        extra = result.message
        if result.output_path is not None:
            extra = f"{result.message} → {result.output_path.name}"
        self.detail_label.configure(text=self._build_detail_text(extra))

    def apply_convert_result(self, result: ConvertResult) -> None:
        self.last_status = result.status
        self.output_path = result.output_path
        style_key = "converted" if result.status == ConvertStatus.SUCCESS else result.status.value
        self._set_badge(style_key)
        extra = result.message
        if result.output_path is not None:
            extra = f"{result.message} → {result.output_path.name}"
        self.detail_label.configure(text=self._build_detail_text(extra))

    def set_password_visible(self, visible: bool) -> None:
        self.password_entry.configure(show="" if visible else "•")

    def set_controls_enabled(self, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        self.checkbox.configure(state=state)
        self.remove_btn.configure(state=state)
        if enabled and self.inspection.state in (
            PdfLockState.USER_LOCKED,
            PdfLockState.OWNER_LOCKED,
        ):
            self.password_entry.configure(state="normal")
        else:
            self.password_entry.configure(state="disabled")

    def _open_location(self) -> None:
        target = self.output_path if (self.output_path and self.output_path.exists()) else self.source_path
        open_in_file_explorer(target)


class PdfUnlockerApp(ctk.CTk):
    """Main desktop window for batch PDF password removal."""

    def __init__(self, initial_paths: list[Path] | None = None) -> None:
        super().__init__()

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.title(f"PDF 全能工具箱（解鎖 ＆ 轉 Word／Excel／PPT）  v{__version__}")
        self.geometry("1060x800")
        self.minsize(900, 680)
        self._center_window(1060, 800)
        self._apply_window_icon()

        self.rows: list[FileQueueRow] = []
        self._path_index: set[Path] = set()
        self._is_running = False
        self._cancel_event = threading.Event()
        self._last_output_path: Path | None = None
        self._drop_target: WindowsDropTarget | None = None
        self._worker_queue: queue.Queue = queue.Queue()
        self._worker_row_map: dict[Path, FileQueueRow] = {}
        self._worker_output_dir: Path | None = None
        self._worker_mode: str = MODE_UNLOCK
        self._msword_detected = is_msword_available()

        self._build_ui()
        self._refresh_summary()

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._setup_drag_drop)
        if initial_paths:
            self.after(150, lambda p=initial_paths: self._handle_dropped_paths(p))

    def _apply_window_icon(self) -> None:
        """Set window icon from bundled or local assets/app.ico when available."""
        candidates: list[Path] = []
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            candidates.append(Path(meipass) / "assets" / "app.ico")
        candidates.append(Path(__file__).resolve().parent.parent / "assets" / "app.ico")
        for ico_path in candidates:
            if ico_path.exists():
                try:
                    self.iconbitmap(default=str(ico_path))
                except Exception:  # noqa: BLE001
                    pass
                break

    def _setup_drag_drop(self) -> None:
        """Register native Windows WM_DROPFILES drag-and-drop hook."""
        try:
            self._drop_target = enable_windows_drag_drop(self, self._handle_dropped_paths)
        except Exception:  # noqa: BLE001
            self._drop_target = None

    def _center_window(self, width: int, height: int) -> None:
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        pos_x = max(0, (screen_w - width) // 2)
        pos_y = max(0, (screen_h - height) // 2 - 20)
        self.geometry(f"{width}x{height}+{pos_x}+{pos_y}")

    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(3, weight=1)  # File queue expands

        # ── 1. Header ───────────────────────────────────────────────
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, padx=20, pady=(14, 6), sticky="ew")
        header.grid_columnconfigure(0, weight=1)

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.grid(row=0, column=0, sticky="w")

        title_row = ctk.CTkFrame(title_box, fg_color="transparent")
        title_row.pack(anchor="w")

        ctk.CTkLabel(
            title_row,
            text="🧰 PDF 全能工具箱",
            font=ctk.CTkFont(family=UI_FONT, size=22, weight="bold"),
        ).pack(side="left")

        pill = ctk.CTkFrame(
            title_row,
            corner_radius=12,
            fg_color=("#DCFCE7", "#143B27"),
        )
        pill.pack(side="left", padx=(10, 0), pady=2)
        ctk.CTkLabel(
            pill,
            text="100% 本機離線處理",
            font=ctk.CTkFont(family=UI_FONT, size=11, weight="bold"),
            text_color=("#166534", "#86EFAC"),
        ).pack(padx=10, pady=2)

        dnd_pill = ctk.CTkFrame(
            title_row,
            corner_radius=12,
            fg_color=("#DBEAFE", "#172E4D"),
        )
        dnd_pill.pack(side="left", padx=(8, 0), pady=2)
        ctk.CTkLabel(
            dnd_pill,
            text="📥 支援滑鼠拖放",
            font=ctk.CTkFont(family=UI_FONT, size=11, weight="bold"),
            text_color=("#1E40AF", "#93C5FD"),
        ).pack(padx=10, pady=2)

        ctk.CTkLabel(
            title_box,
            text="批次移除 PDF 密碼與權限鎖定，並支援批次轉換為 Word (.docx)、Excel (.xlsx) 與 PowerPoint (.pptx)",
            font=ctk.CTkFont(family=UI_FONT, size=12),
            text_color=("#64748B", "#94A3B8"),
        ).pack(anchor="w", pady=(2, 0))

        self.theme_switch = ctk.CTkSegmentedButton(
            header,
            values=["深色", "淺色", "系統"],
            command=self._change_theme,
            font=ctk.CTkFont(family=UI_FONT, size=12),
            width=144,
            height=32,
        )
        self.theme_switch.set("深色")
        self.theme_switch.grid(row=0, column=1, sticky="e")

        # ── 1b. Full-width 4-Mode Switcher ──────────────────────────
        mode_bar = ctk.CTkFrame(self, fg_color="transparent")
        mode_bar.grid(row=1, column=0, padx=20, pady=(2, 8), sticky="ew")
        mode_bar.grid_columnconfigure(0, weight=1)

        self.app_mode_switch = ctk.CTkSegmentedButton(
            mode_bar,
            values=[MODE_UNLOCK, MODE_TO_WORD, MODE_TO_EXCEL, MODE_TO_PPT],
            command=self._on_app_mode_changed,
            font=ctk.CTkFont(family=UI_FONT, size=13, weight="bold"),
            height=38,
        )
        self.app_mode_switch.set(MODE_UNLOCK)
        self.app_mode_switch.grid(row=0, column=0, sticky="ew")

        # ── 2. Toolbar ──────────────────────────────────────────────
        toolbar = ctk.CTkFrame(self, corner_radius=12, fg_color=("#FFFFFF", "#181C24"))
        toolbar.grid(row=2, column=0, padx=20, pady=(0, 10), sticky="ew")
        toolbar.grid_columnconfigure(3, weight=1)

        self.add_files_btn = ctk.CTkButton(
            toolbar,
            text="＋ 新增 PDF 檔案",
            height=36,
            corner_radius=8,
            font=ctk.CTkFont(family=UI_FONT, size=13, weight="bold"),
            command=self._add_files,
        )
        self.add_files_btn.grid(row=0, column=0, padx=(12, 8), pady=10)

        self.add_folder_btn = ctk.CTkButton(
            toolbar,
            text="📁 加入資料夾",
            height=36,
            corner_radius=8,
            fg_color=("#E2E8F0", "#2A3140"),
            hover_color=("#CBD5E1", "#384154"),
            text_color=("#0F172A", "#F1F5F9"),
            font=ctk.CTkFont(family=UI_FONT, size=13),
            command=self._add_folder,
        )
        self.add_folder_btn.grid(row=0, column=1, padx=(0, 10), pady=10)

        self.recursive_var = ctk.BooleanVar(value=True)
        self.recursive_cb = ctk.CTkCheckBox(
            toolbar,
            text="包含子資料夾",
            variable=self.recursive_var,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.recursive_cb.grid(row=0, column=2, padx=4, pady=10)

        right_tools = ctk.CTkFrame(toolbar, fg_color="transparent")
        right_tools.grid(row=0, column=4, padx=12, pady=10, sticky="e")

        self.rescan_btn = ctk.CTkButton(
            right_tools,
            text="🔄 重新檢查",
            width=96,
            height=32,
            corner_radius=8,
            fg_color="transparent",
            border_width=1,
            border_color=("#CBD5E1", "#334155"),
            text_color=("#334155", "#CBD5E1"),
            hover_color=("#F1F5F9", "#262D3B"),
            font=ctk.CTkFont(family=UI_FONT, size=12),
            command=self._rescan_all,
        )
        self.rescan_btn.pack(side="left", padx=(0, 8))

        self.clear_done_btn = ctk.CTkButton(
            right_tools,
            text="清除已完成",
            width=92,
            height=32,
            corner_radius=8,
            fg_color="transparent",
            border_width=1,
            border_color=("#CBD5E1", "#334155"),
            text_color=("#334155", "#CBD5E1"),
            hover_color=("#F1F5F9", "#262D3B"),
            font=ctk.CTkFont(family=UI_FONT, size=12),
            command=self._clear_completed,
        )
        self.clear_done_btn.pack(side="left", padx=(0, 8))

        self.clear_all_btn = ctk.CTkButton(
            right_tools,
            text="清空清單",
            width=82,
            height=32,
            corner_radius=8,
            fg_color="transparent",
            border_width=1,
            border_color=("#FECACA", "#5C262B"),
            text_color=("#B91C1C", "#FCA5A5"),
            hover_color=("#FEE2E2", "#471D22"),
            font=ctk.CTkFont(family=UI_FONT, size=12),
            command=self._clear_all,
        )
        self.clear_all_btn.pack(side="left")

        # ── 3. File Queue Area ──────────────────────────────────────
        queue_card = ctk.CTkFrame(self, corner_radius=12, fg_color=("#FFFFFF", "#181C24"))
        queue_card.grid(row=3, column=0, padx=20, pady=(0, 10), sticky="nsew")
        queue_card.grid_columnconfigure(0, weight=1)
        queue_card.grid_rowconfigure(1, weight=1)

        # Table header
        col_header = ctk.CTkFrame(queue_card, fg_color="transparent")
        col_header.grid(row=0, column=0, padx=14, pady=(10, 4), sticky="ew")
        col_header.grid_columnconfigure(1, weight=3)
        col_header.grid_columnconfigure(2, weight=0)
        col_header.grid_columnconfigure(3, weight=1)
        col_header.grid_columnconfigure(4, weight=0)

        self.select_all_var = ctk.BooleanVar(value=True)
        self.select_all_cb = ctk.CTkCheckBox(
            col_header,
            text="",
            width=24,
            variable=self.select_all_var,
            command=self._toggle_select_all,
        )
        self.select_all_cb.grid(row=0, column=0, padx=(10, 4), sticky="w")

        header_font = ctk.CTkFont(family=UI_FONT, size=12, weight="bold")
        header_color = ("#64748B", "#94A3B8")

        ctk.CTkLabel(col_header, text="PDF 檔案清單", font=header_font, text_color=header_color, anchor="w").grid(
            row=0, column=1, padx=6, sticky="ew"
        )
        ctk.CTkLabel(col_header, text="鎖定狀態", font=header_font, text_color=header_color, width=132, anchor="center").grid(
            row=0, column=2, padx=8
        )
        ctk.CTkLabel(col_header, text="個別密碼（選填）", font=header_font, text_color=header_color, width=165, anchor="w").grid(
            row=0, column=3, padx=8, sticky="ew"
        )
        ctk.CTkLabel(col_header, text="操作", font=header_font, text_color=header_color, width=74, anchor="center").grid(
            row=0, column=4, padx=(4, 10)
        )

        # Scrollable queue list
        self.scroll_frame = ctk.CTkScrollableFrame(
            queue_card,
            fg_color="transparent",
            corner_radius=8,
        )
        self.scroll_frame.grid(row=1, column=0, padx=8, pady=(0, 10), sticky="nsew")
        self.scroll_frame.grid_columnconfigure(0, weight=1)

        self.empty_placeholder = ctk.CTkFrame(
            self.scroll_frame,
            fg_color=("#F8FAFC", "#1F242D"),
            corner_radius=12,
            border_width=2,
            border_color=("#CBD5E1", "#334155"),
        )
        self.empty_placeholder.grid(row=0, column=0, padx=16, pady=36, sticky="ew")
        ctk.CTkLabel(
            self.empty_placeholder,
            text="📥 直接將 PDF 檔案或資料夾拖放到這裡",
            font=ctk.CTkFont(family=UI_FONT, size=17, weight="bold"),
        ).pack(pady=(30, 8))
        ctk.CTkLabel(
            self.empty_placeholder,
            text="支援一次拖入多個 PDF 或整個資料夾，或點擊上方「＋ 新增 PDF 檔案」／「📁 加入資料夾」開始批次解鎖",
            font=ctk.CTkFont(family=UI_FONT, size=12),
            text_color=("#64748B", "#94A3B8"),
        ).pack(pady=(0, 30))

        # ── 4. Settings Panel (Password + Output) ───────────────────
        settings = ctk.CTkFrame(self, fg_color="transparent")
        settings.grid(row=4, column=0, padx=20, pady=(0, 10), sticky="ew")
        settings.grid_columnconfigure(0, weight=1)
        settings.grid_columnconfigure(1, weight=1)

        # Left card: Global password
        pw_card = ctk.CTkFrame(settings, corner_radius=12, fg_color=("#FFFFFF", "#181C24"))
        pw_card.grid(row=0, column=0, padx=(0, 8), sticky="nsew")
        pw_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            pw_card,
            text="🔑 共用密碼設定",
            font=ctk.CTkFont(family=UI_FONT, size=14, weight="bold"),
        ).grid(row=0, column=0, padx=16, pady=(12, 4), sticky="w")

        pw_input_row = ctk.CTkFrame(pw_card, fg_color="transparent")
        pw_input_row.grid(row=1, column=0, padx=16, pady=(4, 6), sticky="ew")
        pw_input_row.grid_columnconfigure(0, weight=1)

        self.global_pw_var = ctk.StringVar(value="")
        self.global_pw_entry = ctk.CTkEntry(
            pw_input_row,
            textvariable=self.global_pw_var,
            placeholder_text="輸入 PDF 開啟密碼（若各檔密碼不同可在上方個別填寫）",
            show="•",
            height=36,
            font=ctk.CTkFont(family=UI_FONT, size=13),
        )
        self.global_pw_entry.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        self.global_pw_entry.bind("<Return>", lambda _e: self._on_primary_action())

        self.show_pw_var = ctk.BooleanVar(value=False)
        self.show_pw_cb = ctk.CTkCheckBox(
            pw_input_row,
            text="顯示密碼",
            variable=self.show_pw_var,
            command=self._toggle_password_visibility,
            font=ctk.CTkFont(family=UI_FONT, size=12),
            width=84,
        )
        self.show_pw_cb.grid(row=0, column=1, sticky="e")

        self.pw_hint_label = ctk.CTkLabel(
            pw_card,
            text="提示：僅有限制列印／複製（🛡️ 僅權限鎖定）的檔案不需密碼即可直接移除限制。",
            font=ctk.CTkFont(family=UI_FONT, size=11),
            text_color=("#64748B", "#94A3B8"),
            anchor="w",
            justify="left",
            wraplength=430,
        )
        self.pw_hint_label.grid(row=2, column=0, padx=16, pady=(2, 14), sticky="ew")

        # Right card container (switches cleanly between Unlock settings & Word conversion settings)
        self.right_settings_container = ctk.CTkFrame(settings, fg_color="transparent")
        self.right_settings_container.grid(row=0, column=1, padx=(8, 0), sticky="nsew")
        self.right_settings_container.grid_columnconfigure(0, weight=1)
        self.right_settings_container.grid_rowconfigure(0, weight=1)

        # Right card A: Unlock Output options
        self.out_card = ctk.CTkFrame(
            self.right_settings_container,
            corner_radius=12,
            fg_color=("#FFFFFF", "#181C24"),
        )
        self.out_card.grid(row=0, column=0, sticky="nsew")
        self.out_card.grid_columnconfigure(0, weight=1)

        out_title_row = ctk.CTkFrame(self.out_card, fg_color="transparent")
        out_title_row.grid(row=0, column=0, padx=16, pady=(12, 4), sticky="ew")
        out_title_row.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            out_title_row,
            text="💾 解鎖輸出設定",
            font=ctk.CTkFont(family=UI_FONT, size=14, weight="bold"),
        ).grid(row=0, column=0, sticky="w")

        self.skip_unlocked_var = ctk.BooleanVar(value=True)
        self.skip_unlocked_cb = ctk.CTkCheckBox(
            out_title_row,
            text="略過未加密檔案",
            variable=self.skip_unlocked_var,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.skip_unlocked_cb.grid(row=0, column=1, sticky="e")

        self.output_mode_var = ctk.StringVar(value="same_folder")
        mode_row = ctk.CTkFrame(self.out_card, fg_color="transparent")
        mode_row.grid(row=1, column=0, padx=16, pady=(4, 4), sticky="ew")

        self.rb_same = ctk.CTkRadioButton(
            mode_row,
            text="原資料夾另存",
            variable=self.output_mode_var,
            value="same_folder",
            command=self._update_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_same.pack(side="left", padx=(0, 14))

        self.rb_custom = ctk.CTkRadioButton(
            mode_row,
            text="指定輸出資料夾",
            variable=self.output_mode_var,
            value="custom_folder",
            command=self._update_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_custom.pack(side="left", padx=(0, 14))

        self.rb_overwrite = ctk.CTkRadioButton(
            mode_row,
            text="直接覆寫原檔",
            variable=self.output_mode_var,
            value="overwrite",
            command=self._update_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_overwrite.pack(side="left")

        # Sub-row for suffix / custom folder selector
        self.output_detail_frame = ctk.CTkFrame(self.out_card, fg_color="transparent")
        self.output_detail_frame.grid(row=2, column=0, padx=16, pady=(4, 12), sticky="ew")
        self.output_detail_frame.grid_columnconfigure(1, weight=1)

        self.suffix_label = ctk.CTkLabel(
            self.output_detail_frame,
            text="檔名後綴：",
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.suffix_var = ctk.StringVar(value="_unlocked")
        self.suffix_entry = ctk.CTkEntry(
            self.output_detail_frame,
            textvariable=self.suffix_var,
            height=30,
            width=140,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.suffix_hint = ctk.CTkLabel(
            self.output_detail_frame,
            text="例：合約.pdf → 合約_unlocked.pdf",
            font=ctk.CTkFont(family=UI_FONT, size=11),
            text_color=("#64748B", "#94A3B8"),
        )

        self.custom_dir_var = ctk.StringVar(value="")
        self.custom_dir_entry = ctk.CTkEntry(
            self.output_detail_frame,
            textvariable=self.custom_dir_var,
            placeholder_text="尚未選擇輸出資料夾...",
            height=30,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.browse_dir_btn = ctk.CTkButton(
            self.output_detail_frame,
            text="瀏覽...",
            width=76,
            height=30,
            corner_radius=8,
            command=self._choose_output_dir,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )

        self.overwrite_warn_label = ctk.CTkLabel(
            self.output_detail_frame,
            text="⚠️ 注意：解鎖成功後將直接取代原始 PDF 檔案，無法還原！",
            font=ctk.CTkFont(family=UI_FONT, size=12),
            text_color=("#B45309", "#FBBF24"),
            anchor="w",
        )

        self._update_output_controls()

        # Right card B: PDF to Word (.docx) conversion options
        self.word_card = ctk.CTkFrame(
            self.right_settings_container,
            corner_radius=12,
            fg_color=("#FFFFFF", "#181C24"),
        )
        self.word_card.grid_columnconfigure(0, weight=1)

        word_title_row = ctk.CTkFrame(self.word_card, fg_color="transparent")
        word_title_row.grid(row=0, column=0, padx=16, pady=(12, 4), sticky="ew")
        word_title_row.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            word_title_row,
            text="📝 Word (.docx) 轉換設定",
            font=ctk.CTkFont(family=UI_FONT, size=14, weight="bold"),
        ).grid(row=0, column=0, sticky="w")

        default_engine_label = (
            "自動（優先 Word 高保真）" if self._msword_detected else "內建極速離線引擎（免開 Word）"
        )
        self.word_engine_var = ctk.StringVar(value=default_engine_label)
        self.word_engine_menu = ctk.CTkOptionMenu(
            word_title_row,
            variable=self.word_engine_var,
            values=list(WORD_ENGINE_LABELS.keys()),
            font=ctk.CTkFont(family=UI_FONT, size=12),
            dropdown_font=ctk.CTkFont(family=UI_FONT, size=12),
            width=215,
            height=28,
        )
        self.word_engine_menu.grid(row=0, column=1, sticky="e")

        word_out_row = ctk.CTkFrame(self.word_card, fg_color="transparent")
        word_out_row.grid(row=1, column=0, padx=16, pady=(4, 4), sticky="ew")

        self.word_out_mode_var = ctk.StringVar(value="same_folder")
        self.rb_word_same = ctk.CTkRadioButton(
            word_out_row,
            text="原資料夾輸出 (.docx)",
            variable=self.word_out_mode_var,
            value="same_folder",
            command=self._update_word_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_word_same.pack(side="left", padx=(0, 14))

        self.rb_word_custom = ctk.CTkRadioButton(
            word_out_row,
            text="指定輸出資料夾",
            variable=self.word_out_mode_var,
            value="custom_folder",
            command=self._update_word_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_word_custom.pack(side="left")

        self.word_detail_frame = ctk.CTkFrame(self.word_card, fg_color="transparent")
        self.word_detail_frame.grid(row=2, column=0, padx=16, pady=(4, 12), sticky="ew")
        self.word_detail_frame.grid_columnconfigure(0, weight=1)

        self.word_opts_row = ctk.CTkFrame(self.word_detail_frame, fg_color="transparent")
        self.word_include_images_var = ctk.BooleanVar(value=True)
        self.word_images_cb = ctk.CTkCheckBox(
            self.word_opts_row,
            text="匯出內嵌圖片",
            variable=self.word_include_images_var,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.word_images_cb.pack(side="left", padx=(0, 16))

        self.word_page_breaks_var = ctk.BooleanVar(value=True)
        self.word_breaks_cb = ctk.CTkCheckBox(
            self.word_opts_row,
            text="保留原始分頁",
            variable=self.word_page_breaks_var,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.word_breaks_cb.pack(side="left")

        self.word_custom_dir_entry = ctk.CTkEntry(
            self.word_detail_frame,
            textvariable=self.custom_dir_var,
            placeholder_text="尚未選擇 Word 輸出資料夾...",
            height=30,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.word_browse_dir_btn = ctk.CTkButton(
            self.word_detail_frame,
            text="瀏覽...",
            width=76,
            height=30,
            corner_radius=8,
            command=self._choose_output_dir,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self._update_word_output_controls()

        # Right card C: PDF to Excel (.xlsx) conversion options
        self.excel_card = ctk.CTkFrame(
            self.right_settings_container,
            corner_radius=12,
            fg_color=("#FFFFFF", "#181C24"),
        )
        self.excel_card.grid_columnconfigure(0, weight=1)

        excel_title_row = ctk.CTkFrame(self.excel_card, fg_color="transparent")
        excel_title_row.grid(row=0, column=0, padx=16, pady=(12, 4), sticky="ew")
        excel_title_row.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            excel_title_row,
            text="📊 Excel (.xlsx) 轉換設定",
            font=ctk.CTkFont(family=UI_FONT, size=14, weight="bold"),
        ).grid(row=0, column=0, sticky="w")

        self.excel_sheet_var = ctk.StringVar(value="每頁一個工作表")
        self.excel_sheet_menu = ctk.CTkOptionMenu(
            excel_title_row,
            variable=self.excel_sheet_var,
            values=list(EXCEL_SHEET_LABELS.keys()),
            font=ctk.CTkFont(family=UI_FONT, size=12),
            dropdown_font=ctk.CTkFont(family=UI_FONT, size=12),
            width=180,
            height=28,
        )
        self.excel_sheet_menu.grid(row=0, column=1, sticky="e")

        excel_out_row = ctk.CTkFrame(self.excel_card, fg_color="transparent")
        excel_out_row.grid(row=1, column=0, padx=16, pady=(4, 4), sticky="ew")

        self.excel_out_mode_var = ctk.StringVar(value="same_folder")
        self.rb_excel_same = ctk.CTkRadioButton(
            excel_out_row,
            text="原資料夾輸出 (.xlsx)",
            variable=self.excel_out_mode_var,
            value="same_folder",
            command=self._update_excel_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_excel_same.pack(side="left", padx=(0, 14))

        self.rb_excel_custom = ctk.CTkRadioButton(
            excel_out_row,
            text="指定輸出資料夾",
            variable=self.excel_out_mode_var,
            value="custom_folder",
            command=self._update_excel_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_excel_custom.pack(side="left")

        self.excel_detail_frame = ctk.CTkFrame(self.excel_card, fg_color="transparent")
        self.excel_detail_frame.grid(row=2, column=0, padx=16, pady=(4, 12), sticky="ew")
        self.excel_detail_frame.grid_columnconfigure(0, weight=1)

        self.excel_header_var = ctk.BooleanVar(value=True)
        self.excel_header_cb = ctk.CTkCheckBox(
            self.excel_detail_frame,
            text="自動套用標題列樣式與數值格式辨識",
            variable=self.excel_header_var,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )

        self.excel_custom_dir_entry = ctk.CTkEntry(
            self.excel_detail_frame,
            textvariable=self.custom_dir_var,
            placeholder_text="尚未選擇 Excel 輸出資料夾...",
            height=30,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.excel_browse_dir_btn = ctk.CTkButton(
            self.excel_detail_frame,
            text="瀏覽...",
            width=76,
            height=30,
            corner_radius=8,
            command=self._choose_output_dir,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self._update_excel_output_controls()

        # Right card D: PDF to PowerPoint (.pptx) conversion options
        self.ppt_card = ctk.CTkFrame(
            self.right_settings_container,
            corner_radius=12,
            fg_color=("#FFFFFF", "#181C24"),
        )
        self.ppt_card.grid_columnconfigure(0, weight=1)

        ppt_title_row = ctk.CTkFrame(self.ppt_card, fg_color="transparent")
        ppt_title_row.grid(row=0, column=0, padx=16, pady=(12, 4), sticky="ew")
        ppt_title_row.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            ppt_title_row,
            text="📽️ PowerPoint (.pptx) 轉換設定",
            font=ctk.CTkFont(family=UI_FONT, size=14, weight="bold"),
        ).grid(row=0, column=0, sticky="w")

        self.ppt_layout_var = ctk.StringVar(value="高保真原排版（100% 還原）")
        self.ppt_layout_menu = ctk.CTkOptionMenu(
            ppt_title_row,
            variable=self.ppt_layout_var,
            values=list(PPT_LAYOUT_LABELS.keys()),
            command=lambda _v: self._update_ppt_output_controls(),
            font=ctk.CTkFont(family=UI_FONT, size=12),
            dropdown_font=ctk.CTkFont(family=UI_FONT, size=12),
            width=210,
            height=28,
        )
        self.ppt_layout_menu.grid(row=0, column=1, sticky="e")

        ppt_out_row = ctk.CTkFrame(self.ppt_card, fg_color="transparent")
        ppt_out_row.grid(row=1, column=0, padx=16, pady=(4, 4), sticky="ew")

        self.ppt_out_mode_var = ctk.StringVar(value="same_folder")
        self.rb_ppt_same = ctk.CTkRadioButton(
            ppt_out_row,
            text="原資料夾輸出 (.pptx)",
            variable=self.ppt_out_mode_var,
            value="same_folder",
            command=self._update_ppt_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_ppt_same.pack(side="left", padx=(0, 12))

        self.rb_ppt_custom = ctk.CTkRadioButton(
            ppt_out_row,
            text="指定輸出資料夾",
            variable=self.ppt_out_mode_var,
            value="custom_folder",
            command=self._update_ppt_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_ppt_custom.pack(side="left", padx=(0, 12))

        self.ppt_ratio_var = ctk.StringVar(value="依原 PDF 比例")
        self.ppt_ratio_menu = ctk.CTkOptionMenu(
            ppt_out_row,
            variable=self.ppt_ratio_var,
            values=list(PPT_RATIO_LABELS.keys()),
            font=ctk.CTkFont(family=UI_FONT, size=11),
            dropdown_font=ctk.CTkFont(family=UI_FONT, size=11),
            width=126,
            height=26,
        )
        self.ppt_ratio_menu.pack(side="right")

        self.ppt_detail_frame = ctk.CTkFrame(self.ppt_card, fg_color="transparent")
        self.ppt_detail_frame.grid(row=2, column=0, padx=16, pady=(4, 12), sticky="ew")
        self.ppt_detail_frame.grid_columnconfigure(0, weight=1)

        self.ppt_mode_hint = ctk.CTkLabel(
            self.ppt_detail_frame,
            text="100% 像素級還原原始 PDF 版面、圖表、表格、中文字型與配色。",
            font=ctk.CTkFont(family=UI_FONT, size=11),
            text_color=("#64748B", "#94A3B8"),
            anchor="w",
        )
        self.ppt_include_images_var = ctk.BooleanVar(value=True)
        self.ppt_images_cb = ctk.CTkCheckBox(
            self.ppt_detail_frame,
            text="按原始座標建立可編輯文字框，並匯出內嵌圖片",
            variable=self.ppt_include_images_var,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )

        self.ppt_custom_dir_entry = ctk.CTkEntry(
            self.ppt_detail_frame,
            textvariable=self.custom_dir_var,
            placeholder_text="尚未選擇 PPT 輸出資料夾...",
            height=30,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.ppt_browse_dir_btn = ctk.CTkButton(
            self.ppt_detail_frame,
            text="瀏覽...",
            width=76,
            height=30,
            corner_radius=8,
            command=self._choose_output_dir,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self._update_ppt_output_controls()

        # ── 5. Bottom Progress & Execute Bar ────────────────────────
        footer = ctk.CTkFrame(self, corner_radius=12, fg_color=("#FFFFFF", "#181C24"))
        footer.grid(row=5, column=0, padx=20, pady=(0, 16), sticky="ew")
        footer.grid_columnconfigure(0, weight=1)

        prog_box = ctk.CTkFrame(footer, fg_color="transparent")
        prog_box.grid(row=0, column=0, padx=16, pady=12, sticky="ew")
        prog_box.grid_columnconfigure(0, weight=1)

        self.status_label = ctk.CTkLabel(
            prog_box,
            text="準備就緒",
            font=ctk.CTkFont(family=UI_FONT, size=12),
            anchor="w",
        )
        self.status_label.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        self.progress_bar = ctk.CTkProgressBar(prog_box, height=10, corner_radius=5)
        self.progress_bar.grid(row=1, column=0, sticky="ew")
        self.progress_bar.set(0)

        btn_box = ctk.CTkFrame(footer, fg_color="transparent")
        btn_box.grid(row=0, column=1, padx=(8, 16), pady=12, sticky="e")

        self.open_output_btn = ctk.CTkButton(
            btn_box,
            text="📂 開啟輸出位置",
            height=42,
            corner_radius=10,
            fg_color=("#E2E8F0", "#2A3140"),
            hover_color=("#CBD5E1", "#384154"),
            text_color=("#0F172A", "#F1F5F9"),
            font=ctk.CTkFont(family=UI_FONT, size=13),
            command=self._open_last_output,
            state="disabled",
        )
        self.open_output_btn.pack(side="left", padx=(0, 10))

        self.start_btn = ctk.CTkButton(
            btn_box,
            text="🔓 開始批次解鎖",
            width=168,
            height=42,
            corner_radius=10,
            font=ctk.CTkFont(family=UI_FONT, size=14, weight="bold"),
            command=self._on_primary_action,
        )
        self.start_btn.pack(side="left")

    # ── UI Helpers ──────────────────────────────────────────────────

    def _apply_primary_button_style(self, mode: str) -> None:
        if mode == MODE_TO_WORD:
            self.start_btn.configure(
                text="📝 開始批次轉 Word",
                fg_color=("#059669", "#047857"),
                hover_color=("#047857", "#065F46"),
            )
        elif mode == MODE_TO_EXCEL:
            self.start_btn.configure(
                text="📊 開始批次轉 Excel",
                fg_color=("#15803D", "#166534"),
                hover_color=("#166534", "#14532D"),
            )
        elif mode == MODE_TO_PPT:
            self.start_btn.configure(
                text="📽️ 開始批次轉 PPT",
                fg_color=("#D97706", "#B45309"),
                hover_color=("#B45309", "#92400E"),
            )
        else:
            self.start_btn.configure(
                text="🔓 開始批次解鎖",
                fg_color=("#2563EB", "#1F6AA5"),
                hover_color=("#1D4ED8", "#144870"),
            )

    def _on_app_mode_changed(self, selected_mode: str) -> None:
        for card in (self.out_card, self.word_card, self.excel_card, self.ppt_card):
            card.grid_forget()

        if selected_mode == MODE_TO_WORD:
            self.word_card.grid(row=0, column=0, sticky="nsew")
            self.pw_hint_label.configure(
                text="提示：若 PDF 設有密碼，填入後將自動解密並轉為 Word (.docx)；無密碼檔案留空即可。"
            )
        elif selected_mode == MODE_TO_EXCEL:
            self.excel_card.grid(row=0, column=0, sticky="nsew")
            self.pw_hint_label.configure(
                text="提示：會自動依 PDF 文字座標對齊欄位並辨識數字轉為 Excel (.xlsx)；加密檔填入密碼即可直轉。"
            )
        elif selected_mode == MODE_TO_PPT:
            self.ppt_card.grid(row=0, column=0, sticky="nsew")
            self.pw_hint_label.configure(
                text="提示：每頁 PDF 自動轉為可編輯 PowerPoint (.pptx) 投影片（含標題、內文與圖片）；加密檔填入密碼即可直轉。"
            )
        else:
            self.out_card.grid(row=0, column=0, sticky="nsew")
            self.pw_hint_label.configure(
                text="提示：僅有限制列印／複製（🛡️ 僅權限鎖定）的檔案不需密碼即可直接移除限制。"
            )

        if not self._is_running:
            self._apply_primary_button_style(selected_mode)
        self._refresh_summary()

    def _update_word_output_controls(self) -> None:
        for child in self.word_detail_frame.winfo_children():
            child.grid_forget()

        if self.word_out_mode_var.get() == "custom_folder":
            self.word_custom_dir_entry.grid(row=0, column=0, padx=(0, 8), sticky="ew")
            self.word_browse_dir_btn.grid(row=0, column=1, sticky="e")
        else:
            self.word_opts_row.grid(row=0, column=0, columnspan=2, sticky="w")

    def _update_excel_output_controls(self) -> None:
        for child in self.excel_detail_frame.winfo_children():
            child.grid_forget()

        if self.excel_out_mode_var.get() == "custom_folder":
            self.excel_custom_dir_entry.grid(row=0, column=0, padx=(0, 8), sticky="ew")
            self.excel_browse_dir_btn.grid(row=0, column=1, sticky="e")
        else:
            self.excel_header_cb.grid(row=0, column=0, columnspan=2, sticky="w")

    def _update_ppt_output_controls(self) -> None:
        for child in self.ppt_detail_frame.winfo_children():
            child.grid_forget()

        if self.ppt_out_mode_var.get() == "custom_folder":
            self.ppt_custom_dir_entry.grid(row=0, column=0, padx=(0, 8), sticky="ew")
            self.ppt_browse_dir_btn.grid(row=0, column=1, sticky="e")
        elif PPT_LAYOUT_LABELS.get(self.ppt_layout_var.get()) == PptLayoutMode.VISUAL_EXACT:
            self.ppt_mode_hint.grid(row=0, column=0, columnspan=2, sticky="w")
        else:
            self.ppt_images_cb.grid(row=0, column=0, columnspan=2, sticky="w")

    def _change_theme(self, choice: str) -> None:
        mapping = {"深色": "dark", "淺色": "light", "系統": "system"}
        ctk.set_appearance_mode(mapping.get(choice, "dark"))

    def _toggle_password_visibility(self) -> None:
        visible = self.show_pw_var.get()
        self.global_pw_entry.configure(show="" if visible else "•")
        for row in self.rows:
            row.set_password_visible(visible)

    def _update_output_controls(self) -> None:
        for child in self.output_detail_frame.winfo_children():
            child.grid_forget()

        mode = self.output_mode_var.get()
        if mode == "same_folder":
            self.suffix_label.grid(row=0, column=0, padx=(0, 6), sticky="w")
            self.suffix_entry.grid(row=0, column=1, padx=(0, 10), sticky="w")
            self.suffix_hint.grid(row=0, column=2, sticky="w")
        elif mode == "custom_folder":
            self.custom_dir_entry.grid(row=0, column=0, columnspan=2, padx=(0, 8), sticky="ew")
            self.browse_dir_btn.grid(row=0, column=2, sticky="e")
        else:
            self.overwrite_warn_label.grid(row=0, column=0, columnspan=3, sticky="ew")

    def _choose_output_dir(self) -> None:
        selected = filedialog.askdirectory(title="選擇解鎖後 PDF 的儲存資料夾")
        if selected:
            self.custom_dir_var.set(selected)

    def _set_busy(self, busy: bool) -> None:
        self._is_running = busy
        state = "disabled" if busy else "normal"
        for widget in (
            self.app_mode_switch,
            self.add_files_btn,
            self.add_folder_btn,
            self.recursive_cb,
            self.rescan_btn,
            self.clear_done_btn,
            self.clear_all_btn,
            self.select_all_cb,
            self.global_pw_entry,
            self.rb_same,
            self.rb_custom,
            self.rb_overwrite,
            self.suffix_entry,
            self.custom_dir_entry,
            self.browse_dir_btn,
            self.skip_unlocked_cb,
            self.word_engine_menu,
            self.rb_word_same,
            self.rb_word_custom,
            self.word_images_cb,
            self.word_breaks_cb,
            self.word_custom_dir_entry,
            self.word_browse_dir_btn,
            self.excel_sheet_menu,
            self.rb_excel_same,
            self.rb_excel_custom,
            self.excel_header_cb,
            self.excel_custom_dir_entry,
            self.excel_browse_dir_btn,
            self.ppt_layout_menu,
            self.ppt_ratio_menu,
            self.rb_ppt_same,
            self.rb_ppt_custom,
            self.ppt_images_cb,
            self.ppt_custom_dir_entry,
            self.ppt_browse_dir_btn,
        ):
            widget.configure(state=state)

        for row in self.rows:
            row.set_controls_enabled(not busy)

        if busy:
            self.start_btn.configure(
                text="⏹ 停止處理",
                fg_color=("#DC2626", "#B91C1C"),
                hover_color=("#B91C1C", "#991B1B"),
            )
        else:
            self._apply_primary_button_style(self.app_mode_switch.get())

    # ── Queue Management ────────────────────────────────────────────

    def _add_files(self) -> None:
        file_paths = filedialog.askopenfilenames(
            title="選擇要移除密碼的 PDF 檔案",
            filetypes=[("PDF 檔案", "*.pdf"), ("所有檔案", "*.*")],
        )
        if not file_paths:
            return
        self._enqueue_paths([Path(p) for p in file_paths])

    def _add_folder(self) -> None:
        folder = filedialog.askdirectory(title="選擇包含 PDF 檔案的資料夾")
        if not folder:
            return
        pdfs = discover_pdfs_in_folder(folder, recursive=self.recursive_var.get())
        if not pdfs:
            messagebox.showinfo("找不到 PDF", f"在所選資料夾中找不到任何 .pdf 檔案：\n{folder}")
            return
        self._enqueue_paths(pdfs)

    def _handle_dropped_paths(self, dropped_paths: list[Path]) -> None:
        if self._is_running:
            self.status_label.configure(text="目前正在批次解鎖中，請待完成後再拖放檔案")
            return

        pdfs, ignored = expand_input_paths(dropped_paths, recursive=self.recursive_var.get())
        if not pdfs:
            self.status_label.configure(
                text=f"拖放的項目中找不到 PDF 檔案（已略過 {ignored} 個非 PDF 項目）"
            )
            return

        before_count = len(self.rows)
        self._enqueue_paths(pdfs)
        added = len(self.rows) - before_count
        if ignored > 0:
            self.status_label.configure(
                text=f"已透過拖放加入 {added} 個 PDF 檔案（已略過 {ignored} 個非 PDF 項目）"
            )

    def _enqueue_paths(self, paths: list[Path]) -> None:
        new_paths: list[Path] = []
        for path in paths:
            try:
                resolved = path.resolve()
            except OSError:
                resolved = path
            if resolved not in self._path_index:
                self._path_index.add(resolved)
                new_paths.append(resolved)

        if not new_paths:
            self.status_label.configure(text="所選檔案皆已在清單中")
            return

        if self.empty_placeholder.winfo_ismapped():
            self.empty_placeholder.grid_forget()

        self.status_label.configure(text=f"正在檢查 {len(new_paths)} 個 PDF 檔案...")
        self.update_idletasks()

        show_pw = self.show_pw_var.get()
        for path in new_paths:
            inspection = inspect_pdf(path)
            row = FileQueueRow(
                self.scroll_frame,
                inspection=inspection,
                show_password=show_pw,
                on_remove=self._remove_row,
                on_toggle=self._refresh_summary,
            )
            row.grid(row=len(self.rows), column=0, padx=6, pady=4, sticky="ew")
            self.rows.append(row)

        self.progress_bar.set(0)
        self._refresh_summary()

    def _remove_row(self, row: FileQueueRow) -> None:
        if self._is_running:
            return
        if row in self.rows:
            self.rows.remove(row)
        self._path_index.discard(row.source_path)
        row.destroy()
        self._repack_rows()
        self._refresh_summary()

    def _repack_rows(self) -> None:
        for idx, row in enumerate(self.rows):
            row.grid_configure(row=idx, column=0, padx=6, pady=4, sticky="ew")
        if not self.rows:
            self.empty_placeholder.grid(row=0, column=0, padx=16, pady=42, sticky="ew")

    def _clear_completed(self) -> None:
        if self._is_running:
            return
        to_remove = [
            r
            for r in self.rows
            if r.last_status
            in (UnlockStatus.SUCCESS, UnlockStatus.ALREADY_UNLOCKED, ConvertStatus.SUCCESS)
        ]
        for row in to_remove:
            self.rows.remove(row)
            self._path_index.discard(row.source_path)
            row.destroy()
        self._repack_rows()
        self._refresh_summary()

    def _clear_all(self) -> None:
        if self._is_running or not self.rows:
            return
        for row in self.rows:
            row.destroy()
        self.rows.clear()
        self._path_index.clear()
        self.progress_bar.set(0)
        self._repack_rows()
        self._refresh_summary()

    def _rescan_all(self) -> None:
        if self._is_running or not self.rows:
            return
        for row in self.rows:
            inspection = inspect_pdf(row.source_path)
            row.apply_inspection(inspection)
        self.progress_bar.set(0)
        self._refresh_summary()

    def _toggle_select_all(self) -> None:
        checked = self.select_all_var.get()
        for row in self.rows:
            if row.inspection.state != PdfLockState.INVALID:
                row.selected_var.set(checked)
        self._refresh_summary()

    def _refresh_summary(self) -> None:
        total = len(self.rows)
        if total == 0:
            self.status_label.configure(text="準備就緒：請加入 PDF 檔案以開始批次解鎖")
            return

        selected_rows = [r for r in self.rows if r.selected_var.get()]
        user_locked = sum(1 for r in selected_rows if r.inspection.state == PdfLockState.USER_LOCKED)
        owner_locked = sum(1 for r in selected_rows if r.inspection.state == PdfLockState.OWNER_LOCKED)
        unlocked = sum(1 for r in selected_rows if r.inspection.state == PdfLockState.UNLOCKED)

        self.status_label.configure(
            text=(
                f"清單共 {total} 個檔案｜已勾選 {len(selected_rows)} 個"
                f"（🔒 {user_locked} 個需密碼、🛡️ {owner_locked} 個權限鎖定、🔓 {unlocked} 個無密碼）"
            )
        )

    # ── Batch Execution ─────────────────────────────────────────────

    def _on_primary_action(self) -> None:
        if self._is_running:
            self._cancel_event.set()
            self.status_label.configure(text="正在停止剩餘作業...")
            return
        mode = self.app_mode_switch.get()
        if mode == MODE_TO_WORD:
            self._start_convert_office(MODE_TO_WORD)
        elif mode == MODE_TO_EXCEL:
            self._start_convert_office(MODE_TO_EXCEL)
        elif mode == MODE_TO_PPT:
            self._start_convert_office(MODE_TO_PPT)
        else:
            self._start_unlock()

    def _start_unlock(self) -> None:
        if self._is_running:
            return

        selected_rows = [r for r in self.rows if r.selected_var.get()]
        if not selected_rows:
            messagebox.showinfo("尚未選擇檔案", "請先加入並勾選至少一個 PDF 檔案。")
            return

        mode = self.output_mode_var.get()
        overwrite = mode == "overwrite"
        output_dir: Path | None = None
        suffix = self.suffix_var.get().strip()

        if mode == "custom_folder":
            raw_dir = self.custom_dir_var.get().strip()
            if not raw_dir:
                messagebox.showwarning("請選擇輸出資料夾", "您選擇了「指定輸出資料夾」，請先瀏覽並指定目標資料夾。")
                return
            output_dir = Path(raw_dir)
            suffix = ""  # Clean original filenames when saving to a separate output folder
        elif mode == "same_folder":
            if not suffix:
                suffix = "_unlocked"
                self.suffix_var.set(suffix)
        elif overwrite:
            confirm = messagebox.askyesno(
                "確認覆寫原檔案",
                f"您選擇了「直接覆寫原檔」，將會直接覆蓋這 {len(selected_rows)} 個 PDF 原檔案。\n\n確定要繼續嗎？",
                icon="warning",
            )
            if not confirm:
                return

        global_pw = self.global_pw_var.get()
        skip_unlocked = self.skip_unlocked_var.get()

        # Warn early if user-locked files have neither global nor per-file password
        missing_pw_count = sum(
            1
            for r in selected_rows
            if r.inspection.state == PdfLockState.USER_LOCKED
            and not global_pw
            and not r.password_var.get()
        )
        if missing_pw_count > 0:
            proceed = messagebox.askyesno(
                "尚未輸入開啟密碼",
                f"有 {missing_pw_count} 個檔案需要開啟密碼，但您尚未填寫共用密碼或個別密碼。\n\n"
                "仍要繼續處理其他檔案嗎？（缺少密碼的檔案會標示為「請輸入密碼」）",
            )
            if not proceed:
                return

        tasks = [
            UnlockTask(source_path=r.source_path, password=r.password_var.get())
            for r in selected_rows
        ]
        row_by_path = {r.source_path: r for r in selected_rows}

        self._cancel_event.clear()
        self._set_busy(True)
        self.progress_bar.set(0)
        self.status_label.configure(text=f"開始批次處理 0 / {len(tasks)} ...")

        for row in selected_rows:
            row.set_processing()

        self._worker_queue = queue.Queue()
        self._worker_row_map = row_by_path
        self._worker_output_dir = output_dir
        self._worker_mode = MODE_UNLOCK

        def on_progress(index: int, total: int, result: UnlockResult) -> None:
            self._worker_queue.put(("progress", index, total, result))

        def worker() -> None:
            results = unlock_batch(
                tasks=tasks,
                global_password=global_pw,
                output_dir=output_dir,
                suffix=suffix,
                overwrite=overwrite,
                skip_already_unlocked=skip_unlocked,
                on_progress=on_progress,
                cancel_event=self._cancel_event,
            )
            self._worker_queue.put(("done", results))

        threading.Thread(target=worker, daemon=True).start()
        self.after(50, self._poll_worker_queue)

    def _start_convert_office(self, target_mode: str) -> None:
        if self._is_running:
            return

        selected_rows = [r for r in self.rows if r.selected_var.get()]
        if not selected_rows:
            messagebox.showinfo("尚未選擇檔案", "請先加入並勾選至少一個 PDF 檔案。")
            return

        mode_meta = {
            MODE_TO_WORD: ("Word", ".docx", self.word_out_mode_var.get()),
            MODE_TO_EXCEL: ("Excel", ".xlsx", self.excel_out_mode_var.get()),
            MODE_TO_PPT: ("PowerPoint", ".pptx", self.ppt_out_mode_var.get()),
        }
        format_name, ext_label, out_mode = mode_meta[target_mode]

        output_dir: Path | None = None
        if out_mode == "custom_folder":
            raw_dir = self.custom_dir_var.get().strip()
            if not raw_dir:
                messagebox.showwarning(
                    "請選擇輸出資料夾",
                    f"您選擇了「指定輸出資料夾」，請先瀏覽並指定 {format_name} 檔案的儲存位置。",
                )
                return
            output_dir = Path(raw_dir)

        global_pw = self.global_pw_var.get()
        missing_pw_count = sum(
            1
            for r in selected_rows
            if r.inspection.state == PdfLockState.USER_LOCKED
            and not global_pw
            and not r.password_var.get()
        )
        if missing_pw_count > 0:
            proceed = messagebox.askyesno(
                "尚未輸入開啟密碼",
                f"有 {missing_pw_count} 個加密 PDF 需要開啟密碼才能轉換為 {format_name}，但您尚未填寫密碼。\n\n"
                "仍要繼續轉換其他檔案嗎？",
            )
            if not proceed:
                return

        tasks = [
            ConvertTask(source_path=r.source_path, password=r.password_var.get())
            for r in selected_rows
        ]
        row_by_path = {r.source_path: r for r in selected_rows}

        # Snapshot UI options before entering worker thread
        word_engine = WORD_ENGINE_LABELS.get(self.word_engine_var.get(), ConvertEngine.AUTO)
        word_images = self.word_include_images_var.get()
        word_breaks = self.word_page_breaks_var.get()
        excel_mode = EXCEL_SHEET_LABELS.get(self.excel_sheet_var.get(), ExcelSheetMode.PER_PAGE)
        excel_header = self.excel_header_var.get()
        ppt_layout = PPT_LAYOUT_LABELS.get(self.ppt_layout_var.get(), PptLayoutMode.VISUAL_EXACT)
        ppt_ratio = PPT_RATIO_LABELS.get(self.ppt_ratio_var.get(), SlideAspectRatio.AUTO)
        ppt_images = self.ppt_include_images_var.get()

        self._cancel_event.clear()
        self._set_busy(True)
        self.progress_bar.set(0)
        self.status_label.configure(text=f"開始批次轉 {format_name} 0 / {len(tasks)} ...")

        for row in selected_rows:
            row.set_processing(f"正在轉換為 {format_name} ({ext_label})...")

        self._worker_queue = queue.Queue()
        self._worker_row_map = row_by_path
        self._worker_output_dir = output_dir
        self._worker_mode = target_mode

        def on_progress(index: int, total: int, result: ConvertResult) -> None:
            self._worker_queue.put(("progress", index, total, result))

        def worker() -> None:
            if target_mode == MODE_TO_WORD:
                results = convert_batch_to_word(
                    tasks=tasks,
                    global_password=global_pw,
                    output_dir=output_dir,
                    engine=word_engine,
                    include_images=word_images,
                    preserve_page_breaks=word_breaks,
                    on_progress=on_progress,
                    cancel_event=self._cancel_event,
                )
            elif target_mode == MODE_TO_EXCEL:
                results = convert_batch_to_excel(
                    tasks=tasks,
                    global_password=global_pw,
                    output_dir=output_dir,
                    sheet_mode=excel_mode,
                    highlight_header=excel_header,
                    on_progress=on_progress,
                    cancel_event=self._cancel_event,
                )
            else:
                results = convert_batch_to_ppt(
                    tasks=tasks,
                    global_password=global_pw,
                    output_dir=output_dir,
                    aspect_ratio=ppt_ratio,
                    layout_mode=ppt_layout,
                    include_images=ppt_images,
                    on_progress=on_progress,
                    cancel_event=self._cancel_event,
                )
            self._worker_queue.put(("done", results))

        threading.Thread(target=worker, daemon=True).start()
        self.after(50, self._poll_worker_queue)

    def _poll_worker_queue(self) -> None:
        finished_results = None
        while True:
            try:
                event = self._worker_queue.get_nowait()
            except queue.Empty:
                break

            kind = event[0]
            if kind == "progress":
                _, index, total, result = event
                row = self._worker_row_map.get(result.source_path)
                if row is not None:
                    if isinstance(result, ConvertResult):
                        row.apply_convert_result(result)
                    else:
                        row.apply_result(result)
                if result.output_path is not None:
                    self._last_output_path = result.output_path
                    self.open_output_btn.configure(state="normal")
                self.progress_bar.set(index / max(1, total))
                self.status_label.configure(
                    text=f"正在處理 {index} / {total}：{result.source_path.name}（{result.message}）"
                )
            elif kind == "done":
                finished_results = event[1]

        if finished_results is not None:
            if self._worker_mode in (MODE_TO_WORD, MODE_TO_EXCEL, MODE_TO_PPT):
                self._on_convert_finished(finished_results, self._worker_output_dir, self._worker_mode)
            else:
                self._on_batch_finished(finished_results, self._worker_output_dir)
        elif self._is_running:
            self.after(50, self._poll_worker_queue)

    def _on_convert_finished(
        self,
        results: list[ConvertResult],
        output_dir: Path | None,
        target_mode: str = MODE_TO_WORD,
    ) -> None:
        self._set_busy(False)

        labels = {
            MODE_TO_WORD: ("Word", ".docx"),
            MODE_TO_EXCEL: ("Excel", ".xlsx"),
            MODE_TO_PPT: ("PowerPoint", ".pptx"),
        }
        format_name, ext_label = labels.get(target_mode, ("Office", ""))

        succeeded = sum(1 for r in results if r.status == ConvertStatus.SUCCESS)
        wrong_pw = sum(
            1
            for r in results
            if r.status in (ConvertStatus.WRONG_PASSWORD, ConvertStatus.NEEDS_PASSWORD)
        )
        failed = sum(1 for r in results if r.status == ConvertStatus.ERROR)
        cancelled = sum(1 for r in results if r.status == ConvertStatus.CANCELLED)

        if output_dir and output_dir.exists() and succeeded > 0:
            self._last_output_path = output_dir
            self.open_output_btn.configure(state="normal")

        summary_parts = [f"✅ 成功轉換 {succeeded} 個 {format_name} 檔"]
        if wrong_pw:
            summary_parts.append(f"🔑 密碼問題 {wrong_pw}")
        if failed:
            summary_parts.append(f"❌ 失敗 {failed}")
        if cancelled:
            summary_parts.append(f"⏹ 取消 {cancelled}")

        summary_text = f"批次轉 {format_name} 完成：" + "  ｜  ".join(summary_parts)
        self.status_label.configure(text=summary_text)

        if wrong_pw > 0 or failed > 0:
            messagebox.showwarning(
                f"批次轉 {format_name} 完成（部分未成功）",
                f"{summary_text}\n\n請檢查清單中標示為紅／橘色的項目。",
            )
        elif succeeded > 0:
            messagebox.showinfo(
                f"批次轉 {format_name} 完成",
                f"{summary_text}\n\n可點擊「📂 開啟輸出位置」查看產出的 {ext_label} 檔案。",
            )

    def _on_batch_finished(
        self,
        results: list[UnlockResult],
        output_dir: Path | None,
    ) -> None:
        self._set_busy(False)

        succeeded = sum(1 for r in results if r.status == UnlockStatus.SUCCESS)
        skipped = sum(1 for r in results if r.status == UnlockStatus.ALREADY_UNLOCKED)
        wrong_pw = sum(
            1
            for r in results
            if r.status in (UnlockStatus.WRONG_PASSWORD, UnlockStatus.NEEDS_PASSWORD)
        )
        failed = sum(1 for r in results if r.status == UnlockStatus.ERROR)
        cancelled = sum(1 for r in results if r.status == UnlockStatus.CANCELLED)

        if output_dir and output_dir.exists() and succeeded > 0:
            self._last_output_path = output_dir
            self.open_output_btn.configure(state="normal")

        summary_parts = [f"✅ 成功 {succeeded}"]
        if skipped:
            summary_parts.append(f"⏭️ 略過 {skipped}")
        if wrong_pw:
            summary_parts.append(f"🔑 密碼問題 {wrong_pw}")
        if failed:
            summary_parts.append(f"❌ 失敗 {failed}")
        if cancelled:
            summary_parts.append(f"⏹ 取消 {cancelled}")

        summary_text = "批次處理完成：" + "  ｜  ".join(summary_parts)
        self.status_label.configure(text=summary_text)

        if wrong_pw > 0 or failed > 0:
            messagebox.showwarning(
                "批次處理完成（部分未成功）",
                f"{summary_text}\n\n請檢查清單中標示為紅／橘色的項目，修正個別密碼後可再次點擊「開始批次解鎖」。",
            )
        elif succeeded > 0:
            messagebox.showinfo("批次解鎖完成", f"{summary_text}\n\n可點擊「📂 開啟輸出位置」查看解鎖後的 PDF 檔案。")

    def _open_last_output(self) -> None:
        if self._last_output_path and self._last_output_path.exists():
            open_in_file_explorer(self._last_output_path)
            return
        mode = self.output_mode_var.get()
        if mode == "custom_folder" and self.custom_dir_var.get().strip():
            open_in_file_explorer(Path(self.custom_dir_var.get().strip()))

    def _on_close(self) -> None:
        if self._is_running:
            if not messagebox.askyesno("正在處理中", "目前仍在進行批次解鎖，確定要中止並關閉程式嗎？"):
                return
            self._cancel_event.set()
        if self._drop_target is not None:
            self._drop_target.uninstall()
        self.destroy()


def run_gui(initial_paths: list[Path] | None = None) -> None:
    """Launch the PDF Unlocker desktop GUI."""
    app = PdfUnlockerApp(initial_paths=initial_paths)
    app.mainloop()
