"""Modern CustomTkinter desktop GUI for batch PDF unlocking and Office conversions."""

from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
from pathlib import Path
from tkinter import filedialog, messagebox
from typing import Callable

import customtkinter as ctk

from pdf_unlocker import __version__
from pdf_unlocker.donation import (
    SUGGESTED_AMOUNTS_USD,
    build_paypal_url,
    open_paypal_donation,
)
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
from pdf_unlocker.i18n import SUPPORTED_LANGUAGES, Translator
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

# Language-independent internal mode identifiers
MODE_UNLOCK = "unlock"
MODE_TO_WORD = "to_word"
MODE_TO_EXCEL = "to_excel"
MODE_TO_PPT = "to_ppt"

MODE_ORDER: tuple[str, ...] = (MODE_UNLOCK, MODE_TO_WORD, MODE_TO_EXCEL, MODE_TO_PPT)
MODE_TR_KEYS: dict[str, str] = {
    MODE_UNLOCK: "mode_unlock",
    MODE_TO_WORD: "mode_to_word",
    MODE_TO_EXCEL: "mode_to_excel",
    MODE_TO_PPT: "mode_to_ppt",
}

THEME_ORDER: tuple[str, ...] = ("dark", "light", "system")
THEME_TR_KEYS: dict[str, str] = {
    "dark": "theme_dark",
    "light": "theme_light",
    "system": "theme_system",
}

WORD_ENGINE_ORDER: tuple[ConvertEngine, ...] = (
    ConvertEngine.AUTO,
    ConvertEngine.MSWORD,
    ConvertEngine.BUILTIN,
)
WORD_ENGINE_TR_KEYS: dict[ConvertEngine, str] = {
    ConvertEngine.AUTO: "word_engine_auto",
    ConvertEngine.MSWORD: "word_engine_msword",
    ConvertEngine.BUILTIN: "word_engine_builtin",
}

EXCEL_SHEET_ORDER: tuple[ExcelSheetMode, ...] = (
    ExcelSheetMode.PER_PAGE,
    ExcelSheetMode.SINGLE_SHEET,
)
EXCEL_SHEET_TR_KEYS: dict[ExcelSheetMode, str] = {
    ExcelSheetMode.PER_PAGE: "excel_sheet_per_page",
    ExcelSheetMode.SINGLE_SHEET: "excel_sheet_single",
}

PPT_LAYOUT_ORDER: tuple[PptLayoutMode, ...] = (
    PptLayoutMode.VISUAL_EXACT,
    PptLayoutMode.EDITABLE_POSITIONED,
)
PPT_LAYOUT_TR_KEYS: dict[PptLayoutMode, str] = {
    PptLayoutMode.VISUAL_EXACT: "ppt_layout_visual",
    PptLayoutMode.EDITABLE_POSITIONED: "ppt_layout_editable",
}

PPT_RATIO_ORDER: tuple[SlideAspectRatio, ...] = (
    SlideAspectRatio.AUTO,
    SlideAspectRatio.WIDESCREEN_16_9,
    SlideAspectRatio.STANDARD_4_3,
)
PPT_RATIO_TR_KEYS: dict[SlideAspectRatio, str] = {
    SlideAspectRatio.AUTO: "ppt_ratio_auto",
    SlideAspectRatio.WIDESCREEN_16_9: "ppt_ratio_16_9",
    SlideAspectRatio.STANDARD_4_3: "ppt_ratio_4_3",
}

# Badge visual palette: style_key -> (tr_key, fg_color(light, dark), text_color(light, dark))
BADGE_STYLES: dict[str, tuple[str, tuple[str, str], tuple[str, str]]] = {
    "unlocked": ("badge_unlocked", ("#E5E7EB", "#2B303A"), ("#374151", "#CBD5E1")),
    "owner_locked": ("badge_owner_locked", ("#FEF3C7", "#423315"), ("#92400E", "#FCD34D")),
    "user_locked": ("badge_user_locked", ("#DBEAFE", "#172E4D"), ("#1E40AF", "#93C5FD")),
    "invalid": ("badge_invalid", ("#FEE2E2", "#471D22"), ("#991B1B", "#FCA5A5")),
    "processing": ("badge_processing", ("#E0E7FF", "#232952"), ("#3730A3", "#A5B4FC")),
    "success": ("badge_success", ("#DCFCE7", "#143B27"), ("#166534", "#86EFAC")),
    "converted": ("badge_converted", ("#DCFCE7", "#143B27"), ("#166534", "#86EFAC")),
    "already_unlocked": ("badge_already_unlocked", ("#F3F4F6", "#2B303A"), ("#4B5563", "#9CA3AF")),
    "wrong_password": ("badge_wrong_password", ("#FEE2E2", "#471D22"), ("#991B1B", "#FCA5A5")),
    "needs_password": ("badge_needs_password", ("#FFEDD5", "#4A2B13"), ("#9A3412", "#FDBA74")),
    "error": ("badge_error", ("#FEE2E2", "#471D22"), ("#991B1B", "#FCA5A5")),
    "cancelled": ("badge_cancelled", ("#F3F4F6", "#2B303A"), ("#6B7280", "#9CA3AF")),
}


def open_in_file_explorer(target_path: Path, translator: Translator | None = None) -> None:
    """Open Windows Explorer and select a file, or open a directory."""
    try:
        resolved = target_path.resolve()
        if sys.platform == "win32":
            if resolved.is_file():
                # Pass "/select," and path as separate args so spaces/Unicode/OneDrive paths work reliably
                subprocess.Popen(["explorer.exe", "/select,", str(resolved)])
            elif resolved.is_dir():
                os.startfile(str(resolved))
            elif resolved.parent.exists():
                os.startfile(str(resolved.parent))
        elif sys.platform == "darwin":
            subprocess.Popen(["open", "-R", str(resolved)])
        else:
            folder = resolved.parent if resolved.is_file() else resolved
            subprocess.Popen(["xdg-open", str(folder)])
    except Exception as exc:  # noqa: BLE001
        t = translator or Translator()
        messagebox.showerror(
            t.tr("dlg_open_folder_err_title"),
            t.tr("dlg_open_folder_err_body", error=exc),
        )


def _localize_unlock_message(t: Translator, result: UnlockResult) -> str:
    if result.status == UnlockStatus.SUCCESS:
        return t.tr("msg_unlock_success", pages=result.pages_written)
    if result.status == UnlockStatus.ALREADY_UNLOCKED:
        return t.tr("msg_unlock_already")
    if result.status == UnlockStatus.WRONG_PASSWORD:
        return t.tr("msg_unlock_wrong_pw")
    if result.status == UnlockStatus.NEEDS_PASSWORD:
        return t.tr("msg_unlock_needs_pw")
    if result.status == UnlockStatus.CANCELLED:
        return t.tr("msg_unlock_cancelled")
    return result.message


def _localize_convert_message(t: Translator, result: ConvertResult, target_mode: str) -> str:
    if result.status == ConvertStatus.SUCCESS:
        if target_mode == MODE_TO_WORD:
            key = "msg_convert_word_msword" if result.engine_used == "msword" else "msg_convert_word_builtin"
            return t.tr(key, pages=result.pages_converted)
        if target_mode == MODE_TO_EXCEL:
            return t.tr("msg_convert_excel", pages=result.pages_converted)
        key = (
            "msg_convert_ppt_visual"
            if result.engine_used == "winrt_visual_pptx"
            else "msg_convert_ppt_editable"
        )
        return t.tr(key, pages=result.pages_converted)
    if result.status == ConvertStatus.WRONG_PASSWORD:
        return t.tr("msg_convert_wrong_pw")
    if result.status == ConvertStatus.NEEDS_PASSWORD:
        return t.tr("msg_convert_needs_pw")
    if result.status == ConvertStatus.CANCELLED:
        return t.tr("msg_convert_cancelled")
    return result.message


class FileQueueRow(ctk.CTkFrame):
    """A single PDF entry row in the batch queue."""

    def __init__(
        self,
        master: ctk.CTkBaseClass,
        inspection: PdfInspection,
        translator: Translator,
        show_password: bool,
        on_remove: Callable[[FileQueueRow], None],
        on_toggle: Callable[[], None],
    ) -> None:
        super().__init__(
            master,
            corner_radius=10,
            fg_color=("#F8FAFC", "#1F242D"),
            border_width=1,
            border_color=("#E2E8F0", "#2E3543"),
        )
        self._t = translator
        self.inspection = inspection
        self.source_path = inspection.path
        self.output_path: Path | None = None
        self.last_status: UnlockStatus | ConvertStatus | None = None
        self._last_result: UnlockResult | ConvertResult | None = None
        self._last_mode: str = MODE_UNLOCK
        self._badge_key: str = inspection.state.value
        self._processing_msg_key: tuple[str, dict] | None = None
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
            text="",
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
            width=128,
        )
        self.badge_label.pack(padx=8, pady=4)

        # 4. Per-file password entry
        self.password_var = ctk.StringVar(value="")
        self.password_entry = ctk.CTkEntry(
            self,
            textvariable=self.password_var,
            placeholder_text=self._t.tr("row_pw_global"),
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
            parts.append(self._t.tr("row_pages", count=self.inspection.page_count))
        parts.append(parent_str)
        base = "  •  ".join(parts)
        if extra_message:
            return f"{extra_message}  ｜  {base}"
        if self.inspection.error:
            return f"{self.inspection.error}  ｜  {base}"
        return base

    def _set_badge(self, style_key: str) -> None:
        self._badge_key = style_key
        tr_key, fg_color, text_color = BADGE_STYLES[style_key]
        self.badge_frame.configure(fg_color=fg_color)
        self.badge_label.configure(text=self._t.tr(tr_key), text_color=text_color)

    def _refresh_password_placeholder(self) -> None:
        prev_state = self.password_entry.cget("state")
        if self.inspection.state == PdfLockState.USER_LOCKED:
            ph = self._t.tr("row_pw_global")
            target_state = "normal" if prev_state != "disabled" else "disabled"
        elif self.inspection.state == PdfLockState.OWNER_LOCKED:
            ph = self._t.tr("row_pw_optional")
            target_state = "normal" if prev_state != "disabled" else "disabled"
        else:
            ph = self._t.tr("row_pw_none")
            target_state = "disabled"
        self.password_entry.configure(state="normal", placeholder_text=ph)
        self.password_entry.configure(state=target_state)

    def apply_inspection(self, inspection: PdfInspection) -> None:
        self.inspection = inspection
        self.last_status = None
        self._last_result = None
        self._processing_msg_key = None
        self.output_path = None
        self._set_badge(inspection.state.value)
        self.detail_label.configure(text=self._build_detail_text())

        if inspection.state == PdfLockState.USER_LOCKED:
            self.password_entry.configure(state="normal", placeholder_text=self._t.tr("row_pw_global"))
        elif inspection.state == PdfLockState.OWNER_LOCKED:
            self.password_entry.configure(state="normal", placeholder_text=self._t.tr("row_pw_optional"))
        else:
            self.password_entry.configure(state="disabled", placeholder_text=self._t.tr("row_pw_none"))

    def set_processing(self, msg_key: str = "row_processing_unlock", **kwargs) -> None:
        self._last_result = None
        self._processing_msg_key = (msg_key, kwargs)
        self._set_badge("processing")
        self.detail_label.configure(text=self._build_detail_text(self._t.tr(msg_key, **kwargs)))

    def apply_result(self, result: UnlockResult) -> None:
        self.last_status = result.status
        self._last_result = result
        self._last_mode = MODE_UNLOCK
        self._processing_msg_key = None
        self.output_path = result.output_path
        self._set_badge(result.status.value)
        extra = _localize_unlock_message(self._t, result)
        if result.output_path is not None:
            extra = f"{extra} → {result.output_path.name}"
        self.detail_label.configure(text=self._build_detail_text(extra))

    def apply_convert_result(self, result: ConvertResult, target_mode: str = MODE_TO_WORD) -> None:
        self.last_status = result.status
        self._last_result = result
        self._last_mode = target_mode
        self._processing_msg_key = None
        self.output_path = result.output_path
        style_key = "converted" if result.status == ConvertStatus.SUCCESS else result.status.value
        self._set_badge(style_key)
        extra = _localize_convert_message(self._t, result, target_mode)
        if result.output_path is not None:
            extra = f"{extra} → {result.output_path.name}"
        self.detail_label.configure(text=self._build_detail_text(extra))

    def refresh_language(self) -> None:
        """Re-render all localized labels on this row after a language switch."""
        self._set_badge(self._badge_key)
        self._refresh_password_placeholder()
        if isinstance(self._last_result, ConvertResult):
            extra = _localize_convert_message(self._t, self._last_result, self._last_mode)
            if self._last_result.output_path is not None:
                extra = f"{extra} → {self._last_result.output_path.name}"
            self.detail_label.configure(text=self._build_detail_text(extra))
        elif isinstance(self._last_result, UnlockResult):
            extra = _localize_unlock_message(self._t, self._last_result)
            if self._last_result.output_path is not None:
                extra = f"{extra} → {self._last_result.output_path.name}"
            self.detail_label.configure(text=self._build_detail_text(extra))
        elif self._processing_msg_key is not None:
            key, kwargs = self._processing_msg_key
            self.detail_label.configure(text=self._build_detail_text(self._t.tr(key, **kwargs)))
        else:
            self.detail_label.configure(text=self._build_detail_text())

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
        open_in_file_explorer(target, self._t)


class SupportDialog(ctk.CTkToplevel):
    """Voluntary PayPal sponsorship dialog with preset amounts and link copy."""

    _AMOUNT_TR_KEYS: dict[int | None, str] = {
        3: "support_amt_3",
        5: "support_amt_5",
        10: "support_amt_10",
        None: "support_amt_custom",
    }

    def __init__(self, master: PdfUnlockerApp, translator: Translator) -> None:
        super().__init__(master)
        self._t = translator
        self._selected_amount: int | None = 5
        self._amount_buttons: dict[int | None, ctk.CTkButton] = {}

        self.title(self._t.tr("support_title"))
        self.resizable(False, False)
        self.transient(master)

        width, height = 520, 420
        self.geometry(f"{width}x{height}")
        self._center_over_master(master, width, height)

        self._build_ui()
        self._select_amount(5)
        self.after(50, self._focus_dialog)

    def _center_over_master(self, master: ctk.CTk, width: int, height: int) -> None:
        try:
            master.update_idletasks()
            mx = master.winfo_rootx()
            my = master.winfo_rooty()
            mw = master.winfo_width()
            mh = master.winfo_height()
            pos_x = max(0, mx + (mw - width) // 2)
            pos_y = max(0, my + (mh - height) // 2)
            self.geometry(f"{width}x{height}+{pos_x}+{pos_y}")
        except Exception:  # noqa: BLE001
            pass

    def _focus_dialog(self) -> None:
        try:
            self.lift()
            self.focus_force()
        except Exception:  # noqa: BLE001
            pass

    def _build_ui(self) -> None:
        card = ctk.CTkFrame(self, corner_radius=14, fg_color=("#FFFFFF", "#181C24"))
        card.pack(fill="both", expand=True, padx=18, pady=18)
        card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            card,
            text=self._t.tr("support_heading"),
            font=ctk.CTkFont(family=UI_FONT, size=18, weight="bold"),
            anchor="w",
        ).grid(row=0, column=0, padx=20, pady=(18, 8), sticky="ew")

        ctk.CTkLabel(
            card,
            text=self._t.tr("support_body"),
            font=ctk.CTkFont(family=UI_FONT, size=12),
            text_color=("#475569", "#CBD5E1"),
            anchor="w",
            justify="left",
            wraplength=440,
        ).grid(row=1, column=0, padx=20, pady=(0, 14), sticky="ew")

        ctk.CTkLabel(
            card,
            text=self._t.tr("support_amount_label"),
            font=ctk.CTkFont(family=UI_FONT, size=12, weight="bold"),
            anchor="w",
        ).grid(row=2, column=0, padx=20, pady=(0, 8), sticky="ew")

        amt_grid = ctk.CTkFrame(card, fg_color="transparent")
        amt_grid.grid(row=3, column=0, padx=20, pady=(0, 12), sticky="ew")
        for col in range(2):
            amt_grid.grid_columnconfigure(col, weight=1)

        for idx, amt in enumerate(SUGGESTED_AMOUNTS_USD):
            tr_key = self._AMOUNT_TR_KEYS[amt]
            btn = ctk.CTkButton(
                amt_grid,
                text=self._t.tr(tr_key),
                height=36,
                corner_radius=9,
                border_width=1,
                font=ctk.CTkFont(family=UI_FONT, size=12, weight="bold"),
                command=lambda a=amt: self._select_amount(a),
            )
            btn.grid(
                row=idx // 2,
                column=idx % 2,
                padx=(0 if idx % 2 == 0 else 6, 6 if idx % 2 == 0 else 0),
                pady=4,
                sticky="ew",
            )
            self._amount_buttons[amt] = btn

        # URL preview box
        url_box = ctk.CTkFrame(card, corner_radius=8, fg_color=("#F1F5F9", "#1F242D"))
        url_box.grid(row=4, column=0, padx=20, pady=(2, 6), sticky="ew")
        url_box.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            url_box,
            text=self._t.tr("support_url_label"),
            font=ctk.CTkFont(family=UI_FONT, size=11, weight="bold"),
            text_color=("#64748B", "#94A3B8"),
        ).grid(row=0, column=0, padx=(10, 4), pady=8, sticky="w")

        self.url_preview_label = ctk.CTkLabel(
            url_box,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=11),
            text_color=("#1D4ED8", "#93C5FD"),
            anchor="w",
        )
        self.url_preview_label.grid(row=0, column=1, padx=(0, 10), pady=8, sticky="ew")

        self.feedback_label = ctk.CTkLabel(
            card,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=11, weight="bold"),
            text_color=("#15803D", "#86EFAC"),
            height=18,
            anchor="w",
        )
        self.feedback_label.grid(row=5, column=0, padx=20, pady=(0, 8), sticky="ew")

        # Action buttons row
        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.grid(row=6, column=0, padx=20, pady=(2, 10), sticky="ew")
        btn_row.grid_columnconfigure(0, weight=1)

        self.paypal_btn = ctk.CTkButton(
            btn_row,
            text=self._t.tr("support_btn_paypal"),
            height=40,
            corner_radius=10,
            fg_color=("#0070BA", "#0070BA"),
            hover_color=("#005EA6", "#005EA6"),
            text_color="#FFFFFF",
            font=ctk.CTkFont(family=UI_FONT, size=13, weight="bold"),
            command=self._open_paypal,
        )
        self.paypal_btn.grid(row=0, column=0, padx=(0, 8), sticky="ew")

        self.copy_btn = ctk.CTkButton(
            btn_row,
            text=self._t.tr("support_btn_copy"),
            width=110,
            height=40,
            corner_radius=10,
            fg_color=("#E2E8F0", "#2A3140"),
            hover_color=("#CBD5E1", "#384154"),
            text_color=("#0F172A", "#F1F5F9"),
            font=ctk.CTkFont(family=UI_FONT, size=12),
            command=self._copy_url,
        )
        self.copy_btn.grid(row=0, column=1, padx=(0, 8))

        self.close_btn = ctk.CTkButton(
            btn_row,
            text=self._t.tr("support_btn_close"),
            width=92,
            height=40,
            corner_radius=10,
            fg_color="transparent",
            border_width=1,
            border_color=("#CBD5E1", "#334155"),
            text_color=("#475569", "#CBD5E1"),
            hover_color=("#F1F5F9", "#262D3B"),
            font=ctk.CTkFont(family=UI_FONT, size=12),
            command=self.destroy,
        )
        self.close_btn.grid(row=0, column=2)

        ctk.CTkLabel(
            card,
            text=self._t.tr("support_footer_note"),
            font=ctk.CTkFont(family=UI_FONT, size=10),
            text_color=("#64748B", "#94A3B8"),
            anchor="w",
            justify="left",
            wraplength=440,
        ).grid(row=7, column=0, padx=20, pady=(0, 14), sticky="ew")

    @property
    def current_url(self) -> str:
        return build_paypal_url(amount_usd=self._selected_amount)

    def _select_amount(self, amount: int | None) -> None:
        self._selected_amount = amount
        for amt, btn in self._amount_buttons.items():
            if amt == amount:
                btn.configure(
                    fg_color=("#DBEAFE", "#172E4D"),
                    hover_color=("#BFDBFE", "#1E3A5F"),
                    border_color=("#2563EB", "#60A5FA"),
                    text_color=("#1D4ED8", "#93C5FD"),
                )
            else:
                btn.configure(
                    fg_color=("#F8FAFC", "#1F242D"),
                    hover_color=("#E2E8F0", "#2A3140"),
                    border_color=("#CBD5E1", "#334155"),
                    text_color=("#334155", "#CBD5E1"),
                )
        self.url_preview_label.configure(text=self.current_url)
        self.feedback_label.configure(text="")

    def _open_paypal(self) -> None:
        open_paypal_donation(amount_usd=self._selected_amount)

    def _copy_url(self) -> None:
        url = self.current_url
        try:
            self.clipboard_clear()
            self.clipboard_append(url)
            self.update()
            self.feedback_label.configure(text=self._t.tr("support_copied"))
        except Exception:  # noqa: BLE001
            pass


class PdfUnlockerApp(ctk.CTk):
    """Main desktop window for batch PDF password removal and Office conversions."""

    def __init__(
        self,
        initial_paths: list[Path] | None = None,
        language: str | None = None,
    ) -> None:
        super().__init__()

        self.translator = Translator(language=language)

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.geometry("1080x800")
        self.minsize(920, 680)
        self._center_window(1080, 800)
        self._apply_window_icon()

        # Language-independent internal state
        self._active_mode: str = MODE_UNLOCK
        self._theme_mode: str = "dark"
        self._msword_detected = is_msword_available()
        self._word_engine: ConvertEngine = (
            ConvertEngine.AUTO if self._msword_detected else ConvertEngine.BUILTIN
        )
        self._excel_sheet_mode: ExcelSheetMode = ExcelSheetMode.PER_PAGE
        self._ppt_layout_mode: PptLayoutMode = PptLayoutMode.VISUAL_EXACT
        self._ppt_ratio: SlideAspectRatio = SlideAspectRatio.AUTO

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
        self._support_dialog: SupportDialog | None = None

        self._build_ui()
        self._apply_language()

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._setup_drag_drop)
        if initial_paths:
            self.after(150, lambda p=initial_paths: self._handle_dropped_paths(p))

    def tr(self, key: str, **kwargs) -> str:
        return self.translator.tr(key, **kwargs)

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

        self.header_title_label = ctk.CTkLabel(
            title_row,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=22, weight="bold"),
        )
        self.header_title_label.pack(side="left")

        pill = ctk.CTkFrame(
            title_row,
            corner_radius=12,
            fg_color=("#DCFCE7", "#143B27"),
        )
        pill.pack(side="left", padx=(10, 0), pady=2)
        self.pill_offline_label = ctk.CTkLabel(
            pill,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=11, weight="bold"),
            text_color=("#166534", "#86EFAC"),
        )
        self.pill_offline_label.pack(padx=10, pady=2)

        dnd_pill = ctk.CTkFrame(
            title_row,
            corner_radius=12,
            fg_color=("#DBEAFE", "#172E4D"),
        )
        dnd_pill.pack(side="left", padx=(8, 0), pady=2)
        self.pill_dnd_label = ctk.CTkLabel(
            dnd_pill,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=11, weight="bold"),
            text_color=("#1E40AF", "#93C5FD"),
        )
        self.pill_dnd_label.pack(padx=10, pady=2)

        self.header_subtitle_label = ctk.CTkLabel(
            title_box,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=12),
            text_color=("#64748B", "#94A3B8"),
        )
        self.header_subtitle_label.pack(anchor="w", pady=(2, 0))

        header_controls = ctk.CTkFrame(header, fg_color="transparent")
        header_controls.grid(row=0, column=1, sticky="e")

        self.support_btn = ctk.CTkButton(
            header_controls,
            text="",
            width=108,
            height=32,
            corner_radius=8,
            fg_color=("#FEF3C7", "#423315"),
            hover_color=("#FDE68A", "#5A441C"),
            border_width=1,
            border_color=("#F59E0B", "#92400E"),
            text_color=("#92400E", "#FCD34D"),
            font=ctk.CTkFont(family=UI_FONT, size=12, weight="bold"),
            command=self._open_support_dialog,
        )
        self.support_btn.pack(side="left", padx=(0, 10))

        self.lang_var = ctk.StringVar(value=self.translator.language_label)
        self.lang_menu = ctk.CTkOptionMenu(
            header_controls,
            variable=self.lang_var,
            values=list(SUPPORTED_LANGUAGES.values()),
            command=self._on_language_selected,
            font=ctk.CTkFont(family=UI_FONT, size=12),
            dropdown_font=ctk.CTkFont(family=UI_FONT, size=12),
            width=112,
            height=32,
            fg_color=("#E2E8F0", "#2A3140"),
            button_color=("#CBD5E1", "#384154"),
            button_hover_color=("#94A3B8", "#475569"),
            text_color=("#0F172A", "#F1F5F9"),
        )
        self.lang_menu.pack(side="left", padx=(0, 10))

        self.theme_switch = ctk.CTkSegmentedButton(
            header_controls,
            values=[self.tr(THEME_TR_KEYS[k]) for k in THEME_ORDER],
            command=self._on_theme_selected,
            font=ctk.CTkFont(family=UI_FONT, size=12),
            width=156,
            height=32,
        )
        self.theme_switch.pack(side="left")

        # ── 1b. Full-width 4-Mode Switcher ──────────────────────────
        mode_bar = ctk.CTkFrame(self, fg_color="transparent")
        mode_bar.grid(row=1, column=0, padx=20, pady=(2, 8), sticky="ew")
        mode_bar.grid_columnconfigure(0, weight=1)

        self.app_mode_switch = ctk.CTkSegmentedButton(
            mode_bar,
            values=[self.tr(MODE_TR_KEYS[m]) for m in MODE_ORDER],
            command=self._on_mode_button_clicked,
            font=ctk.CTkFont(family=UI_FONT, size=13, weight="bold"),
            height=38,
        )
        self.app_mode_switch.grid(row=0, column=0, sticky="ew")

        # ── 2. Toolbar ──────────────────────────────────────────────
        toolbar = ctk.CTkFrame(self, corner_radius=12, fg_color=("#FFFFFF", "#181C24"))
        toolbar.grid(row=2, column=0, padx=20, pady=(0, 10), sticky="ew")
        toolbar.grid_columnconfigure(3, weight=1)

        self.add_files_btn = ctk.CTkButton(
            toolbar,
            text="",
            height=36,
            corner_radius=8,
            font=ctk.CTkFont(family=UI_FONT, size=13, weight="bold"),
            command=self._add_files,
        )
        self.add_files_btn.grid(row=0, column=0, padx=(12, 8), pady=10)

        self.add_folder_btn = ctk.CTkButton(
            toolbar,
            text="",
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
            text="",
            variable=self.recursive_var,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.recursive_cb.grid(row=0, column=2, padx=4, pady=10)

        right_tools = ctk.CTkFrame(toolbar, fg_color="transparent")
        right_tools.grid(row=0, column=4, padx=12, pady=10, sticky="e")

        self.rescan_btn = ctk.CTkButton(
            right_tools,
            text="",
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
            text="",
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
            text="",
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

        self.col_files_label = ctk.CTkLabel(
            col_header, text="", font=header_font, text_color=header_color, anchor="w"
        )
        self.col_files_label.grid(row=0, column=1, padx=6, sticky="ew")

        self.col_status_label = ctk.CTkLabel(
            col_header, text="", font=header_font, text_color=header_color, width=144, anchor="center"
        )
        self.col_status_label.grid(row=0, column=2, padx=8)

        self.col_pw_label = ctk.CTkLabel(
            col_header, text="", font=header_font, text_color=header_color, width=165, anchor="w"
        )
        self.col_pw_label.grid(row=0, column=3, padx=8, sticky="ew")

        self.col_actions_label = ctk.CTkLabel(
            col_header, text="", font=header_font, text_color=header_color, width=74, anchor="center"
        )
        self.col_actions_label.grid(row=0, column=4, padx=(4, 10))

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
        self.empty_title_label = ctk.CTkLabel(
            self.empty_placeholder,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=17, weight="bold"),
        )
        self.empty_title_label.pack(pady=(30, 8))
        self.empty_subtitle_label = ctk.CTkLabel(
            self.empty_placeholder,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=12),
            text_color=("#64748B", "#94A3B8"),
        )
        self.empty_subtitle_label.pack(pady=(0, 30))

        # ── 4. Settings Panel (Password + Active Mode Output) ───────
        settings = ctk.CTkFrame(self, fg_color="transparent")
        settings.grid(row=4, column=0, padx=20, pady=(0, 10), sticky="ew")
        settings.grid_columnconfigure(0, weight=1)
        settings.grid_columnconfigure(1, weight=1)

        # Left card: Global password
        pw_card = ctk.CTkFrame(settings, corner_radius=12, fg_color=("#FFFFFF", "#181C24"))
        pw_card.grid(row=0, column=0, padx=(0, 8), sticky="nsew")
        pw_card.grid_columnconfigure(0, weight=1)

        self.pw_card_title_label = ctk.CTkLabel(
            pw_card,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=14, weight="bold"),
        )
        self.pw_card_title_label.grid(row=0, column=0, padx=16, pady=(12, 4), sticky="w")

        pw_input_row = ctk.CTkFrame(pw_card, fg_color="transparent")
        pw_input_row.grid(row=1, column=0, padx=16, pady=(4, 6), sticky="ew")
        pw_input_row.grid_columnconfigure(0, weight=1)

        self.global_pw_var = ctk.StringVar(value="")
        self.global_pw_entry = ctk.CTkEntry(
            pw_input_row,
            textvariable=self.global_pw_var,
            placeholder_text="",
            show="•",
            height=36,
            font=ctk.CTkFont(family=UI_FONT, size=13),
        )
        self.global_pw_entry.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        self.global_pw_entry.bind("<Return>", lambda _e: self._on_primary_action())

        self.show_pw_var = ctk.BooleanVar(value=False)
        self.show_pw_cb = ctk.CTkCheckBox(
            pw_input_row,
            text="",
            variable=self.show_pw_var,
            command=self._toggle_password_visibility,
            font=ctk.CTkFont(family=UI_FONT, size=12),
            width=84,
        )
        self.show_pw_cb.grid(row=0, column=1, sticky="e")

        self.pw_hint_label = ctk.CTkLabel(
            pw_card,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=11),
            text_color=("#64748B", "#94A3B8"),
            anchor="w",
            justify="left",
            wraplength=440,
        )
        self.pw_hint_label.grid(row=2, column=0, padx=16, pady=(2, 14), sticky="ew")

        # Right card container
        self.right_settings_container = ctk.CTkFrame(settings, fg_color="transparent")
        self.right_settings_container.grid(row=0, column=1, padx=(8, 0), sticky="nsew")
        self.right_settings_container.grid_columnconfigure(0, weight=1)
        self.right_settings_container.grid_rowconfigure(0, weight=1)

        self.custom_dir_var = ctk.StringVar(value="")
        self.custom_dir_var.trace_add("write", lambda *_args: self._refresh_open_output_button())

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

        self.unlock_card_title_label = ctk.CTkLabel(
            out_title_row,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=14, weight="bold"),
        )
        self.unlock_card_title_label.grid(row=0, column=0, sticky="w")

        self.skip_unlocked_var = ctk.BooleanVar(value=True)
        self.skip_unlocked_cb = ctk.CTkCheckBox(
            out_title_row,
            text="",
            variable=self.skip_unlocked_var,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.skip_unlocked_cb.grid(row=0, column=1, sticky="e")

        self.output_mode_var = ctk.StringVar(value="same_folder")
        mode_row = ctk.CTkFrame(self.out_card, fg_color="transparent")
        mode_row.grid(row=1, column=0, padx=16, pady=(4, 4), sticky="ew")

        self.rb_same = ctk.CTkRadioButton(
            mode_row,
            text="",
            variable=self.output_mode_var,
            value="same_folder",
            command=self._update_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_same.pack(side="left", padx=(0, 14))

        self.rb_custom = ctk.CTkRadioButton(
            mode_row,
            text="",
            variable=self.output_mode_var,
            value="custom_folder",
            command=self._update_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_custom.pack(side="left", padx=(0, 14))

        self.rb_overwrite = ctk.CTkRadioButton(
            mode_row,
            text="",
            variable=self.output_mode_var,
            value="overwrite",
            command=self._update_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_overwrite.pack(side="left")

        self.output_detail_frame = ctk.CTkFrame(self.out_card, fg_color="transparent")
        self.output_detail_frame.grid(row=2, column=0, padx=16, pady=(4, 12), sticky="ew")
        self.output_detail_frame.grid_columnconfigure(1, weight=1)

        self.suffix_label = ctk.CTkLabel(
            self.output_detail_frame, text="", font=ctk.CTkFont(family=UI_FONT, size=12)
        )
        self.suffix_var = ctk.StringVar(value="_unlocked")
        self.suffix_entry = ctk.CTkEntry(
            self.output_detail_frame,
            textvariable=self.suffix_var,
            height=30,
            width=130,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.suffix_hint = ctk.CTkLabel(
            self.output_detail_frame,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=11),
            text_color=("#64748B", "#94A3B8"),
        )
        self.custom_dir_entry = ctk.CTkEntry(
            self.output_detail_frame,
            textvariable=self.custom_dir_var,
            placeholder_text="",
            height=30,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.browse_dir_btn = ctk.CTkButton(
            self.output_detail_frame,
            text="",
            width=82,
            height=30,
            corner_radius=8,
            command=self._choose_output_dir,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.overwrite_warn_label = ctk.CTkLabel(
            self.output_detail_frame,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=12),
            text_color=("#B45309", "#FBBF24"),
            anchor="w",
        )
        self._update_output_controls()

        # Right card B: Word (.docx) options
        self.word_card = ctk.CTkFrame(
            self.right_settings_container,
            corner_radius=12,
            fg_color=("#FFFFFF", "#181C24"),
        )
        self.word_card.grid_columnconfigure(0, weight=1)

        word_title_row = ctk.CTkFrame(self.word_card, fg_color="transparent")
        word_title_row.grid(row=0, column=0, padx=16, pady=(12, 4), sticky="ew")
        word_title_row.grid_columnconfigure(0, weight=1)

        self.word_card_title_label = ctk.CTkLabel(
            word_title_row, text="", font=ctk.CTkFont(family=UI_FONT, size=14, weight="bold")
        )
        self.word_card_title_label.grid(row=0, column=0, sticky="w")

        self.word_engine_var = ctk.StringVar(value="")
        self.word_engine_menu = ctk.CTkOptionMenu(
            word_title_row,
            variable=self.word_engine_var,
            values=[self.tr(WORD_ENGINE_TR_KEYS[e]) for e in WORD_ENGINE_ORDER],
            command=self._on_word_engine_selected,
            font=ctk.CTkFont(family=UI_FONT, size=12),
            dropdown_font=ctk.CTkFont(family=UI_FONT, size=12),
            width=225,
            height=28,
        )
        self.word_engine_menu.grid(row=0, column=1, sticky="e")

        word_out_row = ctk.CTkFrame(self.word_card, fg_color="transparent")
        word_out_row.grid(row=1, column=0, padx=16, pady=(4, 4), sticky="ew")

        self.word_out_mode_var = ctk.StringVar(value="same_folder")
        self.rb_word_same = ctk.CTkRadioButton(
            word_out_row,
            text="",
            variable=self.word_out_mode_var,
            value="same_folder",
            command=self._update_word_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_word_same.pack(side="left", padx=(0, 14))

        self.rb_word_custom = ctk.CTkRadioButton(
            word_out_row,
            text="",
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
            text="",
            variable=self.word_include_images_var,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.word_images_cb.pack(side="left", padx=(0, 16))

        self.word_page_breaks_var = ctk.BooleanVar(value=True)
        self.word_breaks_cb = ctk.CTkCheckBox(
            self.word_opts_row,
            text="",
            variable=self.word_page_breaks_var,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.word_breaks_cb.pack(side="left")

        self.word_custom_dir_entry = ctk.CTkEntry(
            self.word_detail_frame,
            textvariable=self.custom_dir_var,
            placeholder_text="",
            height=30,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.word_browse_dir_btn = ctk.CTkButton(
            self.word_detail_frame,
            text="",
            width=82,
            height=30,
            corner_radius=8,
            command=self._choose_output_dir,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self._update_word_output_controls()

        # Right card C: Excel (.xlsx) options
        self.excel_card = ctk.CTkFrame(
            self.right_settings_container,
            corner_radius=12,
            fg_color=("#FFFFFF", "#181C24"),
        )
        self.excel_card.grid_columnconfigure(0, weight=1)

        excel_title_row = ctk.CTkFrame(self.excel_card, fg_color="transparent")
        excel_title_row.grid(row=0, column=0, padx=16, pady=(12, 4), sticky="ew")
        excel_title_row.grid_columnconfigure(0, weight=1)

        self.excel_card_title_label = ctk.CTkLabel(
            excel_title_row, text="", font=ctk.CTkFont(family=UI_FONT, size=14, weight="bold")
        )
        self.excel_card_title_label.grid(row=0, column=0, sticky="w")

        self.excel_sheet_var = ctk.StringVar(value="")
        self.excel_sheet_menu = ctk.CTkOptionMenu(
            excel_title_row,
            variable=self.excel_sheet_var,
            values=[self.tr(EXCEL_SHEET_TR_KEYS[m]) for m in EXCEL_SHEET_ORDER],
            command=self._on_excel_sheet_selected,
            font=ctk.CTkFont(family=UI_FONT, size=12),
            dropdown_font=ctk.CTkFont(family=UI_FONT, size=12),
            width=195,
            height=28,
        )
        self.excel_sheet_menu.grid(row=0, column=1, sticky="e")

        excel_out_row = ctk.CTkFrame(self.excel_card, fg_color="transparent")
        excel_out_row.grid(row=1, column=0, padx=16, pady=(4, 4), sticky="ew")

        self.excel_out_mode_var = ctk.StringVar(value="same_folder")
        self.rb_excel_same = ctk.CTkRadioButton(
            excel_out_row,
            text="",
            variable=self.excel_out_mode_var,
            value="same_folder",
            command=self._update_excel_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_excel_same.pack(side="left", padx=(0, 14))

        self.rb_excel_custom = ctk.CTkRadioButton(
            excel_out_row,
            text="",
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
            text="",
            variable=self.excel_header_var,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.excel_custom_dir_entry = ctk.CTkEntry(
            self.excel_detail_frame,
            textvariable=self.custom_dir_var,
            placeholder_text="",
            height=30,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.excel_browse_dir_btn = ctk.CTkButton(
            self.excel_detail_frame,
            text="",
            width=82,
            height=30,
            corner_radius=8,
            command=self._choose_output_dir,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self._update_excel_output_controls()

        # Right card D: PowerPoint (.pptx) options
        self.ppt_card = ctk.CTkFrame(
            self.right_settings_container,
            corner_radius=12,
            fg_color=("#FFFFFF", "#181C24"),
        )
        self.ppt_card.grid_columnconfigure(0, weight=1)

        ppt_title_row = ctk.CTkFrame(self.ppt_card, fg_color="transparent")
        ppt_title_row.grid(row=0, column=0, padx=16, pady=(12, 4), sticky="ew")
        ppt_title_row.grid_columnconfigure(0, weight=1)

        self.ppt_card_title_label = ctk.CTkLabel(
            ppt_title_row, text="", font=ctk.CTkFont(family=UI_FONT, size=14, weight="bold")
        )
        self.ppt_card_title_label.grid(row=0, column=0, sticky="w")

        self.ppt_layout_var = ctk.StringVar(value="")
        self.ppt_layout_menu = ctk.CTkOptionMenu(
            ppt_title_row,
            variable=self.ppt_layout_var,
            values=[self.tr(PPT_LAYOUT_TR_KEYS[m]) for m in PPT_LAYOUT_ORDER],
            command=self._on_ppt_layout_selected,
            font=ctk.CTkFont(family=UI_FONT, size=12),
            dropdown_font=ctk.CTkFont(family=UI_FONT, size=12),
            width=230,
            height=28,
        )
        self.ppt_layout_menu.grid(row=0, column=1, sticky="e")

        ppt_out_row = ctk.CTkFrame(self.ppt_card, fg_color="transparent")
        ppt_out_row.grid(row=1, column=0, padx=16, pady=(4, 4), sticky="ew")

        self.ppt_out_mode_var = ctk.StringVar(value="same_folder")
        self.rb_ppt_same = ctk.CTkRadioButton(
            ppt_out_row,
            text="",
            variable=self.ppt_out_mode_var,
            value="same_folder",
            command=self._update_ppt_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_ppt_same.pack(side="left", padx=(0, 12))

        self.rb_ppt_custom = ctk.CTkRadioButton(
            ppt_out_row,
            text="",
            variable=self.ppt_out_mode_var,
            value="custom_folder",
            command=self._update_ppt_output_controls,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.rb_ppt_custom.pack(side="left", padx=(0, 12))

        self.ppt_ratio_var = ctk.StringVar(value="")
        self.ppt_ratio_menu = ctk.CTkOptionMenu(
            ppt_out_row,
            variable=self.ppt_ratio_var,
            values=[self.tr(PPT_RATIO_TR_KEYS[r]) for r in PPT_RATIO_ORDER],
            command=self._on_ppt_ratio_selected,
            font=ctk.CTkFont(family=UI_FONT, size=11),
            dropdown_font=ctk.CTkFont(family=UI_FONT, size=11),
            width=136,
            height=26,
        )
        self.ppt_ratio_menu.pack(side="right")

        self.ppt_detail_frame = ctk.CTkFrame(self.ppt_card, fg_color="transparent")
        self.ppt_detail_frame.grid(row=2, column=0, padx=16, pady=(4, 12), sticky="ew")
        self.ppt_detail_frame.grid_columnconfigure(0, weight=1)

        self.ppt_mode_hint = ctk.CTkLabel(
            self.ppt_detail_frame,
            text="",
            font=ctk.CTkFont(family=UI_FONT, size=11),
            text_color=("#64748B", "#94A3B8"),
            anchor="w",
        )
        self.ppt_include_images_var = ctk.BooleanVar(value=True)
        self.ppt_images_cb = ctk.CTkCheckBox(
            self.ppt_detail_frame,
            text="",
            variable=self.ppt_include_images_var,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.ppt_custom_dir_entry = ctk.CTkEntry(
            self.ppt_detail_frame,
            textvariable=self.custom_dir_var,
            placeholder_text="",
            height=30,
            font=ctk.CTkFont(family=UI_FONT, size=12),
        )
        self.ppt_browse_dir_btn = ctk.CTkButton(
            self.ppt_detail_frame,
            text="",
            width=82,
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
            text="",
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
            text="",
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
            text="",
            width=180,
            height=42,
            corner_radius=10,
            font=ctk.CTkFont(family=UI_FONT, size=14, weight="bold"),
            command=self._on_primary_action,
        )
        self.start_btn.pack(side="left")

    # ── Localization & Mode Helpers ─────────────────────────────────

    def set_language(self, language: str, persist: bool = True) -> None:
        """Switch UI language live without restarting."""
        if self.translator.set_language(language, persist=persist):
            self.lang_var.set(self.translator.language_label)
            self._apply_language()

    def _on_language_selected(self, label: str) -> None:
        self.set_language(label, persist=True)

    def _apply_language(self) -> None:
        """Refresh every visible string in the window for the current language."""
        self.title(self.tr("app_title", version=__version__))

        # Header
        self.header_title_label.configure(text=self.tr("header_title"))
        self.pill_offline_label.configure(text=self.tr("pill_offline"))
        self.pill_dnd_label.configure(text=self.tr("pill_dnd"))
        self.header_subtitle_label.configure(text=self.tr("header_subtitle"))
        self.support_btn.configure(text=self.tr("btn_support"))

        # Theme & 4-Mode Segmented Buttons
        self.theme_switch.configure(values=[self.tr(THEME_TR_KEYS[k]) for k in THEME_ORDER])
        self.theme_switch.set(self.tr(THEME_TR_KEYS[self._theme_mode]))

        self.app_mode_switch.configure(values=[self.tr(MODE_TR_KEYS[m]) for m in MODE_ORDER])
        self.app_mode_switch.set(self.tr(MODE_TR_KEYS[self._active_mode]))

        # Toolbar
        self.add_files_btn.configure(text=self.tr("btn_add_files"))
        self.add_folder_btn.configure(text=self.tr("btn_add_folder"))
        self.recursive_cb.configure(text=self.tr("cb_include_subfolders"))
        self.rescan_btn.configure(text=self.tr("btn_rescan"))
        self.clear_done_btn.configure(text=self.tr("btn_clear_done"))
        self.clear_all_btn.configure(text=self.tr("btn_clear_all"))

        # Queue Header & Empty State
        self.col_files_label.configure(text=self.tr("col_files"))
        self.col_status_label.configure(text=self.tr("col_status"))
        self.col_pw_label.configure(text=self.tr("col_per_file_pw"))
        self.col_actions_label.configure(text=self.tr("col_actions"))
        self.empty_title_label.configure(text=self.tr("empty_title"))
        self.empty_subtitle_label.configure(text=self.tr("empty_subtitle"))

        # Password Card
        self.pw_card_title_label.configure(text=self.tr("pw_card_title"))
        self.global_pw_entry.configure(placeholder_text=self.tr("pw_placeholder"))
        self.show_pw_cb.configure(text=self.tr("cb_show_pw"))

        # Unlock Card
        self.unlock_card_title_label.configure(text=self.tr("unlock_card_title"))
        self.skip_unlocked_cb.configure(text=self.tr("cb_skip_unlocked"))
        self.rb_same.configure(text=self.tr("rb_same_folder"))
        self.rb_custom.configure(text=self.tr("rb_custom_folder"))
        self.rb_overwrite.configure(text=self.tr("rb_overwrite"))
        self.suffix_label.configure(text=self.tr("lbl_suffix"))
        self.suffix_hint.configure(text=self.tr("hint_suffix"))
        self.custom_dir_entry.configure(placeholder_text=self.tr("ph_custom_dir"))
        self.browse_dir_btn.configure(text=self.tr("btn_browse"))
        self.overwrite_warn_label.configure(text=self.tr("warn_overwrite"))

        # Word Card
        self.word_card_title_label.configure(text=self.tr("word_card_title"))
        self.word_engine_menu.configure(
            values=[self.tr(WORD_ENGINE_TR_KEYS[e]) for e in WORD_ENGINE_ORDER]
        )
        self.word_engine_var.set(self.tr(WORD_ENGINE_TR_KEYS[self._word_engine]))
        self.rb_word_same.configure(text=self.tr("rb_word_same"))
        self.rb_word_custom.configure(text=self.tr("rb_custom_folder"))
        self.word_images_cb.configure(text=self.tr("cb_word_images"))
        self.word_breaks_cb.configure(text=self.tr("cb_word_breaks"))
        self.word_custom_dir_entry.configure(placeholder_text=self.tr("ph_word_dir"))
        self.word_browse_dir_btn.configure(text=self.tr("btn_browse"))

        # Excel Card
        self.excel_card_title_label.configure(text=self.tr("excel_card_title"))
        self.excel_sheet_menu.configure(
            values=[self.tr(EXCEL_SHEET_TR_KEYS[m]) for m in EXCEL_SHEET_ORDER]
        )
        self.excel_sheet_var.set(self.tr(EXCEL_SHEET_TR_KEYS[self._excel_sheet_mode]))
        self.rb_excel_same.configure(text=self.tr("rb_excel_same"))
        self.rb_excel_custom.configure(text=self.tr("rb_custom_folder"))
        self.excel_header_cb.configure(text=self.tr("cb_excel_header"))
        self.excel_custom_dir_entry.configure(placeholder_text=self.tr("ph_excel_dir"))
        self.excel_browse_dir_btn.configure(text=self.tr("btn_browse"))

        # PPT Card
        self.ppt_card_title_label.configure(text=self.tr("ppt_card_title"))
        self.ppt_layout_menu.configure(
            values=[self.tr(PPT_LAYOUT_TR_KEYS[m]) for m in PPT_LAYOUT_ORDER]
        )
        self.ppt_layout_var.set(self.tr(PPT_LAYOUT_TR_KEYS[self._ppt_layout_mode]))
        self.rb_ppt_same.configure(text=self.tr("rb_ppt_same"))
        self.rb_ppt_custom.configure(text=self.tr("rb_custom_folder"))
        self.ppt_ratio_menu.configure(
            values=[self.tr(PPT_RATIO_TR_KEYS[r]) for r in PPT_RATIO_ORDER]
        )
        self.ppt_ratio_var.set(self.tr(PPT_RATIO_TR_KEYS[self._ppt_ratio]))
        self.ppt_mode_hint.configure(text=self.tr("ppt_hint_visual"))
        self.ppt_images_cb.configure(text=self.tr("cb_ppt_images"))
        self.ppt_custom_dir_entry.configure(placeholder_text=self.tr("ph_ppt_dir"))
        self.ppt_browse_dir_btn.configure(text=self.tr("btn_browse"))

        # Footer
        self.open_output_btn.configure(text=self.tr("btn_open_output"))

        # Active mode card + hint + primary button + existing rows
        self.select_mode(self._active_mode)
        for row in self.rows:
            row.refresh_language()

    def _on_theme_selected(self, label: str) -> None:
        for key in THEME_ORDER:
            if self.tr(THEME_TR_KEYS[key]) == label:
                self._theme_mode = key
                ctk.set_appearance_mode(key)
                return

    def _on_mode_button_clicked(self, label: str) -> None:
        for mode_id in MODE_ORDER:
            if self.tr(MODE_TR_KEYS[mode_id]) == label:
                self.select_mode(mode_id)
                return

    def select_mode(self, mode_id: str) -> None:
        """Programmatically select one of MODE_UNLOCK / MODE_TO_WORD / MODE_TO_EXCEL / MODE_TO_PPT."""
        self._active_mode = mode_id
        self.app_mode_switch.set(self.tr(MODE_TR_KEYS[mode_id]))

        for card in (self.out_card, self.word_card, self.excel_card, self.ppt_card):
            card.grid_forget()

        if mode_id == MODE_TO_WORD:
            self.word_card.grid(row=0, column=0, sticky="nsew")
            self.pw_hint_label.configure(text=self.tr("pw_hint_word"))
        elif mode_id == MODE_TO_EXCEL:
            self.excel_card.grid(row=0, column=0, sticky="nsew")
            self.pw_hint_label.configure(text=self.tr("pw_hint_excel"))
        elif mode_id == MODE_TO_PPT:
            self.ppt_card.grid(row=0, column=0, sticky="nsew")
            self.pw_hint_label.configure(text=self.tr("pw_hint_ppt"))
        else:
            self.out_card.grid(row=0, column=0, sticky="nsew")
            self.pw_hint_label.configure(text=self.tr("pw_hint_unlock"))

        if self._is_running:
            self.start_btn.configure(text=self.tr("btn_stop"))
        else:
            self._apply_primary_button_style(mode_id)
        self._refresh_summary()

    def _apply_primary_button_style(self, mode_id: str) -> None:
        if mode_id == MODE_TO_WORD:
            self.start_btn.configure(
                text=self.tr("btn_start_word"),
                fg_color=("#059669", "#047857"),
                hover_color=("#047857", "#065F46"),
            )
        elif mode_id == MODE_TO_EXCEL:
            self.start_btn.configure(
                text=self.tr("btn_start_excel"),
                fg_color=("#15803D", "#166534"),
                hover_color=("#166534", "#14532D"),
            )
        elif mode_id == MODE_TO_PPT:
            self.start_btn.configure(
                text=self.tr("btn_start_ppt"),
                fg_color=("#D97706", "#B45309"),
                hover_color=("#B45309", "#92400E"),
            )
        else:
            self.start_btn.configure(
                text=self.tr("btn_start_unlock"),
                fg_color=("#2563EB", "#1F6AA5"),
                hover_color=("#1D4ED8", "#144870"),
            )

    def _on_word_engine_selected(self, label: str) -> None:
        for eng in WORD_ENGINE_ORDER:
            if self.tr(WORD_ENGINE_TR_KEYS[eng]) == label:
                self._word_engine = eng
                return

    def _on_excel_sheet_selected(self, label: str) -> None:
        for mode in EXCEL_SHEET_ORDER:
            if self.tr(EXCEL_SHEET_TR_KEYS[mode]) == label:
                self._excel_sheet_mode = mode
                return

    def _on_ppt_layout_selected(self, label: str) -> None:
        for mode in PPT_LAYOUT_ORDER:
            if self.tr(PPT_LAYOUT_TR_KEYS[mode]) == label:
                self._ppt_layout_mode = mode
                break
        self._update_ppt_output_controls()

    def _on_ppt_ratio_selected(self, label: str) -> None:
        for ratio in PPT_RATIO_ORDER:
            if self.tr(PPT_RATIO_TR_KEYS[ratio]) == label:
                self._ppt_ratio = ratio
                return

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
        elif self._ppt_layout_mode == PptLayoutMode.VISUAL_EXACT:
            self.ppt_mode_hint.grid(row=0, column=0, columnspan=2, sticky="w")
        else:
            self.ppt_images_cb.grid(row=0, column=0, columnspan=2, sticky="w")

    def _resolve_open_output_target(self) -> Path | None:
        """Resolve the best existing file or folder to open when clicking 'Open Output'."""
        if self._last_output_path is not None and self._last_output_path.exists():
            return self._last_output_path

        # Check active mode's custom folder if selected
        active_out_mode = {
            MODE_UNLOCK: self.output_mode_var.get(),
            MODE_TO_WORD: self.word_out_mode_var.get(),
            MODE_TO_EXCEL: self.excel_out_mode_var.get(),
            MODE_TO_PPT: self.ppt_out_mode_var.get(),
        }.get(self._active_mode, "same_folder")

        raw_custom = self.custom_dir_var.get().strip()
        if active_out_mode == "custom_folder" and raw_custom:
            custom_path = Path(raw_custom)
            if custom_path.exists():
                return custom_path

        # Fall back to the first row's output file or source folder
        for row in self.rows:
            if row.output_path is not None and row.output_path.exists():
                return row.output_path
        for row in self.rows:
            if row.source_path.parent.exists():
                return row.source_path.parent

        if raw_custom:
            custom_path = Path(raw_custom)
            if custom_path.exists():
                return custom_path
        return None

    def _refresh_open_output_button(self) -> None:
        if not hasattr(self, "open_output_btn"):
            return
        target = self._resolve_open_output_target()
        self.open_output_btn.configure(state="normal" if target is not None else "disabled")

    def _choose_output_dir(self) -> None:
        selected = filedialog.askdirectory(title=self.tr("dlg_choose_output_dir"))
        if selected:
            self.custom_dir_var.set(selected)
            self._refresh_open_output_button()

    def _set_busy(self, busy: bool) -> None:
        self._is_running = busy
        state = "disabled" if busy else "normal"
        for widget in (
            self.lang_menu,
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
                text=self.tr("btn_stop"),
                fg_color=("#DC2626", "#B91C1C"),
                hover_color=("#B91C1C", "#991B1B"),
            )
        else:
            self._apply_primary_button_style(self._active_mode)

    # ── Queue Management ────────────────────────────────────────────

    def _add_files(self) -> None:
        file_paths = filedialog.askopenfilenames(
            title=self.tr("dlg_pick_pdfs_title"),
            filetypes=[
                (self.tr("dlg_filetype_pdf"), "*.pdf"),
                (self.tr("dlg_filetype_all"), "*.*"),
            ],
        )
        if not file_paths:
            return
        self._enqueue_paths([Path(p) for p in file_paths])

    def _add_folder(self) -> None:
        folder = filedialog.askdirectory(title=self.tr("dlg_pick_folder_title"))
        if not folder:
            return
        pdfs = discover_pdfs_in_folder(folder, recursive=self.recursive_var.get())
        if not pdfs:
            messagebox.showinfo(
                self.tr("dlg_no_pdf_title"),
                self.tr("dlg_no_pdf_body", folder=folder),
            )
            return
        self._enqueue_paths(pdfs)

    def _handle_dropped_paths(self, dropped_paths: list[Path]) -> None:
        if self._is_running:
            self.status_label.configure(text=self.tr("status_busy_drop"))
            return

        pdfs, ignored = expand_input_paths(dropped_paths, recursive=self.recursive_var.get())
        if not pdfs:
            self.status_label.configure(text=self.tr("status_drop_none", ignored=ignored))
            return

        before_count = len(self.rows)
        self._enqueue_paths(pdfs)
        added = len(self.rows) - before_count
        if ignored > 0:
            self.status_label.configure(
                text=self.tr("status_drop_added", added=added, ignored=ignored)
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
            self.status_label.configure(text=self.tr("status_already_in_list"))
            return

        if self.empty_placeholder.winfo_ismapped():
            self.empty_placeholder.grid_forget()

        self.status_label.configure(text=self.tr("status_inspecting", count=len(new_paths)))
        self.update_idletasks()

        show_pw = self.show_pw_var.get()
        for path in new_paths:
            inspection = inspect_pdf(path)
            row = FileQueueRow(
                self.scroll_frame,
                inspection=inspection,
                translator=self.translator,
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
            self.empty_placeholder.grid(row=0, column=0, padx=16, pady=36, sticky="ew")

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
        self._refresh_open_output_button()
        if total == 0:
            self.status_label.configure(text=self.tr("status_ready"))
            return

        selected_rows = [r for r in self.rows if r.selected_var.get()]
        user_locked = sum(1 for r in selected_rows if r.inspection.state == PdfLockState.USER_LOCKED)
        owner_locked = sum(1 for r in selected_rows if r.inspection.state == PdfLockState.OWNER_LOCKED)
        unlocked = sum(1 for r in selected_rows if r.inspection.state == PdfLockState.UNLOCKED)

        self.status_label.configure(
            text=self.tr(
                "status_summary",
                total=total,
                selected=len(selected_rows),
                user_locked=user_locked,
                owner_locked=owner_locked,
                unlocked=unlocked,
            )
        )

    # ── Batch Execution ─────────────────────────────────────────────

    def _on_primary_action(self) -> None:
        if self._is_running:
            self._cancel_event.set()
            self.status_label.configure(text=self.tr("status_stopping"))
            return
        if self._active_mode in (MODE_TO_WORD, MODE_TO_EXCEL, MODE_TO_PPT):
            self._start_convert_office(self._active_mode)
        else:
            self._start_unlock()

    def _start_unlock(self) -> None:
        if self._is_running:
            return

        selected_rows = [r for r in self.rows if r.selected_var.get()]
        if not selected_rows:
            messagebox.showinfo(
                self.tr("dlg_no_selected_title"),
                self.tr("dlg_no_selected_body"),
            )
            return

        mode = self.output_mode_var.get()
        overwrite = mode == "overwrite"
        output_dir: Path | None = None
        suffix = self.suffix_var.get().strip()

        if mode == "custom_folder":
            raw_dir = self.custom_dir_var.get().strip()
            if not raw_dir:
                messagebox.showwarning(
                    self.tr("dlg_need_out_dir_title"),
                    self.tr("dlg_need_out_dir_unlock"),
                )
                return
            output_dir = Path(raw_dir)
            suffix = ""
        elif mode == "same_folder":
            if not suffix:
                suffix = "_unlocked"
                self.suffix_var.set(suffix)
        elif overwrite:
            confirm = messagebox.askyesno(
                self.tr("dlg_confirm_overwrite_title"),
                self.tr("dlg_confirm_overwrite_body", count=len(selected_rows)),
                icon="warning",
            )
            if not confirm:
                return

        global_pw = self.global_pw_var.get()
        skip_unlocked = self.skip_unlocked_var.get()

        missing_pw_count = sum(
            1
            for r in selected_rows
            if r.inspection.state == PdfLockState.USER_LOCKED
            and not global_pw
            and not r.password_var.get()
        )
        if missing_pw_count > 0:
            proceed = messagebox.askyesno(
                self.tr("dlg_missing_pw_title"),
                self.tr("dlg_missing_pw_unlock", count=missing_pw_count),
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
        self.status_label.configure(text=self.tr("status_starting_unlock", total=len(tasks)))

        for row in selected_rows:
            row.set_processing("row_processing_unlock")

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
            messagebox.showinfo(
                self.tr("dlg_no_selected_title"),
                self.tr("dlg_no_selected_body"),
            )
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
                    self.tr("dlg_need_out_dir_title"),
                    self.tr("dlg_need_out_dir_convert", format_name=format_name),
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
                self.tr("dlg_missing_pw_title"),
                self.tr("dlg_missing_pw_convert", count=missing_pw_count, format_name=format_name),
            )
            if not proceed:
                return

        tasks = [
            ConvertTask(source_path=r.source_path, password=r.password_var.get())
            for r in selected_rows
        ]
        row_by_path = {r.source_path: r for r in selected_rows}

        # Snapshot options before entering worker thread
        word_engine = self._word_engine
        word_images = self.word_include_images_var.get()
        word_breaks = self.word_page_breaks_var.get()
        excel_mode = self._excel_sheet_mode
        excel_header = self.excel_header_var.get()
        ppt_layout = self._ppt_layout_mode
        ppt_ratio = self._ppt_ratio
        ppt_images = self.ppt_include_images_var.get()

        self._cancel_event.clear()
        self._set_busy(True)
        self.progress_bar.set(0)
        self.status_label.configure(
            text=self.tr("status_starting_convert", format_name=format_name, total=len(tasks))
        )

        for row in selected_rows:
            row.set_processing("row_processing_convert", format_name=format_name, ext=ext_label)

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
                if isinstance(result, ConvertResult):
                    if row is not None:
                        row.apply_convert_result(result, self._worker_mode)
                    msg = _localize_convert_message(self.translator, result, self._worker_mode)
                else:
                    if row is not None:
                        row.apply_result(result)
                    msg = _localize_unlock_message(self.translator, result)

                if result.output_path is not None:
                    self._last_output_path = result.output_path
                    self.open_output_btn.configure(state="normal")
                self.progress_bar.set(index / max(1, total))
                self.status_label.configure(
                    text=self.tr(
                        "status_progress",
                        index=index,
                        total=total,
                        filename=result.source_path.name,
                        message=msg,
                    )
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

        summary_parts = [self.tr("sum_ok_unlock", count=succeeded)]
        if skipped:
            summary_parts.append(self.tr("sum_skipped", count=skipped))
        if wrong_pw:
            summary_parts.append(self.tr("sum_pw_issue", count=wrong_pw))
        if failed:
            summary_parts.append(self.tr("sum_failed", count=failed))
        if cancelled:
            summary_parts.append(self.tr("sum_cancelled", count=cancelled))

        summary_text = self.tr("sum_unlock_prefix") + "  ｜  ".join(summary_parts)
        self.status_label.configure(text=summary_text)

        if wrong_pw > 0 or failed > 0:
            messagebox.showwarning(
                self.tr("dlg_unlock_partial_title"),
                self.tr("dlg_unlock_partial_body", summary=summary_text),
            )
        elif succeeded > 0:
            messagebox.showinfo(
                self.tr("dlg_unlock_done_title"),
                self.tr("dlg_unlock_done_body", summary=summary_text),
            )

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

        summary_parts = [self.tr("sum_ok_convert", count=succeeded, format_name=format_name)]
        if wrong_pw:
            summary_parts.append(self.tr("sum_pw_issue", count=wrong_pw))
        if failed:
            summary_parts.append(self.tr("sum_failed", count=failed))
        if cancelled:
            summary_parts.append(self.tr("sum_cancelled", count=cancelled))

        summary_text = (
            self.tr("sum_convert_prefix", format_name=format_name)
            + "  ｜  ".join(summary_parts)
        )
        self.status_label.configure(text=summary_text)

        if wrong_pw > 0 or failed > 0:
            messagebox.showwarning(
                self.tr("dlg_convert_partial_title", format_name=format_name),
                self.tr("dlg_convert_partial_body", summary=summary_text),
            )
        elif succeeded > 0:
            messagebox.showinfo(
                self.tr("dlg_convert_done_title", format_name=format_name),
                self.tr("dlg_convert_done_body", summary=summary_text, ext=ext_label),
            )

    def _open_support_dialog(self) -> SupportDialog:
        if self._support_dialog is not None and self._support_dialog.winfo_exists():
            self._support_dialog.lift()
            self._support_dialog.focus_force()
            return self._support_dialog
        self._support_dialog = SupportDialog(self, self.translator)
        return self._support_dialog

    def _open_last_output(self) -> None:
        target = self._resolve_open_output_target()
        if target is not None:
            open_in_file_explorer(target, self.translator)

    def _on_close(self) -> None:
        if self._is_running:
            if not messagebox.askyesno(
                self.tr("dlg_closing_busy_title"),
                self.tr("dlg_closing_busy_body"),
            ):
                return
            self._cancel_event.set()
        if self._drop_target is not None:
            self._drop_target.uninstall()
        self.destroy()


def run_gui(initial_paths: list[Path] | None = None) -> None:
    """Launch the PDF Toolbox desktop GUI."""
    app = PdfUnlockerApp(initial_paths=initial_paths)
    app.mainloop()
