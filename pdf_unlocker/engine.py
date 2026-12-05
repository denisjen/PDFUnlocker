"""Core PDF inspection and password-removal engine."""

from __future__ import annotations

import os
import tempfile
import threading
from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from typing import Callable, Iterable, Sequence

from pdf_unlocker.cng_aes import ensure_aes_provider

ensure_aes_provider()

from pypdf import PdfReader, PdfWriter
from pypdf.errors import DependencyError, FileNotDecryptedError, PdfReadError


class PdfLockState(Enum):
    """Detected encryption state of a PDF file."""

    UNLOCKED = "unlocked"
    OWNER_LOCKED = "owner_locked"  # Empty user password; print/copy/edit restricted
    USER_LOCKED = "user_locked"  # Requires user password to open
    INVALID = "invalid"  # Cannot be read as a valid PDF


class UnlockStatus(Enum):
    """Outcome of unlocking a single PDF file."""

    SUCCESS = "success"
    ALREADY_UNLOCKED = "already_unlocked"
    WRONG_PASSWORD = "wrong_password"
    NEEDS_PASSWORD = "needs_password"
    ERROR = "error"
    CANCELLED = "cancelled"


@dataclass(frozen=True)
class PdfInspection:
    """Result of inspecting a PDF before unlocking."""

    path: Path
    state: PdfLockState
    file_size: int = 0
    page_count: int | None = None
    error: str = ""


@dataclass(frozen=True)
class UnlockTask:
    """A single file queued for batch unlocking."""

    source_path: Path
    password: str | None = None  # Per-file override; None falls back to global password


@dataclass(frozen=True)
class UnlockResult:
    """Result of processing a single PDF file."""

    source_path: Path
    output_path: Path | None
    status: UnlockStatus
    message: str
    pages_written: int = 0


def format_file_size(size_bytes: int) -> str:
    """Format byte size into a human-readable string."""
    if size_bytes < 1024:
        return f"{size_bytes} B"
    value = float(size_bytes)
    for unit in ("KB", "MB", "GB", "TB"):
        value /= 1024.0
        if value < 1024.0 or unit == "TB":
            return f"{value:.1f} {unit}"
    return f"{value:.1f} TB"


def inspect_pdf(path: str | Path) -> PdfInspection:
    """Inspect a PDF file to determine whether it is encrypted and what lock type it has."""
    pdf_path = Path(path)
    if not pdf_path.exists():
        return PdfInspection(
            path=pdf_path,
            state=PdfLockState.INVALID,
            error="找不到檔案",
        )
    if not pdf_path.is_file():
        return PdfInspection(
            path=pdf_path,
            state=PdfLockState.INVALID,
            error="路徑不是檔案",
        )

    file_size = pdf_path.stat().st_size
    try:
        reader = PdfReader(str(pdf_path))
        if not reader.is_encrypted:
            return PdfInspection(
                path=pdf_path,
                state=PdfLockState.UNLOCKED,
                file_size=file_size,
                page_count=len(reader.pages),
            )

        # Encrypted PDF: test whether empty password opens it (owner-only restriction lock)
        try:
            decrypt_result = reader.decrypt("")
        except DependencyError as exc:
            return PdfInspection(
                path=pdf_path,
                state=PdfLockState.INVALID,
                file_size=file_size,
                error=f"缺少解密套件：{exc}",
            )

        if decrypt_result != 0:
            try:
                page_count = len(reader.pages)
                return PdfInspection(
                    path=pdf_path,
                    state=PdfLockState.OWNER_LOCKED,
                    file_size=file_size,
                    page_count=page_count,
                )
            except FileNotDecryptedError:
                pass

        return PdfInspection(
            path=pdf_path,
            state=PdfLockState.USER_LOCKED,
            file_size=file_size,
        )
    except PdfReadError as exc:
        return PdfInspection(
            path=pdf_path,
            state=PdfLockState.INVALID,
            file_size=file_size,
            error=f"PDF 檔案損毀或格式無效：{exc}",
        )
    except Exception as exc:  # noqa: BLE001
        return PdfInspection(
            path=pdf_path,
            state=PdfLockState.INVALID,
            file_size=file_size,
            error=f"無法讀取檔案：{exc}",
        )


def build_output_path(
    source_path: Path,
    output_dir: Path | None = None,
    suffix: str = "_unlocked",
    overwrite: bool = False,
) -> Path:
    """Compute a safe output path for an unlocked PDF."""
    if overwrite:
        return source_path

    target_dir = output_dir if output_dir is not None else source_path.parent
    clean_suffix = suffix if suffix is not None else "_unlocked"
    if not clean_suffix and target_dir.resolve() == source_path.parent.resolve():
        # Avoid silently overwriting the source file when overwrite is False
        clean_suffix = "_unlocked"

    stem = source_path.stem
    ext = source_path.suffix or ".pdf"
    candidate = target_dir / f"{stem}{clean_suffix}{ext}"
    if not candidate.exists():
        return candidate

    counter = 1
    while True:
        candidate = target_dir / f"{stem}{clean_suffix} ({counter}){ext}"
        if not candidate.exists():
            return candidate
        counter += 1


def _write_unlocked_copy(reader: PdfReader, destination: Path) -> int:
    """Write decrypted PDF content to destination atomically via a temporary file."""
    destination.parent.mkdir(parents=True, exist_ok=True)
    writer = PdfWriter()
    writer.append(reader)

    # Preserve document metadata when available
    try:
        if reader.metadata:
            clean_meta: dict[str, str] = {}
            for key, value in reader.metadata.items():
                if isinstance(key, str) and value is not None:
                    clean_meta[key] = str(value)
            if clean_meta:
                writer.add_metadata(clean_meta)
    except Exception:  # noqa: BLE001
        pass

    page_count = len(writer.pages)

    fd, tmp_name = tempfile.mkstemp(
        prefix=".pdf_unlock_",
        suffix=".tmp",
        dir=str(destination.parent),
    )
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "wb") as tmp_file:
            writer.write(tmp_file)

        # Sanity-check the written file is readable and not encrypted
        verify_reader = PdfReader(str(tmp_path))
        if verify_reader.is_encrypted:
            raise RuntimeError("輸出檔案仍為加密狀態")

        os.replace(tmp_path, destination)
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise

    return page_count


def unlock_pdf(
    source_path: str | Path,
    password: str = "",
    output_dir: str | Path | None = None,
    suffix: str = "_unlocked",
    overwrite: bool = False,
    skip_already_unlocked: bool = True,
) -> UnlockResult:
    """Remove password / permission restrictions from a single PDF file."""
    src = Path(source_path)
    out_dir = Path(output_dir) if output_dir else None

    if not src.exists() or not src.is_file():
        return UnlockResult(
            source_path=src,
            output_path=None,
            status=UnlockStatus.ERROR,
            message="找不到來源檔案",
        )

    try:
        reader = PdfReader(str(src))
    except PdfReadError as exc:
        return UnlockResult(
            source_path=src,
            output_path=None,
            status=UnlockStatus.ERROR,
            message=f"PDF 損毀或無法解析：{exc}",
        )
    except Exception as exc:  # noqa: BLE001
        return UnlockResult(
            source_path=src,
            output_path=None,
            status=UnlockStatus.ERROR,
            message=f"開啟檔案失敗：{exc}",
        )

    if not reader.is_encrypted:
        if skip_already_unlocked:
            return UnlockResult(
                source_path=src,
                output_path=None,
                status=UnlockStatus.ALREADY_UNLOCKED,
                message="此檔案原本就沒有密碼（已略過）",
                pages_written=len(reader.pages),
            )
        destination = build_output_path(src, out_dir, suffix=suffix, overwrite=overwrite)
        try:
            pages = _write_unlocked_copy(reader, destination)
            return UnlockResult(
                source_path=src,
                output_path=destination,
                status=UnlockStatus.SUCCESS,
                message="原本無密碼，已另存乾淨副本",
                pages_written=pages,
            )
        except Exception as exc:  # noqa: BLE001
            return UnlockResult(
                source_path=src,
                output_path=None,
                status=UnlockStatus.ERROR,
                message=f"儲存檔案失敗：{exc}",
            )

    # Attempt decryption:
    # 1) Try user-supplied password (if non-empty)
    # 2) Fall back to empty password "" to seamlessly handle owner-only locked PDFs in mixed batches
    decrypted = False
    try:
        if password:
            if reader.decrypt(password) != 0:
                decrypted = True
        if not decrypted:
            if reader.decrypt("") != 0:
                decrypted = True
    except DependencyError as exc:
        return UnlockResult(
            source_path=src,
            output_path=None,
            status=UnlockStatus.ERROR,
            message=f"缺少解密加密演算法所需套件：{exc}",
        )
    except Exception as exc:  # noqa: BLE001
        return UnlockResult(
            source_path=src,
            output_path=None,
            status=UnlockStatus.ERROR,
            message=f"解密過程發生錯誤：{exc}",
        )

    if not decrypted:
        if not password:
            return UnlockResult(
                source_path=src,
                output_path=None,
                status=UnlockStatus.NEEDS_PASSWORD,
                message="此檔案需要開啟密碼",
            )
        return UnlockResult(
            source_path=src,
            output_path=None,
            status=UnlockStatus.WRONG_PASSWORD,
            message="密碼錯誤，無法解密",
        )

    destination = build_output_path(src, out_dir, suffix=suffix, overwrite=overwrite)
    try:
        pages = _write_unlocked_copy(reader, destination)
    except FileNotDecryptedError:
        return UnlockResult(
            source_path=src,
            output_path=None,
            status=UnlockStatus.WRONG_PASSWORD,
            message="密碼驗證未通過，無法讀取頁面內容",
        )
    except Exception as exc:  # noqa: BLE001
        return UnlockResult(
            source_path=src,
            output_path=None,
            status=UnlockStatus.ERROR,
            message=f"寫入解鎖後 PDF 失敗：{exc}",
        )

    return UnlockResult(
        source_path=src,
        output_path=destination,
        status=UnlockStatus.SUCCESS,
        message=f"解鎖成功（共 {pages} 頁）",
        pages_written=pages,
    )


def unlock_batch(
    tasks: Sequence[UnlockTask],
    global_password: str = "",
    output_dir: str | Path | None = None,
    suffix: str = "_unlocked",
    overwrite: bool = False,
    skip_already_unlocked: bool = True,
    on_progress: Callable[[int, int, UnlockResult], None] | None = None,
    cancel_event: threading.Event | None = None,
) -> list[UnlockResult]:
    """Unlock multiple PDF files sequentially with progress reporting and cancellation support."""
    results: list[UnlockResult] = []
    total = len(tasks)

    for index, task in enumerate(tasks, start=1):
        if cancel_event is not None and cancel_event.is_set():
            cancelled_res = UnlockResult(
                source_path=task.source_path,
                output_path=None,
                status=UnlockStatus.CANCELLED,
                message="使用者已取消",
            )
            results.append(cancelled_res)
            if on_progress is not None:
                on_progress(index, total, cancelled_res)
            continue

        effective_password = (
            task.password if (task.password is not None and task.password != "") else global_password
        )
        result = unlock_pdf(
            source_path=task.source_path,
            password=effective_password,
            output_dir=output_dir,
            suffix=suffix,
            overwrite=overwrite,
            skip_already_unlocked=skip_already_unlocked,
        )
        results.append(result)
        if on_progress is not None:
            on_progress(index, total, result)

    return results


def discover_pdfs_in_folder(folder: str | Path, recursive: bool = True) -> list[Path]:
    """Find all .pdf files inside a folder, sorted stably."""
    root = Path(folder)
    if not root.exists() or not root.is_dir():
        return []
    iterator: Iterable[Path] = root.rglob("*") if recursive else root.iterdir()
    pdfs = [p for p in iterator if p.is_file() and p.suffix.lower() == ".pdf"]
    return sorted(pdfs, key=lambda p: str(p).lower())


def expand_input_paths(
    paths: Iterable[str | Path],
    recursive: bool = True,
) -> tuple[list[Path], int]:
    """Expand mixed dropped/CLI files and folders into unique PDF paths.

    Returns ``(pdf_paths, ignored_non_pdf_count)``.
    """
    pdfs: list[Path] = []
    seen: set[Path] = set()
    ignored = 0

    for raw in paths:
        item = Path(raw)
        if not item.exists():
            ignored += 1
            continue
        if item.is_dir():
            for found in discover_pdfs_in_folder(item, recursive=recursive):
                resolved = found.resolve()
                if resolved not in seen:
                    seen.add(resolved)
                    pdfs.append(resolved)
        elif item.is_file():
            if item.suffix.lower() == ".pdf":
                resolved = item.resolve()
                if resolved not in seen:
                    seen.add(resolved)
                    pdfs.append(resolved)
            else:
                ignored += 1
        else:
            ignored += 1

    return pdfs, ignored
