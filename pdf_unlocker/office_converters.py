"""Pure-Python PDF to Excel (.xlsx) and PowerPoint (.pptx) batch converters.

Both converters generate standards-compliant ISO/IEC 29500 OpenXML archives
using only Python's standard library (``zipfile`` + XML) and ``pypdf`` with
our Windows CNG AES decryption backend — zero third-party native DLLs required.
"""

from __future__ import annotations

import os
import re
import subprocess
import sys
import tempfile
import threading
import zipfile
from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from typing import Callable, Sequence
from xml.sax.saxutils import escape as xml_escape

from pdf_unlocker.cng_aes import ensure_aes_provider

ensure_aes_provider()

from pypdf import PdfReader
from pypdf.errors import DependencyError, FileNotDecryptedError, PdfReadError

from pdf_unlocker.engine import UnlockStatus, unlock_pdf
from pdf_unlocker.word_converter import (
    ConvertResult,
    ConvertStatus,
    ConvertTask,
    _detect_image_info,
    _sanitize_xml_text,
)


class ExcelSheetMode(Enum):
    """How PDF pages map to Excel worksheets."""

    PER_PAGE = "per_page"  # One worksheet per PDF page
    SINGLE_SHEET = "single_sheet"  # Merge all pages into one worksheet


class SlideAspectRatio(Enum):
    """Target PowerPoint slide aspect ratio."""

    AUTO = "auto"  # Match exact first PDF page aspect ratio
    WIDESCREEN_16_9 = "16:9"
    STANDARD_4_3 = "4:3"


class PptLayoutMode(Enum):
    """How PDF pages are converted into PowerPoint slides."""

    VISUAL_EXACT = "visual_exact"  # 100% pixel-exact original layout via Windows.Data.Pdf
    EDITABLE_POSITIONED = "editable_positioned"  # Editable text boxes positioned at original PDF (x, y)


def build_converted_output_path(
    source_path: Path,
    extension: str,
    output_dir: Path | None = None,
) -> Path:
    """Compute a collision-safe output path for any target extension (e.g. '.xlsx', '.pptx')."""
    ext = extension if extension.startswith(".") else f".{extension}"
    target_dir = output_dir if output_dir is not None else source_path.parent
    stem = source_path.stem
    candidate = target_dir / f"{stem}{ext}"
    if not candidate.exists():
        return candidate

    counter = 1
    while True:
        candidate = target_dir / f"{stem} ({counter}){ext}"
        if not candidate.exists():
            return candidate
        counter += 1


def _open_and_decrypt_pdf(
    src: Path,
    password: str,
) -> tuple[PdfReader | None, ConvertResult | None]:
    """Open and decrypt a PDF; returns (reader, None) or (None, error_result)."""
    if not src.exists() or not src.is_file():
        return None, ConvertResult(
            source_path=src,
            output_path=None,
            status=ConvertStatus.ERROR,
            message="找不到來源 PDF 檔案",
        )

    try:
        reader = PdfReader(str(src))
    except PdfReadError as exc:
        return None, ConvertResult(
            source_path=src,
            output_path=None,
            status=ConvertStatus.ERROR,
            message=f"PDF 損毀或無法解析：{exc}",
        )
    except Exception as exc:  # noqa: BLE001
        return None, ConvertResult(
            source_path=src,
            output_path=None,
            status=ConvertStatus.ERROR,
            message=f"開啟檔案失敗：{exc}",
        )

    if reader.is_encrypted:
        decrypted = False
        try:
            if password and reader.decrypt(password) != 0:
                decrypted = True
            if not decrypted and reader.decrypt("") != 0:
                decrypted = True
        except DependencyError as exc:
            return None, ConvertResult(
                source_path=src,
                output_path=None,
                status=ConvertStatus.ERROR,
                message=f"缺少解密套件：{exc}",
            )
        except Exception as exc:  # noqa: BLE001
            return None, ConvertResult(
                source_path=src,
                output_path=None,
                status=ConvertStatus.ERROR,
                message=f"解密失敗：{exc}",
            )

        if not decrypted:
            if not password:
                return None, ConvertResult(
                    source_path=src,
                    output_path=None,
                    status=ConvertStatus.NEEDS_PASSWORD,
                    message="此 PDF 需要開啟密碼才能轉換",
                )
            return None, ConvertResult(
                source_path=src,
                output_path=None,
                status=ConvertStatus.WRONG_PASSWORD,
                message="密碼錯誤，無法解密轉換",
            )

    try:
        _ = len(reader.pages)
    except FileNotDecryptedError:
        return None, ConvertResult(
            source_path=src,
            output_path=None,
            status=ConvertStatus.WRONG_PASSWORD,
            message="密碼驗證未通過，無法讀取頁面",
        )

    return reader, None


# ═════════════════════════════════════════════════════════════════════════════
# 1. PDF -> Excel (.xlsx) Converter
# ═════════════════════════════════════════════════════════════════════════════

_INVALID_SHEET_CHARS_RE = re.compile(r"[:\\/?*\[\]]")
_NUMERIC_RE = re.compile(r"^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$")


def _col_index_to_letter(col_idx_1based: int) -> str:
    """Convert 1-based column index to Excel letters (1 -> A, 27 -> AA)."""
    letters: list[str] = []
    n = col_idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def _sanitize_sheet_name(name: str, existing: set[str]) -> str:
    cleaned = _INVALID_SHEET_CHARS_RE.sub("_", name).strip().strip("'")
    if not cleaned:
        cleaned = "Sheet"
    base = cleaned[:31]
    candidate = base
    counter = 1
    while candidate.lower() in existing:
        suffix = f"_{counter}"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        counter += 1
    existing.add(candidate.lower())
    return candidate


def _try_parse_number(text: str) -> str | None:
    """Return canonical numeric string if cell text is a pure number, else None."""
    stripped = text.strip()
    if not stripped or len(stripped) > 20:
        return None
    # Avoid stripping leading zeros from IDs / zip codes like "00123"
    if len(stripped) > 1 and stripped.startswith("0") and not stripped.startswith("0."):
        return None
    if _NUMERIC_RE.match(stripped):
        return stripped.replace(",", "")
    return None


def _extract_table_rows_from_page(page) -> list[list[str]]:
    """Extract coordinate-aligned tabular rows from a PDF page using pypdf visitor_text."""
    spans: list[tuple[float, float, str, float]] = []

    def visitor(text: str, _cm, tm, _font_dict, font_size: float) -> None:
        if not text:
            return
        cleaned = _sanitize_xml_text(text)
        if not cleaned.strip():
            return
        x_pos = float(tm[4]) if tm and len(tm) >= 6 else 0.0
        y_pos = float(tm[5]) if tm and len(tm) >= 6 else 0.0
        size = float(font_size) if font_size and font_size > 0 else 10.0
        spans.append((x_pos, y_pos, cleaned.strip(), size))

    try:
        fallback_text = page.extract_text(visitor_text=visitor) or ""
    except Exception:  # noqa: BLE001
        fallback_text = page.extract_text() or ""
        spans.clear()

    if not spans:
        rows: list[list[str]] = []
        for raw_line in _sanitize_xml_text(fallback_text).splitlines():
            line = raw_line.strip()
            if not line:
                continue
            cells = [c.strip() for c in re.split(r"\t+|\s{2,}", line) if c.strip()]
            if cells:
                rows.append(cells)
        return rows

    # 1. Group spans into visual rows by Y coordinate (PDF Y grows upward, so descending = top->bottom)
    spans.sort(key=lambda item: (-item[1], item[0]))
    raw_rows: list[list[tuple[float, str, float]]] = []
    row_ys: list[float] = []

    for x_pos, y_pos, text, size in spans:
        placed = False
        tol = max(2.5, size * 0.4)
        for idx, ry in enumerate(row_ys):
            if abs(y_pos - ry) <= tol:
                raw_rows[idx].append((x_pos, text, size))
                placed = True
                break
        if not placed:
            row_ys.append(y_pos)
            raw_rows.append([(x_pos, text, size)])

    # 2. Within each row, sort left-to-right and merge very close fragments in the same cell
    merged_rows: list[list[tuple[float, str]]] = []
    for row_items in raw_rows:
        row_items.sort(key=lambda item: item[0])
        cells: list[tuple[float, str]] = []
        last_end_x: float | None = None
        for x_pos, text, size in row_items:
            est_width = max(size * 0.52 * len(text), size * 0.6)
            if (
                cells
                and last_end_x is not None
                and (x_pos - last_end_x) < max(6.0, size * 0.9)
            ):
                prev_x, prev_text = cells[-1]
                sep = "" if (x_pos - last_end_x) < size * 0.25 else " "
                cells[-1] = (prev_x, f"{prev_text}{sep}{text}")
                last_end_x = max(last_end_x, x_pos + est_width)
            else:
                # Also split multi-space separated tokens inside a single PDF text run
                sub_parts = [p.strip() for p in re.split(r"\t+|\s{2,}", text) if p.strip()]
                if len(sub_parts) > 1:
                    step = est_width / len(sub_parts)
                    for part_idx, part in enumerate(sub_parts):
                        cells.append((x_pos + part_idx * step, part))
                else:
                    cells.append((x_pos, text))
                last_end_x = x_pos + est_width
        if cells:
            merged_rows.append(cells)

    if not merged_rows:
        return []

    # 3. Cluster cell X anchors into column buckets so columns align cleanly across rows
    all_xs = sorted(x for row in merged_rows for x, _ in row)
    col_anchors: list[float] = []
    cluster_tol = 18.0
    for x in all_xs:
        if not col_anchors or abs(x - col_anchors[-1]) > cluster_tol:
            col_anchors.append(x)
        else:
            # Running average keeps anchor centered
            col_anchors[-1] = (col_anchors[-1] * 0.8) + (x * 0.2)

    # Cap pathological anchor explosion on dense paragraphs
    use_column_alignment = 1 < len(col_anchors) <= 24

    final_rows: list[list[str]] = []
    for row in merged_rows:
        if not use_column_alignment:
            final_rows.append([text for _, text in row])
            continue

        grid: dict[int, str] = {}
        for x, text in row:
            best_col = min(range(len(col_anchors)), key=lambda i: abs(col_anchors[i] - x))
            if best_col in grid:
                grid[best_col] = f"{grid[best_col]} {text}"
            else:
                grid[best_col] = text
        max_col = max(grid.keys())
        final_rows.append([grid.get(c, "") for c in range(max_col + 1)])

    return final_rows


def _estimate_display_width(text: str) -> float:
    """Estimate Excel column character width (CJK chars count as ~2)."""
    width = 0.0
    for ch in text:
        width += 2.0 if ord(ch) > 127 else 1.0
    return width


def _build_worksheet_xml(rows: list[list[str]], highlight_header: bool = True) -> str:
    max_cols = max((len(r) for r in rows), default=1)
    col_widths = [10.0] * max_cols
    for r in rows:
        for idx, val in enumerate(r):
            col_widths[idx] = max(col_widths[idx], min(55.0, _estimate_display_width(val) + 3.0))

    cols_xml = "".join(
        f'<col min="{i + 1}" max="{i + 1}" width="{w:.1f}" customWidth="1"/>'
        for i, w in enumerate(col_widths)
    )

    row_xml_parts: list[str] = []
    for row_idx, row in enumerate(rows, start=1):
        is_header = highlight_header and row_idx == 1 and len(rows) > 1
        style_id = 1 if is_header else 2
        cell_parts: list[str] = []
        for col_idx, raw_val in enumerate(row, start=1):
            val = _sanitize_xml_text(raw_val)
            ref = f"{_col_index_to_letter(col_idx)}{row_idx}"
            if not val:
                cell_parts.append(f'<c r="{ref}" s="{style_id}"/>')
                continue
            num_val = None if is_header else _try_parse_number(val)
            if num_val is not None:
                cell_parts.append(f'<c r="{ref}" s="{style_id}" t="n"><v>{num_val}</v></c>')
            else:
                escaped = xml_escape(val)
                cell_parts.append(
                    f'<c r="{ref}" s="{style_id}" t="inlineStr">'
                    f'<is><t xml:space="preserve">{escaped}</t></is></c>'
                )
        row_xml_parts.append(f'<row r="{row_idx}">{"".join(cell_parts)}</row>')

    if not row_xml_parts:
        row_xml_parts.append('<row r="1"><c r="A1" t="inlineStr"><is><t/></is></c></row>')

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"<cols>{cols_xml}</cols>"
        f"<sheetData>{''.join(row_xml_parts)}</sheetData>"
        "</worksheet>"
    )


def _write_xlsx_package(
    sheets: list[tuple[str, list[list[str]]]],
    destination: Path,
    *,
    highlight_header: bool = True,
) -> None:
    """Write a standards-compliant OpenXML .xlsx workbook atomically."""
    destination.parent.mkdir(parents=True, exist_ok=True)
    if not sheets:
        sheets = [("Sheet1", [[""]])]

    used_names: set[str] = set()
    clean_sheets = [(_sanitize_sheet_name(name, used_names), rows) for name, rows in sheets]

    # 1. [Content_Types].xml
    sheet_overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, len(clean_sheets) + 1)
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        + sheet_overrides
        + "</Types>"
    )

    # 2. _rels/.rels
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    # 3. xl/workbook.xml & xl/_rels/workbook.xml.rels
    wb_sheets_xml = "".join(
        f'<sheet name="{xml_escape(name)}" sheetId="{i}" r:id="rId{i}"/>'
        for i, (name, _) in enumerate(clean_sheets, start=1)
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{wb_sheets_xml}</sheets>"
        "</workbook>"
    )

    wb_rels_parts = [
        f'<Relationship Id="rId{i}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        f'Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, len(clean_sheets) + 1)
    ]
    wb_rels_parts.append(
        f'<Relationship Id="rId{len(clean_sheets) + 1}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )
    wb_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(wb_rels_parts)
        + "</Relationships>"
    )

    # 4. xl/styles.xml (style 0=default, 1=header bold blue fill + border, 2=data cell + border)
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Microsoft JhengHei"/></font>'
        '<font><b/><sz val="11"/><color rgb="FF1E3A8A"/><name val="Microsoft JhengHei"/></font>'
        "</fonts>"
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDBEAFE"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        '<border>'
        '<left style="thin"><color rgb="FFD1D5DB"/></left>'
        '<right style="thin"><color rgb="FFD1D5DB"/></right>'
        '<top style="thin"><color rgb="FFD1D5DB"/></top>'
        '<bottom style="thin"><color rgb="FFD1D5DB"/></bottom>'
        "<diagonal/>"
        "</border>"
        "</borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="3">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
        '<alignment vertical="center" wrapText="1"/></xf>'
        "</cellXfs>"
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>"
    )

    fd, tmp_name = tempfile.mkstemp(
        prefix=".pdf_to_xlsx_",
        suffix=".tmp",
        dir=str(destination.parent),
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
            zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
            zf.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
            zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml.encode("utf-8"))
            zf.writestr("xl/styles.xml", styles_xml.encode("utf-8"))
            for i, (_, rows) in enumerate(clean_sheets, start=1):
                ws_xml = _build_worksheet_xml(rows, highlight_header=highlight_header)
                zf.writestr(f"xl/worksheets/sheet{i}.xml", ws_xml.encode("utf-8"))

        os.replace(tmp_path, destination)
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise


def convert_pdf_to_excel(
    source_path: str | Path,
    password: str = "",
    output_dir: str | Path | None = None,
    sheet_mode: ExcelSheetMode = ExcelSheetMode.PER_PAGE,
    highlight_header: bool = True,
) -> ConvertResult:
    """Convert a single PDF (encrypted or unencrypted) to an Excel (.xlsx) workbook."""
    src = Path(source_path)
    out_dir = Path(output_dir) if output_dir else None

    reader, err_result = _open_and_decrypt_pdf(src, password)
    if err_result is not None or reader is None:
        return err_result  # type: ignore[return-value]

    destination = build_converted_output_path(src, ".xlsx", out_dir)
    try:
        pages = list(reader.pages)
        sheets: list[tuple[str, list[list[str]]]] = []
        total_rows = 0

        if sheet_mode == ExcelSheetMode.SINGLE_SHEET:
            merged: list[list[str]] = []
            for idx, page in enumerate(pages, start=1):
                page_rows = _extract_table_rows_from_page(page)
                if idx > 1 and merged and page_rows:
                    merged.append([f"--- 第 {idx} 頁 ---"])
                merged.extend(page_rows)
            total_rows = len(merged)
            sheets.append(("PDF 內容", merged or [[""]]))
        else:
            for idx, page in enumerate(pages, start=1):
                page_rows = _extract_table_rows_from_page(page)
                total_rows += len(page_rows)
                sheets.append((f"第 {idx} 頁", page_rows or [[""]]))

        _write_xlsx_package(sheets, destination, highlight_header=highlight_header)
        return ConvertResult(
            source_path=src,
            output_path=destination,
            status=ConvertStatus.SUCCESS,
            message=f"轉換成功（共 {len(pages)} 頁、{total_rows} 列）",
            pages_converted=len(pages),
            engine_used="builtin_xlsx",
        )
    except Exception as exc:  # noqa: BLE001
        return ConvertResult(
            source_path=src,
            output_path=None,
            status=ConvertStatus.ERROR,
            message=f"轉換為 Excel 失敗：{exc}",
        )


def convert_batch_to_excel(
    tasks: Sequence[ConvertTask],
    global_password: str = "",
    output_dir: str | Path | None = None,
    sheet_mode: ExcelSheetMode = ExcelSheetMode.PER_PAGE,
    highlight_header: bool = True,
    on_progress: Callable[[int, int, ConvertResult], None] | None = None,
    cancel_event: threading.Event | None = None,
) -> list[ConvertResult]:
    """Convert multiple PDF files to Excel (.xlsx) sequentially with progress & cancellation."""
    results: list[ConvertResult] = []
    total = len(tasks)

    for index, task in enumerate(tasks, start=1):
        if cancel_event is not None and cancel_event.is_set():
            cancelled = ConvertResult(
                source_path=task.source_path,
                output_path=None,
                status=ConvertStatus.CANCELLED,
                message="使用者已取消",
            )
            results.append(cancelled)
            if on_progress is not None:
                on_progress(index, total, cancelled)
            continue

        effective_pw = (
            task.password if (task.password is not None and task.password != "") else global_password
        )
        res = convert_pdf_to_excel(
            source_path=task.source_path,
            password=effective_pw,
            output_dir=output_dir,
            sheet_mode=sheet_mode,
            highlight_header=highlight_header,
        )
        results.append(res)
        if on_progress is not None:
            on_progress(index, total, res)

    return results


# ═════════════════════════════════════════════════════════════════════════════
# 2. PDF -> PowerPoint (.pptx) Converter
# ═════════════════════════════════════════════════════════════════════════════


@dataclass
class _SlideImage:
    rel_id: str
    media_name: str
    content_type: str
    data: bytes
    width_px: int
    height_px: int


@dataclass
class _PositionedTextBox:
    x_emu: int
    y_emu: int
    cx_emu: int
    cy_emu: int
    lines: list[str]
    font_size_hundredths: int
    bold: bool = False


@dataclass
class _SlideContent:
    # Full-bleed rendered page image (VISUAL_EXACT mode)
    full_page_image: _SlideImage | None = None
    # Coordinate-positioned editable text boxes + extracted images (EDITABLE_POSITIONED mode)
    text_boxes: list[_PositionedTextBox] | None = None
    images: list[_SlideImage] | None = None

    def all_images(self) -> list[_SlideImage]:
        out: list[_SlideImage] = []
        if self.full_page_image is not None:
            out.append(self.full_page_image)
        if self.images:
            out.extend(self.images)
        return out


def _resolve_slide_dimensions_emu(
    pages: list,
    aspect_ratio: SlideAspectRatio,
) -> tuple[int, int]:
    """Return (slide_cx_emu, slide_cy_emu) matching exact PDF page ratio in AUTO mode."""
    if aspect_ratio == SlideAspectRatio.WIDESCREEN_16_9:
        return (12192000, 6858000)  # 13.333" x 7.5"
    if aspect_ratio == SlideAspectRatio.STANDARD_4_3:
        return (9144000, 6858000)  # 10" x 7.5"

    # AUTO: match the exact aspect ratio of the first PDF page so there is zero distortion/padding
    if pages:
        try:
            box = pages[0].mediabox
            w = float(box.width)
            h = float(box.height)
            if w > 0 and h > 0:
                if w >= h:
                    # Landscape: normalize height to 7.5" (6,858,000 EMU), scale width proportionally
                    target_h = 6858000
                    target_w = int(round(target_h * (w / h)))
                    target_w = max(4572000, min(18288000, target_w))
                    return (target_w, target_h)
                # Portrait: normalize height to 10" (9,144,000 EMU), scale width proportionally
                target_h = 9144000
                target_w = int(round(target_h * (w / h)))
                target_w = max(4572000, min(12192000, target_w))
                return (target_w, target_h)
        except Exception:  # noqa: BLE001
            pass
    return (12192000, 6858000)


def _render_pdf_pages_with_winrt(
    pdf_path: Path,
    render_scale: float = 2.2,
    max_width_px: int = 2400,
    timeout_sec: int = 180,
) -> list[tuple[bytes, int, int]]:
    """Render every page of an unencrypted PDF to high-DPI PNG bytes via Windows.Data.Pdf."""
    if sys.platform != "win32":
        raise RuntimeError("Windows 原生 PDF 渲染僅支援 Windows 平台")

    with tempfile.TemporaryDirectory(prefix="pdf_winrt_png_") as tmp_dir:
        out_dir = Path(tmp_dir)
        pdf_str = str(pdf_path.resolve()).replace("'", "''")
        out_str = str(out_dir.resolve()).replace("'", "''")

        ps_script = f"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
[Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime] | Out-Null
[Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.Streams.DataWriter, Windows.Storage.Streams, ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.Streams.DataReader, Windows.Storage.Streams, ContentType=WindowsRuntime] | Out-Null

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
}})[0]
$asTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'
}})[0]

function Await($op, $type) {{
    $t = $asTaskGeneric.MakeGenericMethod($type).Invoke($null, @($op))
    $t.Wait()
    return $t.Result
}}
function AwaitAction($act) {{
    $t = $asTaskAction.Invoke($null, @($act))
    $t.Wait()
}}

$pdfBytes = [System.IO.File]::ReadAllBytes('{pdf_str}')
$inStream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
$writer = New-Object Windows.Storage.Streams.DataWriter($inStream.GetOutputStreamAt(0))
$writer.WriteBytes($pdfBytes)
$null = Await ($writer.StoreAsync()) ([uint32])
$null = Await ($writer.FlushAsync()) ([bool])
$writer.DetachStream() | Out-Null
$inStream.Seek(0)

$pdf = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromStreamAsync($inStream)) ([Windows.Data.Pdf.PdfDocument])
$count = [int]$pdf.PageCount
for ($i = 0; $i -lt $count; $i++) {{
    $page = $pdf.GetPage([uint32]$i)
    try {{
        $destW = [uint32][math]::Min({max_width_px}, [math]::Max(800, [math]::Round($page.Size.Width * {render_scale})))
        $opts = New-Object Windows.Data.Pdf.PdfPageRenderOptions
        $opts.DestinationWidth = $destW
        $outStream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
        try {{
            AwaitAction ($page.RenderToStreamAsync($outStream, $opts))
            $outSize = [uint32]$outStream.Size
            $reader = New-Object Windows.Storage.Streams.DataReader($outStream.GetInputStreamAt(0))
            try {{
                $null = Await ($reader.LoadAsync($outSize)) ([uint32])
                $pngBytes = New-Object byte[] $outSize
                $reader.ReadBytes($pngBytes)
                $fileName = ('page_{{0:D5}}.png' -f $i)
                [System.IO.File]::WriteAllBytes((Join-Path '{out_str}' $fileName), $pngBytes)
            }} finally {{ $reader.Dispose() }}
        }} finally {{ $outStream.Dispose() }}
    }} finally {{ $page.Dispose() }}
}}
$inStream.Dispose()
"""
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        proc = subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-Command",
                ps_script,
            ],
            capture_output=True,
            text=True,
            timeout=timeout_sec,
            creationflags=creationflags,
        )
        if proc.returncode != 0:
            err = (proc.stderr or proc.stdout or "").strip()
            raise RuntimeError(err or f"Windows PDF 渲染失敗（退出碼 {proc.returncode}）")

        png_files = sorted(out_dir.glob("page_*.png"))
        if not png_files:
            raise RuntimeError("Windows PDF 渲染未產出任何頁面影像")

        rendered: list[tuple[bytes, int, int]] = []
        for png_file in png_files:
            data = png_file.read_bytes()
            info = _detect_image_info(data, png_file.name)
            w_px, h_px = (info[2], info[3]) if info else (1920, 1080)
            rendered.append((data, w_px, h_px))
        return rendered


def _extract_positioned_text_boxes(
    page,
    slide_cx: int,
    slide_cy: int,
) -> list[_PositionedTextBox]:
    """Extract editable text boxes mapped to their real original PDF (x, y) coordinates."""
    try:
        box = page.mediabox
        page_w = float(box.width) or 595.0
        page_h = float(box.height) or 842.0
    except Exception:  # noqa: BLE001
        page_w, page_h = 595.0, 842.0

    # Fit PDF page coordinate space inside slide preserving aspect ratio
    scale_emu = min(slide_cx / page_w, slide_cy / page_h)
    offset_x = int((slide_cx - page_w * scale_emu) / 2)
    offset_y = int((slide_cy - page_h * scale_emu) / 2)

    # 1 pt = 12700 EMU; compute how PDF font points scale onto the slide
    pt_scale = scale_emu / 12700.0

    raw_spans: list[tuple[float, float, str, float]] = []

    def visitor(text: str, _cm, tm, _font_dict, font_size: float) -> None:
        if not text:
            return
        cleaned = _sanitize_xml_text(text)
        if not cleaned.strip():
            return
        x = float(tm[4]) if tm and len(tm) >= 6 else 40.0
        y = float(tm[5]) if tm and len(tm) >= 6 else page_h - 60.0
        sz = float(font_size) if font_size and font_size > 0 else 12.0
        raw_spans.append((x, y, cleaned, sz))

    try:
        fallback = page.extract_text(visitor_text=visitor) or ""
    except Exception:  # noqa: BLE001
        fallback = page.extract_text() or ""
        raw_spans.clear()

    if not raw_spans:
        lines = [ln.strip() for ln in _sanitize_xml_text(fallback).splitlines() if ln.strip()]
        if not lines:
            return []
        margin = int(slide_cx * 0.06)
        return [
            _PositionedTextBox(
                x_emu=margin,
                y_emu=int(slide_cy * 0.08),
                cx_emu=slide_cx - 2 * margin,
                cy_emu=int(slide_cy * 0.84),
                lines=lines,
                font_size_hundredths=1600,
            )
        ]

    # 1. Group spans into visual lines by Y coordinate (top-to-bottom)
    raw_spans.sort(key=lambda s: (-s[1], s[0]))
    lines_data: list[tuple[float, float, float, str, float]] = []  # (x_min, x_end, y, text, max_sz)

    for x, y, text, sz in raw_spans:
        stripped = text.strip()
        if not stripped:
            continue
        est_w = max(sz * 0.58 * len(stripped), sz * 0.8)
        merged = False
        for i in range(len(lines_data) - 1, max(-1, len(lines_data) - 6), -1):
            lx0, lx1, ly, ltxt, lsz = lines_data[i]
            if abs(y - ly) <= max(2.5, lsz * 0.4) and (x - lx1) <= max(18.0, lsz * 1.8):
                sep = "" if (x - lx1) < lsz * 0.25 else " "
                lines_data[i] = (
                    min(lx0, x),
                    max(lx1, x + est_w),
                    ly,
                    f"{ltxt}{sep}{stripped}",
                    max(lsz, sz),
                )
                merged = True
                break
        if not merged:
            lines_data.append((x, x + est_w, y, stripped, sz))

    # 2. Group consecutive lines with similar left X & font size into paragraph blocks
    blocks: list[dict] = []
    for x0, x1, y, text, sz in lines_data:
        appended = False
        for blk in reversed(blocks[-5:]):
            y_gap = blk["last_y"] - y
            if (
                abs(x0 - blk["x0"]) <= max(16.0, sz * 1.4)
                and 0 < y_gap <= sz * 2.1
                and abs(sz - blk["sz"]) <= max(2.5, blk["sz"] * 0.22)
            ):
                blk["lines"].append(text)
                blk["x1"] = max(blk["x1"], x1)
                blk["last_y"] = y
                appended = True
                break
        if not appended:
            blocks.append(
                {
                    "x0": x0,
                    "x1": x1,
                    "top_y": y,
                    "last_y": y,
                    "sz": sz,
                    "lines": [text],
                }
            )

    sorted_sizes = sorted(b["sz"] for b in blocks)
    median_sz = sorted_sizes[len(sorted_sizes) // 2] if sorted_sizes else 12.0

    result_boxes: list[_PositionedTextBox] = []
    for blk in blocks:
        pdf_x = max(0.0, min(page_w - 20.0, blk["x0"]))
        # PDF baseline Y is at bottom of glyphs; shift up by ~1.05 * font size for top-left corner
        pdf_top = max(0.0, page_h - (blk["top_y"] + blk["sz"] * 1.05))
        pdf_w = max(blk["x1"] - blk["x0"] + blk["sz"] * 2.0, 90.0)
        pdf_w = min(pdf_w, page_w - pdf_x)
        pdf_h = max(
            (blk["top_y"] - blk["last_y"]) + blk["sz"] * 1.85,
            blk["sz"] * 1.65 * len(blk["lines"]),
        )
        pdf_h = min(pdf_h, page_h - pdf_top)

        x_emu = max(0, offset_x + int(pdf_x * scale_emu))
        y_emu = max(0, offset_y + int(pdf_top * scale_emu))
        cx_emu = max(457200, min(slide_cx - x_emu, int(pdf_w * scale_emu)))
        cy_emu = max(274320, min(slide_cy - y_emu, int(pdf_h * scale_emu)))

        scaled_pt = max(8.0, min(48.0, blk["sz"] * pt_scale))
        is_bold = blk["sz"] >= median_sz * 1.25 and len(blk["lines"]) <= 2

        result_boxes.append(
            _PositionedTextBox(
                x_emu=x_emu,
                y_emu=y_emu,
                cx_emu=cx_emu,
                cy_emu=cy_emu,
                lines=blk["lines"],
                font_size_hundredths=int(round(scaled_pt * 100)),
                bold=is_bold,
            )
        )

    return result_boxes


def _build_textbox_xml(
    shape_id: int,
    name: str,
    x: int,
    y: int,
    cx: int,
    cy: int,
    lines: list[str],
    *,
    font_size_hundredths: int = 1800,
    bold: bool = False,
    color_hex: str = "1E293B",
) -> str:
    para_xmls: list[str] = []
    for line in lines:
        cleaned = _sanitize_xml_text(line)
        if not cleaned:
            para_xmls.append('<a:p><a:endParaRPr lang="zh-TW"/></a:p>')
            continue
        b_attr = ' b="1"' if bold else ""
        escaped = xml_escape(cleaned)
        para_xmls.append(
            "<a:p>"
            '<a:pPr><a:spcAft><a:spcPts val="300"/></a:spcAft></a:pPr>'
            "<a:r>"
            f'<a:rPr lang="zh-TW" sz="{font_size_hundredths}"{b_attr} dirty="0">'
            f'<a:solidFill><a:srgbClr val="{color_hex}"/></a:solidFill>'
            '<a:latin typeface="Calibri"/>'
            '<a:ea typeface="Microsoft JhengHei"/>'
            "</a:rPr>"
            f"<a:t>{escaped}</a:t>"
            "</a:r>"
            "</a:p>"
        )

    if not para_xmls:
        para_xmls.append('<a:p><a:endParaRPr lang="zh-TW"/></a:p>')

    return (
        "<p:sp>"
        "<p:nvSpPr>"
        f'<p:cNvPr id="{shape_id}" name="{xml_escape(name)}"/>'
        '<p:cNvSpPr txBox="1"/>'
        "<p:nvPr/>"
        "</p:nvSpPr>"
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "<a:noFill/>"
        "</p:spPr>"
        "<p:txBody>"
        '<a:bodyPr wrap="square" lIns="45720" tIns="22860" rIns="45720" bIns="22860">'
        "<a:normAutofit/>"
        "</a:bodyPr>"
        "<a:lstStyle/>"
        + "".join(para_xmls)
        + "</p:txBody>"
        "</p:sp>"
    )


def _build_slide_picture_xml(
    shape_id: int,
    img: _SlideImage,
    x: int,
    y: int,
    cx: int,
    cy: int,
) -> str:
    return (
        "<p:pic>"
        "<p:nvPicPr>"
        f'<p:cNvPr id="{shape_id}" name="{xml_escape(img.media_name)}"/>'
        '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
        "<p:nvPr/>"
        "</p:nvPicPr>"
        "<p:blipFill>"
        f'<a:blip r:embed="{img.rel_id}"/>'
        "<a:stretch><a:fillRect/></a:stretch>"
        "</p:blipFill>"
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</p:spPr>"
        "</p:pic>"
    )


def _fit_box(w_px: int, h_px: int, max_cx: int, max_cy: int) -> tuple[int, int]:
    emu_per_px = 9525
    raw_cx = max(1, w_px * emu_per_px)
    raw_cy = max(1, h_px * emu_per_px)
    scale = min(max_cx / raw_cx, max_cy / raw_cy)
    return max(91440, int(raw_cx * scale)), max(91440, int(raw_cy * scale))


def _build_slide_xml(slide: _SlideContent, slide_cx: int, slide_cy: int) -> str:
    shapes: list[str] = []
    next_id = 2

    if slide.full_page_image is not None:
        img = slide.full_page_image
        pic_cx, pic_cy = _fit_box(img.width_px, img.height_px, slide_cx, slide_cy)
        pic_x = (slide_cx - pic_cx) // 2
        pic_y = (slide_cy - pic_cy) // 2
        shapes.append(_build_slide_picture_xml(next_id, img, pic_x, pic_y, pic_cx, pic_cy))
        next_id += 1
    else:
        # Place extracted images behind text boxes so text stays readable
        if slide.images:
            img = slide.images[0]
            if slide.text_boxes:
                max_w = int(slide_cx * 0.42)
                max_h = int(slide_cy * 0.45)
                pic_cx, pic_cy = _fit_box(img.width_px, img.height_px, max_w, max_h)
                pic_x = slide_cx - pic_cx - int(slide_cx * 0.05)
                pic_y = slide_cy - pic_cy - int(slide_cy * 0.05)
            else:
                pic_cx, pic_cy = _fit_box(img.width_px, img.height_px, slide_cx, slide_cy)
                pic_x = (slide_cx - pic_cx) // 2
                pic_y = (slide_cy - pic_cy) // 2
            shapes.append(_build_slide_picture_xml(next_id, img, pic_x, pic_y, pic_cx, pic_cy))
            next_id += 1

        for idx, tb in enumerate(slide.text_boxes or [], start=1):
            shapes.append(
                _build_textbox_xml(
                    next_id,
                    f"TextBox {idx}",
                    tb.x_emu,
                    tb.y_emu,
                    tb.cx_emu,
                    tb.cy_emu,
                    tb.lines,
                    font_size_hundredths=tb.font_size_hundredths,
                    bold=tb.bold,
                )
            )
            next_id += 1

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "<p:cSld>"
        '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        "<p:spTree>"
        "<p:nvGrpSpPr>"
        '<p:cNvPr id="1" name=""/>'
        "<p:cNvGrpSpPr/>"
        "<p:nvPr/>"
        "</p:nvGrpSpPr>"
        "<p:grpSpPr>"
        '<a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm>'
        "</p:grpSpPr>"
        + "".join(shapes)
        + "</p:spTree>"
        "</p:cSld>"
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        "</p:sld>"
    )


def _write_pptx_package(
    slides: list[_SlideContent],
    slide_cx: int,
    slide_cy: int,
    destination: Path,
) -> None:
    """Write a standards-compliant OpenXML .pptx presentation atomically."""
    destination.parent.mkdir(parents=True, exist_ok=True)
    if not slides:
        slides = [_SlideContent(text_boxes=[], images=[])]

    all_images: list[_SlideImage] = [img for s in slides for img in s.all_images()]

    # 1. [Content_Types].xml
    img_defaults: list[str] = []
    seen_exts: set[str] = set()
    for img in all_images:
        ext = img.media_name.rsplit(".", 1)[-1].lower()
        if ext not in seen_exts:
            seen_exts.add(ext)
            img_defaults.append(f'<Default Extension="{ext}" ContentType="{img.content_type}"/>')

    slide_overrides = "".join(
        f'<Override PartName="/ppt/slides/slide{i}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        for i in range(1, len(slides) + 1)
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(img_defaults)
        + '<Override PartName="/ppt/presentation.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
        + '<Override PartName="/ppt/slideMasters/slideMaster1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
        + '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
        + '<Override PartName="/ppt/theme/theme1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
        + slide_overrides
        + "</Types>"
    )

    # 2. _rels/.rels
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="ppt/presentation.xml"/>'
        "</Relationships>"
    )

    # 3. ppt/presentation.xml & ppt/_rels/presentation.xml.rels
    sld_id_entries = "".join(
        f'<p:sldId id="{256 + i}" r:id="rId{i + 1}"/>'
        for i in range(1, len(slides) + 1)
    )
    presentation_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f"<p:sldIdLst>{sld_id_entries}</p:sldIdLst>"
        f'<p:sldSz cx="{slide_cx}" cy="{slide_cy}"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        "</p:presentation>"
    )

    pres_rels_parts = [
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" '
        'Target="slideMasters/slideMaster1.xml"/>'
    ]
    for i in range(1, len(slides) + 1):
        pres_rels_parts.append(
            f'<Relationship Id="rId{i + 1}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
            f'Target="slides/slide{i}.xml"/>'
        )
    pres_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(pres_rels_parts)
        + "</Relationships>"
    )

    # 4. Slide Master, Layout, and Theme
    slide_master_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "<p:cSld>"
        '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
        "<p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        "</p:spTree>"
        "</p:cSld>"
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
        'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
        "</p:sldMaster>"
    )

    slide_master_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
        'Target="../slideLayouts/slideLayout1.xml"/>'
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" '
        'Target="../theme/theme1.xml"/>'
        "</Relationships>"
    )

    slide_layout_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">'
        '<p:cSld name="Blank">'
        "<p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        "</p:spTree>"
        "</p:cSld>"
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        "</p:sldLayout>"
    )

    slide_layout_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" '
        'Target="../slideMasters/slideMaster1.xml"/>'
        "</Relationships>"
    )

    theme_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">'
        "<a:themeElements>"
        '<a:clrScheme name="Office">'
        '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
        '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="1F2937"/></a:dk2>'
        '<a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>'
        '<a:accent1><a:srgbClr val="2563EB"/></a:accent1>'
        '<a:accent2><a:srgbClr val="059669"/></a:accent2>'
        '<a:accent3><a:srgbClr val="D97706"/></a:accent3>'
        '<a:accent4><a:srgbClr val="7C3AED"/></a:accent4>'
        '<a:accent5><a:srgbClr val="0891B2"/></a:accent5>'
        '<a:accent6><a:srgbClr val="DC2626"/></a:accent6>'
        '<a:hlink><a:srgbClr val="2563EB"/></a:hlink>'
        '<a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>'
        "</a:clrScheme>"
        '<a:fontScheme name="Office">'
        '<a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft JhengHei"/><a:cs typeface=""/></a:majorFont>'
        '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft JhengHei"/><a:cs typeface=""/></a:minorFont>'
        "</a:fontScheme>"
        '<a:fmtScheme name="Office">'
        '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
        '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
        '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
        '<a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
        "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>"
        "<a:effectStyle><a:effectLst/></a:effectStyle>"
        "<a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>"
        '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
        "</a:fmtScheme>"
        "</a:themeElements>"
        "</a:theme>"
    )

    fd, tmp_name = tempfile.mkstemp(
        prefix=".pdf_to_pptx_",
        suffix=".tmp",
        dir=str(destination.parent),
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
            zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
            zf.writestr("ppt/presentation.xml", presentation_xml.encode("utf-8"))
            zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels_xml.encode("utf-8"))
            zf.writestr("ppt/slideMasters/slideMaster1.xml", slide_master_xml.encode("utf-8"))
            zf.writestr(
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                slide_master_rels_xml.encode("utf-8"),
            )
            zf.writestr("ppt/slideLayouts/slideLayout1.xml", slide_layout_xml.encode("utf-8"))
            zf.writestr(
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                slide_layout_rels_xml.encode("utf-8"),
            )
            zf.writestr("ppt/theme/theme1.xml", theme_xml.encode("utf-8"))

            for idx, slide in enumerate(slides, start=1):
                slide_xml = _build_slide_xml(slide, slide_cx, slide_cy)
                zf.writestr(f"ppt/slides/slide{idx}.xml", slide_xml.encode("utf-8"))

                s_rels = [
                    '<Relationship Id="rId1" '
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
                    'Target="../slideLayouts/slideLayout1.xml"/>'
                ]
                for img in slide.all_images():
                    s_rels.append(
                        f'<Relationship Id="{img.rel_id}" '
                        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                        f'Target="../media/{img.media_name}"/>'
                    )
                s_rels_xml = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    + "".join(s_rels)
                    + "</Relationships>"
                )
                zf.writestr(f"ppt/slides/_rels/slide{idx}.xml.rels", s_rels_xml.encode("utf-8"))

            for img in all_images:
                zf.writestr(f"ppt/media/{img.media_name}", img.data)

        os.replace(tmp_path, destination)
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise


def convert_pdf_to_ppt(
    source_path: str | Path,
    password: str = "",
    output_dir: str | Path | None = None,
    aspect_ratio: SlideAspectRatio = SlideAspectRatio.AUTO,
    layout_mode: PptLayoutMode = PptLayoutMode.VISUAL_EXACT,
    include_images: bool = True,
) -> ConvertResult:
    """Convert a single PDF (encrypted or unencrypted) to a PowerPoint (.pptx)."""
    src = Path(source_path)
    out_dir = Path(output_dir) if output_dir else None

    reader, err_result = _open_and_decrypt_pdf(src, password)
    if err_result is not None or reader is None:
        return err_result  # type: ignore[return-value]

    destination = build_converted_output_path(src, ".pptx", out_dir)
    try:
        pages = list(reader.pages)
        slide_cx, slide_cy = _resolve_slide_dimensions_emu(pages, aspect_ratio)

        # 1. VISUAL_EXACT mode: 100% pixel-perfect layout via Windows native PDF renderer
        if layout_mode == PptLayoutMode.VISUAL_EXACT and sys.platform == "win32":
            temp_dir_obj: tempfile.TemporaryDirectory[str] | None = None
            try:
                render_pdf_path = src
                if reader.is_encrypted:
                    temp_dir_obj = tempfile.TemporaryDirectory(prefix="pdf_ppt_dec_")
                    unlock_res = unlock_pdf(
                        source_path=src,
                        password=password,
                        output_dir=Path(temp_dir_obj.name),
                        suffix="",
                        skip_already_unlocked=False,
                    )
                    if unlock_res.status != UnlockStatus.SUCCESS or unlock_res.output_path is None:
                        raise RuntimeError(unlock_res.message)
                    render_pdf_path = unlock_res.output_path

                rendered_pages = _render_pdf_pages_with_winrt(render_pdf_path)
                slides: list[_SlideContent] = []
                for idx, (png_data, w_px, h_px) in enumerate(rendered_pages, start=1):
                    slide_img = _SlideImage(
                        rel_id=f"rIdPage{idx}",
                        media_name=f"page{idx}.png",
                        content_type="image/png",
                        data=png_data,
                        width_px=w_px,
                        height_px=h_px,
                    )
                    slides.append(_SlideContent(full_page_image=slide_img))

                _write_pptx_package(slides, slide_cx, slide_cy, destination)
                return ConvertResult(
                    source_path=src,
                    output_path=destination,
                    status=ConvertStatus.SUCCESS,
                    message=f"轉換成功（高保真原排版，共 {len(slides)} 張投影片）",
                    pages_converted=len(slides),
                    engine_used="winrt_visual_pptx",
                )
            except Exception:  # noqa: BLE001
                # Fall through gracefully to coordinate-positioned editable mode
                pass
            finally:
                if temp_dir_obj is not None:
                    temp_dir_obj.cleanup()

        # 2. EDITABLE_POSITIONED mode: exact (x, y) positioned editable text boxes + images
        slides = []
        img_counter = 0

        for page in pages:
            text_boxes = _extract_positioned_text_boxes(page, slide_cx, slide_cy)
            slide_images: list[_SlideImage] = []
            if include_images:
                try:
                    page_images = list(page.images)
                except Exception:  # noqa: BLE001
                    page_images = []

                for img_file in page_images:
                    try:
                        raw = img_file.data
                        info = _detect_image_info(raw, getattr(img_file, "name", "image"))
                        if info is None:
                            continue
                        ext, content_type, w_px, h_px = info
                        img_counter += 1
                        slide_images.append(
                            _SlideImage(
                                rel_id=f"rIdImg{img_counter}",
                                media_name=f"image{img_counter}.{ext}",
                                content_type=content_type,
                                data=raw,
                                width_px=w_px,
                                height_px=h_px,
                            )
                        )
                        break
                    except Exception:  # noqa: BLE001
                        continue

            slides.append(_SlideContent(text_boxes=text_boxes, images=slide_images))

        _write_pptx_package(slides, slide_cx, slide_cy, destination)
        return ConvertResult(
            source_path=src,
            output_path=destination,
            status=ConvertStatus.SUCCESS,
            message=f"轉換成功（座標還原可編輯，共 {len(slides)} 張投影片）",
            pages_converted=len(slides),
            engine_used="positioned_editable_pptx",
        )
    except Exception as exc:  # noqa: BLE001
        return ConvertResult(
            source_path=src,
            output_path=None,
            status=ConvertStatus.ERROR,
            message=f"轉換為 PPT 失敗：{exc}",
        )


def convert_batch_to_ppt(
    tasks: Sequence[ConvertTask],
    global_password: str = "",
    output_dir: str | Path | None = None,
    aspect_ratio: SlideAspectRatio = SlideAspectRatio.AUTO,
    layout_mode: PptLayoutMode = PptLayoutMode.VISUAL_EXACT,
    include_images: bool = True,
    on_progress: Callable[[int, int, ConvertResult], None] | None = None,
    cancel_event: threading.Event | None = None,
) -> list[ConvertResult]:
    """Convert multiple PDF files to PowerPoint (.pptx) sequentially with progress & cancellation."""
    results: list[ConvertResult] = []
    total = len(tasks)

    for index, task in enumerate(tasks, start=1):
        if cancel_event is not None and cancel_event.is_set():
            cancelled = ConvertResult(
                source_path=task.source_path,
                output_path=None,
                status=ConvertStatus.CANCELLED,
                message="使用者已取消",
            )
            results.append(cancelled)
            if on_progress is not None:
                on_progress(index, total, cancelled)
            continue

        effective_pw = (
            task.password if (task.password is not None and task.password != "") else global_password
        )
        res = convert_pdf_to_ppt(
            source_path=task.source_path,
            password=effective_pw,
            output_dir=output_dir,
            aspect_ratio=aspect_ratio,
            layout_mode=layout_mode,
            include_images=include_images,
        )
        results.append(res)
        if on_progress is not None:
            on_progress(index, total, res)

    return results
