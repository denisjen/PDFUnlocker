"""Dual-engine PDF to Word (.docx) converter (Microsoft Word COM + Pure-Python OpenXML).

Designed to run with zero third-party native DLLs (no lxml/PyMuPDF required):
1. ``msword`` engine: Uses installed Microsoft Word via PowerShell COM automation
   for maximum layout/table fidelity. Encrypted PDFs are first decrypted to a
   temporary file using our CNG-backed PDF engine so Word never prompts.
2. ``builtin`` engine: 100% pure-Python OpenXML (.docx) generator using stdlib
   ``zipfile`` + ``pypdf`` text/heading/image extraction. Works offline on any
   machine even without Microsoft Word installed.
3. ``auto`` mode: Uses ``msword`` when available and falls back seamlessly to
   ``builtin`` if Microsoft Word is unavailable or fails.
"""

from __future__ import annotations

import os
import re
import struct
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


class ConvertEngine(Enum):
    """PDF-to-Word conversion engine selection."""

    AUTO = "auto"
    MSWORD = "msword"
    BUILTIN = "builtin"


class ConvertStatus(Enum):
    """Outcome of converting a single PDF to Word (.docx)."""

    SUCCESS = "success"
    WRONG_PASSWORD = "wrong_password"
    NEEDS_PASSWORD = "needs_password"
    ERROR = "error"
    CANCELLED = "cancelled"


@dataclass(frozen=True)
class ConvertTask:
    """A single PDF queued for Word conversion."""

    source_path: Path
    password: str | None = None


@dataclass(frozen=True)
class ConvertResult:
    """Result of converting a single PDF file to .docx."""

    source_path: Path
    output_path: Path | None
    status: ConvertStatus
    message: str
    pages_converted: int = 0
    engine_used: str = ""


# Control characters illegal in XML 1.0 (except \t, \n, \r)
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x84\x86-\x9F]")


def _sanitize_xml_text(text: str) -> str:
    return _ILLEGAL_XML_RE.sub("", text)


def is_msword_available() -> bool:
    """Detect whether Microsoft Word COM automation is registered on Windows."""
    if sys.platform != "win32":
        return False
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"):
            return True
    except OSError:
        return False


def build_docx_output_path(
    source_path: Path,
    output_dir: Path | None = None,
) -> Path:
    """Compute a collision-safe .docx output path."""
    target_dir = output_dir if output_dir is not None else source_path.parent
    stem = source_path.stem
    candidate = target_dir / f"{stem}.docx"
    if not candidate.exists():
        return candidate

    counter = 1
    while True:
        candidate = target_dir / f"{stem} ({counter}).docx"
        if not candidate.exists():
            return candidate
        counter += 1


# ── Image dimension helpers (pure Python, no Pillow required) ────────────────


def _parse_png_size(data: bytes) -> tuple[int, int] | None:
    if len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n" and data[12:16] == b"IHDR":
        width, height = struct.unpack(">II", data[16:24])
        if width > 0 and height > 0:
            return width, height
    return None


def _parse_jpeg_size(data: bytes) -> tuple[int, int] | None:
    if len(data) < 4 or data[:2] != b"\xff\xd8":
        return None
    idx = 2
    n = len(data)
    while idx + 4 < n:
        if data[idx] != 0xFF:
            idx += 1
            continue
        while idx < n and data[idx] == 0xFF:
            idx += 1
        if idx >= n:
            break
        marker = data[idx]
        idx += 1
        if marker in (0xD8, 0xD9, 0x01) or (0xD0 <= marker <= 0xD7):
            continue
        if idx + 2 > n:
            break
        seg_len = struct.unpack(">H", data[idx : idx + 2])[0]
        if seg_len < 2 or idx + seg_len > n:
            break
        if marker in (
            0xC0,
            0xC1,
            0xC2,
            0xC3,
            0xC5,
            0xC6,
            0xC7,
            0xC9,
            0xCA,
            0xCB,
            0xCD,
            0xCE,
            0xCF,
        ):
            if idx + 7 <= n:
                height, width = struct.unpack(">HH", data[idx + 3 : idx + 7])
                if width > 0 and height > 0:
                    return width, height
            break
        idx += seg_len
    return None


def _detect_image_info(data: bytes, filename: str) -> tuple[str, str, int, int] | None:
    """Return (ext, content_type, width_px, height_px) for PNG/JPEG bytes."""
    png_sz = _parse_png_size(data)
    if png_sz is not None:
        return ("png", "image/png", png_sz[0], png_sz[1])
    jpg_sz = _parse_jpeg_size(data)
    if jpg_sz is not None:
        return ("jpg", "image/jpeg", jpg_sz[0], jpg_sz[1])
    lower = filename.lower()
    if lower.endswith(".png") and data.startswith(b"\x89PNG"):
        return ("png", "image/png", 640, 480)
    if (lower.endswith(".jpg") or lower.endswith(".jpeg")) and data.startswith(b"\xff\xd8"):
        return ("jpg", "image/jpeg", 640, 480)
    return None


# ── Pure-Python OpenXML (.docx) Builder ──────────────────────────────────────


@dataclass
class _DocxParagraph:
    text: str
    style: str = "Normal"  # "Normal", "Heading1", "Heading2"


@dataclass
class _DocxImage:
    rel_id: str
    media_name: str
    content_type: str
    data: bytes
    cx_emu: int
    cy_emu: int
    docpr_id: int


@dataclass
class _DocxPageBreak:
    pass


_DocxBlock = _DocxParagraph | _DocxImage | _DocxPageBreak


def _extract_page_paragraphs(page) -> list[_DocxParagraph]:
    """Extract readable paragraphs with basic heading detection from a PDF page."""
    # Collect (y_bucket, text, font_size) via pypdf visitor_text for heading detection
    lines_by_y: list[tuple[float, str, float]] = []

    def visitor(text: str, _cm, tm, _font_dict, font_size: float) -> None:
        if not text:
            return
        cleaned = _sanitize_xml_text(text)
        if not cleaned.strip():
            return
        y_pos = float(tm[5]) if tm and len(tm) >= 6 else 0.0
        size = float(font_size) if font_size else 11.0
        lines_by_y.append((y_pos, cleaned, size))

    try:
        fallback_text = page.extract_text(visitor_text=visitor) or ""
    except Exception:  # noqa: BLE001
        fallback_text = page.extract_text() or ""
        lines_by_y.clear()

    if not lines_by_y:
        return _split_plain_text_into_paragraphs(fallback_text)

    # Group fragments with nearly identical Y coordinates into visual lines
    grouped_lines: list[tuple[str, float]] = []
    current_y: float | None = None
    current_parts: list[str] = []
    current_max_size: float = 11.0

    for y_pos, fragment, font_size in lines_by_y:
        if current_y is not None and abs(y_pos - current_y) <= max(2.5, current_max_size * 0.35):
            current_parts.append(fragment)
            current_max_size = max(current_max_size, font_size)
        else:
            if current_parts:
                line_text = "".join(current_parts).strip()
                if line_text:
                    grouped_lines.append((line_text, current_max_size))
            current_y = y_pos
            current_parts = [fragment]
            current_max_size = font_size

    if current_parts:
        line_text = "".join(current_parts).strip()
        if line_text:
            grouped_lines.append((line_text, current_max_size))

    if not grouped_lines:
        return _split_plain_text_into_paragraphs(fallback_text)

    # Estimate typical body font size using median
    sorted_sizes = sorted(sz for _, sz in grouped_lines if sz > 0)
    median_size = sorted_sizes[len(sorted_sizes) // 2] if sorted_sizes else 11.0

    paragraphs: list[_DocxParagraph] = []
    for text, size in grouped_lines:
        style = "Normal"
        if len(text) <= 80:
            if size >= median_size * 1.45 and size >= 15.0:
                style = "Heading1"
            elif size >= median_size * 1.22 and size >= 13.0:
                style = "Heading2"
        paragraphs.append(_DocxParagraph(text=text, style=style))

    return paragraphs


def _split_plain_text_into_paragraphs(raw_text: str) -> list[_DocxParagraph]:
    cleaned = _sanitize_xml_text(raw_text).replace("\r\n", "\n").replace("\r", "\n")
    paragraphs: list[_DocxParagraph] = []
    for block in re.split(r"\n{2,}", cleaned):
        lines = [line.strip() for line in block.split("\n") if line.strip()]
        if lines:
            paragraphs.append(_DocxParagraph(text="\n".join(lines), style="Normal"))
    return paragraphs


def _build_paragraph_xml(para: _DocxParagraph) -> str:
    p_pr = f'<w:pPr><w:pStyle w:val="{para.style}"/></w:pPr>' if para.style != "Normal" else ""
    lines = para.text.split("\n")
    runs: list[str] = []
    for idx, line in enumerate(lines):
        if idx > 0:
            runs.append("<w:r><w:br/></w:r>")
        escaped = xml_escape(line)
        runs.append(f'<w:r><w:t xml:space="preserve">{escaped}</w:t></w:r>')
    return f"<w:p>{p_pr}{''.join(runs)}</w:p>"


def _build_image_xml(img: _DocxImage) -> str:
    name = xml_escape(img.media_name)
    return (
        "<w:p><w:r><w:drawing>"
        '<wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{img.cx_emu}" cy="{img.cy_emu}"/>'
        f'<wp:docPr id="{img.docpr_id}" name="{name}"/>'
        "<wp:cNvGraphicFramePr>"
        '<a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>'
        "</wp:cNvGraphicFramePr>"
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<pic:nvPicPr>"
        f'<pic:cNvPr id="{img.docpr_id}" name="{name}"/>'
        "<pic:cNvPicPr/>"
        "</pic:nvPicPr>"
        "<pic:blipFill>"
        f'<a:blip r:embed="{img.rel_id}"/>'
        "<a:stretch><a:fillRect/></a:stretch>"
        "</pic:blipFill>"
        "<pic:spPr>"
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{img.cx_emu}" cy="{img.cy_emu}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</pic:spPr>"
        "</pic:pic>"
        "</a:graphicData>"
        "</a:graphic>"
        "</wp:inline>"
        "</w:drawing></w:r></w:p>"
    )


def _write_docx_package(
    blocks: list[_DocxBlock],
    images: list[_DocxImage],
    destination: Path,
) -> None:
    """Write a standards-compliant OpenXML .docx archive atomically."""
    destination.parent.mkdir(parents=True, exist_ok=True)

    # 1. [Content_Types].xml
    default_exts = [
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
    ]
    seen_exts: set[str] = set()
    for img in images:
        ext = img.media_name.rsplit(".", 1)[-1].lower()
        if ext not in seen_exts:
            seen_exts.add(ext)
            default_exts.append(
                f'<Default Extension="{ext}" ContentType="{img.content_type}"/>'
            )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        + "".join(default_exts)
        + '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        + '<Override PartName="/word/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        + "</Types>"
    )

    # 2. _rels/.rels
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/>'
        "</Relationships>"
    )

    # 3. word/_rels/document.xml.rels
    doc_rels = [
        '<Relationship Id="rIdStyles" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    ]
    for img in images:
        doc_rels.append(
            f'<Relationship Id="{img.rel_id}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            f'Target="media/{img.media_name}"/>'
        )
    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(doc_rels)
        + "</Relationships>"
    )

    # 4. word/styles.xml (clean Traditional Chinese + Latin defaults)
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:docDefaults><w:rPrDefault><w:rPr>"
        '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft JhengHei" w:cs="Calibri"/>'
        '<w:sz w:val="22"/><w:szCs w:val="22"/>'
        "</w:rPr></w:rPrDefault>"
        '<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
        "</w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/>'
        "</w:style>"
        '<w:style w:type="paragraph" w:styleId="Heading1">'
        '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>'
        '<w:pPr><w:spacing w:before="240" w:after="120"/><w:keepNext/></w:pPr>'
        '<w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>'
        "</w:style>"
        '<w:style w:type="paragraph" w:styleId="Heading2">'
        '<w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>'
        '<w:pPr><w:spacing w:before="200" w:after="80"/><w:keepNext/></w:pPr>'
        '<w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>'
        "</w:style>"
        "</w:styles>"
    )

    # 5. word/document.xml
    body_parts: list[str] = []
    for block in blocks:
        if isinstance(block, _DocxParagraph):
            body_parts.append(_build_paragraph_xml(block))
        elif isinstance(block, _DocxImage):
            body_parts.append(_build_image_xml(block))
        elif isinstance(block, _DocxPageBreak):
            body_parts.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')

    if not body_parts:
        body_parts.append("<w:p/>")

    # Standard A4 page layout (11906 x 16838 twips, 1 inch margins = 1440 twips)
    sect_pr = (
        "<w:sectPr>"
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="720" w:footer="720" w:gutter="0"/>'
        "</w:sectPr>"
    )

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document '
        'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
        "<w:body>"
        + "".join(body_parts)
        + sect_pr
        + "</w:body></w:document>"
    )

    fd, tmp_name = tempfile.mkstemp(
        prefix=".pdf_to_docx_",
        suffix=".tmp",
        dir=str(destination.parent),
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
            zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
            zf.writestr("word/_rels/document.xml.rels", doc_rels_xml.encode("utf-8"))
            zf.writestr("word/styles.xml", styles_xml.encode("utf-8"))
            zf.writestr("word/document.xml", document_xml.encode("utf-8"))
            for img in images:
                zf.writestr(f"word/media/{img.media_name}", img.data)

        os.replace(tmp_path, destination)
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise


def _convert_with_builtin_engine(
    reader: PdfReader,
    destination: Path,
    *,
    include_images: bool = True,
    preserve_page_breaks: bool = True,
) -> int:
    """Convert an already-decrypted PdfReader to .docx using the pure-Python engine."""
    blocks: list[_DocxBlock] = []
    images: list[_DocxImage] = []
    img_counter = 0

    # Max image width/height on A4 with 1-inch margins: ~6.27 in x 9.0 in (914400 EMU/in)
    max_width_emu = int(6.2 * 914400)
    max_height_emu = int(8.5 * 914400)
    emu_per_px = 9525  # 96 DPI

    pages = list(reader.pages)
    for page_idx, page in enumerate(pages):
        if page_idx > 0 and preserve_page_breaks:
            blocks.append(_DocxPageBreak())

        page_paras = _extract_page_paragraphs(page)
        blocks.extend(page_paras)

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
                    cx = w_px * emu_per_px
                    cy = h_px * emu_per_px
                    scale = min(1.0, max_width_emu / max(1, cx), max_height_emu / max(1, cy))
                    cx = max(91440, int(cx * scale))
                    cy = max(91440, int(cy * scale))

                    img_counter += 1
                    doc_img = _DocxImage(
                        rel_id=f"rIdImg{img_counter}",
                        media_name=f"image{img_counter}.{ext}",
                        content_type=content_type,
                        data=raw,
                        cx_emu=cx,
                        cy_emu=cy,
                        docpr_id=img_counter,
                    )
                    images.append(doc_img)
                    blocks.append(doc_img)
                except Exception:  # noqa: BLE001
                    continue

    _write_docx_package(blocks, images, destination)
    return len(pages)


# ── Microsoft Word COM Automation Engine ─────────────────────────────────────


def _convert_with_msword(pdf_path: Path, destination: Path, timeout_sec: int = 120) -> None:
    """Convert a decrypted PDF to .docx using Microsoft Word COM via PowerShell."""
    if sys.platform != "win32":
        raise RuntimeError("Microsoft Word 引擎僅支援 Windows")

    destination.parent.mkdir(parents=True, exist_ok=True)
    src_str = str(pdf_path.resolve()).replace("'", "''")
    dst_str = str(destination.resolve()).replace("'", "''")

    ps_script = (
        "$ErrorActionPreference = 'Stop'; "
        "$word = $null; $doc = $null; "
        "try { "
        "  $word = New-Object -ComObject Word.Application; "
        "  $word.Visible = $false; "
        "  $word.DisplayAlerts = 0; "
        f"  $doc = $word.Documents.Open('{src_str}', $false, $true, $false); "
        f"  $doc.SaveAs2('{dst_str}', 16); "
        "} finally { "
        "  if ($doc -ne $null) { try { $doc.Close($false) } catch {} }; "
        "  if ($word -ne $null) { try { $word.Quit() } catch {} }; "
        "}"
    )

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
    if proc.returncode != 0 or not destination.exists() or destination.stat().st_size == 0:
        err = (proc.stderr or proc.stdout or "").strip()
        raise RuntimeError(err or f"Word 轉換失敗（退出碼 {proc.returncode}）")


# ── Public Single & Batch Conversion API ─────────────────────────────────────


def convert_pdf_to_word(
    source_path: str | Path,
    password: str = "",
    output_dir: str | Path | None = None,
    engine: ConvertEngine = ConvertEngine.AUTO,
    include_images: bool = True,
    preserve_page_breaks: bool = True,
) -> ConvertResult:
    """Convert a single PDF file (encrypted or unencrypted) to a Word (.docx) document."""
    src = Path(source_path)
    out_dir = Path(output_dir) if output_dir else None

    if not src.exists() or not src.is_file():
        return ConvertResult(
            source_path=src,
            output_path=None,
            status=ConvertStatus.ERROR,
            message="找不到來源 PDF 檔案",
        )

    # 1. Open and decrypt PDF if encrypted
    try:
        reader = PdfReader(str(src))
    except PdfReadError as exc:
        return ConvertResult(
            source_path=src,
            output_path=None,
            status=ConvertStatus.ERROR,
            message=f"PDF 損毀或無法解析：{exc}",
        )
    except Exception as exc:  # noqa: BLE001
        return ConvertResult(
            source_path=src,
            output_path=None,
            status=ConvertStatus.ERROR,
            message=f"開啟檔案失敗：{exc}",
        )

    was_encrypted = reader.is_encrypted
    if was_encrypted:
        decrypted = False
        try:
            if password and reader.decrypt(password) != 0:
                decrypted = True
            if not decrypted and reader.decrypt("") != 0:
                decrypted = True
        except DependencyError as exc:
            return ConvertResult(
                source_path=src,
                output_path=None,
                status=ConvertStatus.ERROR,
                message=f"缺少解密套件：{exc}",
            )
        except Exception as exc:  # noqa: BLE001
            return ConvertResult(
                source_path=src,
                output_path=None,
                status=ConvertStatus.ERROR,
                message=f"解密失敗：{exc}",
            )

        if not decrypted:
            if not password:
                return ConvertResult(
                    source_path=src,
                    output_path=None,
                    status=ConvertStatus.NEEDS_PASSWORD,
                    message="此 PDF 需要開啟密碼才能轉換",
                )
            return ConvertResult(
                source_path=src,
                output_path=None,
                status=ConvertStatus.WRONG_PASSWORD,
                message="密碼錯誤，無法解密轉換",
            )

    try:
        page_count = len(reader.pages)
    except FileNotDecryptedError:
        return ConvertResult(
            source_path=src,
            output_path=None,
            status=ConvertStatus.WRONG_PASSWORD,
            message="密碼驗證未通過，無法讀取頁面",
        )

    destination = build_docx_output_path(src, out_dir)

    # 2. Decide engine execution order
    try_msword = (
        engine == ConvertEngine.MSWORD
        or (engine == ConvertEngine.AUTO and is_msword_available())
    )

    if try_msword:
        temp_dir_obj: tempfile.TemporaryDirectory[str] | None = None
        try:
            word_input_pdf = src
            if was_encrypted:
                temp_dir_obj = tempfile.TemporaryDirectory(prefix="pdf_word_")
                unlock_res = unlock_pdf(
                    source_path=src,
                    password=password,
                    output_dir=Path(temp_dir_obj.name),
                    suffix="",
                    skip_already_unlocked=False,
                )
                if unlock_res.status != UnlockStatus.SUCCESS or unlock_res.output_path is None:
                    raise RuntimeError(unlock_res.message)
                word_input_pdf = unlock_res.output_path

            _convert_with_msword(word_input_pdf, destination)
            return ConvertResult(
                source_path=src,
                output_path=destination,
                status=ConvertStatus.SUCCESS,
                message=f"轉換成功（Word 高保真引擎，共 {page_count} 頁）",
                pages_converted=page_count,
                engine_used="msword",
            )
        except Exception as exc:  # noqa: BLE001
            if destination.exists():
                try:
                    destination.unlink()
                except OSError:
                    pass
            if engine == ConvertEngine.MSWORD:
                return ConvertResult(
                    source_path=src,
                    output_path=None,
                    status=ConvertStatus.ERROR,
                    message=f"Microsoft Word 轉換失敗：{exc}",
                )
            # In AUTO mode, fall through smoothly to the built-in pure-Python engine
        finally:
            if temp_dir_obj is not None:
                temp_dir_obj.cleanup()

    # 3. Built-in pure-Python OpenXML (.docx) engine
    try:
        pages_written = _convert_with_builtin_engine(
            reader,
            destination,
            include_images=include_images,
            preserve_page_breaks=preserve_page_breaks,
        )
        return ConvertResult(
            source_path=src,
            output_path=destination,
            status=ConvertStatus.SUCCESS,
            message=f"轉換成功（內建離線引擎，共 {pages_written} 頁）",
            pages_converted=pages_written,
            engine_used="builtin",
        )
    except Exception as exc:  # noqa: BLE001
        return ConvertResult(
            source_path=src,
            output_path=None,
            status=ConvertStatus.ERROR,
            message=f"轉換為 Word 失敗：{exc}",
        )


def convert_batch_to_word(
    tasks: Sequence[ConvertTask],
    global_password: str = "",
    output_dir: str | Path | None = None,
    engine: ConvertEngine = ConvertEngine.AUTO,
    include_images: bool = True,
    preserve_page_breaks: bool = True,
    on_progress: Callable[[int, int, ConvertResult], None] | None = None,
    cancel_event: threading.Event | None = None,
) -> list[ConvertResult]:
    """Convert multiple PDF files to Word (.docx) sequentially with progress & cancellation."""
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
        res = convert_pdf_to_word(
            source_path=task.source_path,
            password=effective_pw,
            output_dir=output_dir,
            engine=engine,
            include_images=include_images,
            preserve_page_breaks=preserve_page_breaks,
        )
        results.append(res)
        if on_progress is not None:
            on_progress(index, total, res)

    return results
