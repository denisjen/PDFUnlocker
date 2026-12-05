"""Automated test suite for PDF to Word (.docx) conversion."""

from __future__ import annotations

import threading
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from pypdf import PdfWriter
from pypdf.generic import (
    DecodedStreamObject,
    DictionaryObject,
    NameObject,
)

from pdf_unlocker.cli import main as cli_main
from pdf_unlocker.word_converter import (
    ConvertEngine,
    ConvertStatus,
    ConvertTask,
    build_docx_output_path,
    convert_batch_to_word,
    convert_pdf_to_word,
)


def _create_text_pdf(
    path: Path,
    pages_content: list[list[tuple[int, str]]],
    *,
    user_password: str | None = None,
    owner_password: str | None = None,
    algorithm: str = "AES-256",
) -> Path:
    """Create a real PDF containing selectable Helvetica text lines (font_size, text)."""
    writer = PdfWriter()
    font_dict = DictionaryObject(
        {
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
        }
    )
    font_ref = writer._add_object(font_dict)

    for lines in pages_content:
        page = writer.add_blank_page(width=595, height=842)
        page[NameObject("/Resources")] = DictionaryObject(
            {NameObject("/Font"): DictionaryObject({NameObject("/F1"): font_ref})}
        )
        ops = ["BT"]
        y = 760
        for font_size, text in lines:
            escaped = text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
            ops.append(f"/F1 {font_size} Tf")
            ops.append(f"1 0 0 1 72 {y} Tm")
            ops.append(f"({escaped}) Tj")
            y -= max(22, int(font_size * 1.5))
        ops.append("ET")
        stream = DecodedStreamObject()
        stream.set_data("\n".join(ops).encode("latin-1"))
        page[NameObject("/Contents")] = writer._add_object(stream)

    if user_password is not None or owner_password is not None:
        writer.encrypt(
            user_password=user_password or "",
            owner_password=owner_password,
            algorithm=algorithm,
        )

    with path.open("wb") as f:
        writer.write(f)
    return path


def _validate_docx_archive(docx_path: Path) -> str:
    """Validate OpenXML ZIP structure and return word/document.xml text."""
    assert docx_path.exists()
    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        for required in (
            "[Content_Types].xml",
            "_rels/.rels",
            "word/_rels/document.xml.rels",
            "word/styles.xml",
            "word/document.xml",
        ):
            assert required in names, f"Missing {required} in .docx"
            # Verify every XML part parses cleanly
            ET.fromstring(zf.read(required))
        return zf.read("word/document.xml").decode("utf-8")


def test_convert_multipage_pdf_with_headings_and_xml_escaping(tmp_path: Path) -> None:
    pdf_path = _create_text_pdf(
        tmp_path / "report.pdf",
        pages_content=[
            [
                (22, "Annual Report 2026"),
                (11, "Revenue & Profit <Q4> summary."),
                (11, "All figures verified."),
            ],
            [
                (11, "Second page content here."),
            ],
        ],
    )

    res = convert_pdf_to_word(
        pdf_path,
        engine=ConvertEngine.BUILTIN,
        preserve_page_breaks=True,
    )
    assert res.status == ConvertStatus.SUCCESS
    assert res.engine_used == "builtin"
    assert res.pages_converted == 2
    assert res.output_path is not None
    assert res.output_path.name == "report.docx"

    doc_xml = _validate_docx_archive(res.output_path)
    assert "Annual Report 2026" in doc_xml
    assert "Heading1" in doc_xml
    assert "Revenue &amp; Profit &lt;Q4&gt; summary." in doc_xml
    assert "Second page content here." in doc_xml
    assert 'w:type="page"' in doc_xml


def test_convert_encrypted_pdf_with_password_and_wrong_password(tmp_path: Path) -> None:
    pdf_path = _create_text_pdf(
        tmp_path / "secret.pdf",
        pages_content=[[(12, "Confidential Memo")]],
        user_password="OpenMe!2026",
        owner_password="OwnerSecret",
        algorithm="AES-256",
    )

    # Missing password
    res_missing = convert_pdf_to_word(pdf_path, password="", engine=ConvertEngine.BUILTIN)
    assert res_missing.status == ConvertStatus.NEEDS_PASSWORD
    assert res_missing.output_path is None

    # Wrong password
    res_wrong = convert_pdf_to_word(pdf_path, password="bad", engine=ConvertEngine.BUILTIN)
    assert res_wrong.status == ConvertStatus.WRONG_PASSWORD
    assert res_wrong.output_path is None

    # Correct password
    res_ok = convert_pdf_to_word(pdf_path, password="OpenMe!2026", engine=ConvertEngine.BUILTIN)
    assert res_ok.status == ConvertStatus.SUCCESS
    assert res_ok.output_path is not None
    doc_xml = _validate_docx_archive(res_ok.output_path)
    assert "Confidential Memo" in doc_xml


def test_convert_owner_only_restricted_pdf_without_password(tmp_path: Path) -> None:
    pdf_path = _create_text_pdf(
        tmp_path / "restricted.pdf",
        pages_content=[[(12, "Restricted Copy Text")]],
        user_password="",
        owner_password="owner_lock",
        algorithm="AES-256",
    )

    res = convert_pdf_to_word(pdf_path, password="", engine=ConvertEngine.BUILTIN)
    assert res.status == ConvertStatus.SUCCESS
    assert res.output_path is not None
    doc_xml = _validate_docx_archive(res.output_path)
    assert "Restricted Copy Text" in doc_xml


def test_docx_collision_avoidance(tmp_path: Path) -> None:
    src = tmp_path / "memo.pdf"
    src.write_bytes(b"dummy")
    first = build_docx_output_path(src)
    assert first.name == "memo.docx"
    first.write_bytes(b"existing")
    second = build_docx_output_path(src)
    assert second.name == "memo (1).docx"


def test_batch_convert_cancellation_and_cli(tmp_path: Path) -> None:
    f1 = _create_text_pdf(tmp_path / "one.pdf", pages_content=[[(12, "Page One")]])
    f2 = _create_text_pdf(
        tmp_path / "two.pdf",
        pages_content=[[(12, "Page Two")]],
        user_password="pw2",
    )
    out_dir = tmp_path / "word_out"

    # Batch convert with mixed password
    results = convert_batch_to_word(
        tasks=[ConvertTask(f1), ConvertTask(f2, password="pw2")],
        output_dir=out_dir,
        engine=ConvertEngine.BUILTIN,
    )
    assert [r.status for r in results] == [ConvertStatus.SUCCESS, ConvertStatus.SUCCESS]
    assert (out_dir / "one.docx").exists()
    assert (out_dir / "two.docx").exists()

    # Cancellation
    cancel = threading.Event()
    res_cancel = convert_batch_to_word(
        tasks=[ConvertTask(f1), ConvertTask(f2, password="pw2")],
        output_dir=tmp_path / "cancel_out",
        engine=ConvertEngine.BUILTIN,
        on_progress=lambda idx, _t, _r: cancel.set() if idx == 1 else None,
        cancel_event=cancel,
    )
    assert res_cancel[0].status == ConvertStatus.SUCCESS
    assert res_cancel[1].status == ConvertStatus.CANCELLED

    # CLI --to-word
    cli_out = tmp_path / "cli_word"
    code = cli_main([str(f1), "--to-word", "--engine", "builtin", "-o", str(cli_out)])
    assert code == 0
    assert (cli_out / "one.docx").exists()
