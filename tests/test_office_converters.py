"""Automated tests for PDF -> Excel (.xlsx) and PDF -> PowerPoint (.pptx) converters."""

from __future__ import annotations

import threading
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

from pdf_unlocker.cli import main as cli_main
from pdf_unlocker.office_converters import (
    ExcelSheetMode,
    PptLayoutMode,
    SlideAspectRatio,
    convert_batch_to_excel,
    convert_batch_to_ppt,
    convert_pdf_to_excel,
    convert_pdf_to_ppt,
)
from pdf_unlocker.word_converter import ConvertStatus, ConvertTask


def _create_positioned_pdf(
    path: Path,
    pages_items: list[list[tuple[int, int, int, str]]],
    *,
    page_width: int = 595,
    page_height: int = 842,
    user_password: str | None = None,
    owner_password: str | None = None,
) -> Path:
    """Create a real PDF with exact (x, y, font_size, text) entries per page."""
    writer = PdfWriter()
    font_dict = DictionaryObject(
        {
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
        }
    )
    font_ref = writer._add_object(font_dict)

    for items in pages_items:
        page = writer.add_blank_page(width=page_width, height=page_height)
        page[NameObject("/Resources")] = DictionaryObject(
            {NameObject("/Font"): DictionaryObject({NameObject("/F1"): font_ref})}
        )
        ops = ["BT"]
        for x, y, font_size, text in items:
            escaped = text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
            ops.append(f"/F1 {font_size} Tf")
            ops.append(f"1 0 0 1 {x} {y} Tm")
            ops.append(f"({escaped}) Tj")
        ops.append("ET")
        stream = DecodedStreamObject()
        stream.set_data("\n".join(ops).encode("latin-1"))
        page[NameObject("/Contents")] = writer._add_object(stream)

    if user_password is not None or owner_password is not None:
        writer.encrypt(
            user_password=user_password or "",
            owner_password=owner_password,
            algorithm="AES-256",
        )

    with path.open("wb") as f:
        writer.write(f)
    return path


def _validate_all_xml_in_zip(archive_path: Path, required_members: tuple[str, ...]) -> dict[str, str]:
    assert archive_path.exists()
    contents: dict[str, str] = {}
    with zipfile.ZipFile(archive_path, "r") as zf:
        names = set(zf.namelist())
        for req in required_members:
            assert req in names, f"Missing {req} in {archive_path.name}"
        for name in zf.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                raw = zf.read(name).decode("utf-8")
                ET.fromstring(raw)
                contents[name] = raw
    return contents


def test_convert_pdf_to_excel_tabular_alignment_and_types(tmp_path: Path) -> None:
    pdf = _create_positioned_pdf(
        tmp_path / "sales.pdf",
        pages_items=[
            [
                (50, 760, 12, "Code"),
                (180, 760, 12, "Item & Name"),
                (360, 760, 12, "Amount"),
                (50, 735, 11, "00123"),
                (180, 735, 11, "Widget <A>"),
                (360, 735, 11, "1,250.50"),
                (50, 710, 11, "00456"),
                (180, 710, 11, "Gadget B"),
                (360, 710, 11, "300"),
            ],
            [
                (50, 760, 12, "Summary"),
                (360, 760, 12, "1550.5"),
            ],
        ],
    )

    # 1) Per-page worksheets
    res_per = convert_pdf_to_excel(pdf, sheet_mode=ExcelSheetMode.PER_PAGE)
    assert res_per.status == ConvertStatus.SUCCESS
    assert res_per.pages_converted == 2
    assert res_per.output_path is not None and res_per.output_path.name == "sales.xlsx"

    xmls = _validate_all_xml_in_zip(
        res_per.output_path,
        (
            "[Content_Types].xml",
            "_rels/.rels",
            "xl/workbook.xml",
            "xl/_rels/workbook.xml.rels",
            "xl/styles.xml",
            "xl/worksheets/sheet1.xml",
            "xl/worksheets/sheet2.xml",
        ),
    )
    sheet1 = xmls["xl/worksheets/sheet1.xml"]
    assert "Item &amp; Name" in sheet1
    assert "Widget &lt;A&gt;" in sheet1
    # Leading-zero ID stays string; numeric amounts stored as t="n"
    assert '<t xml:space="preserve">00123</t>' in sheet1
    assert 't="n"><v>1250.50</v>' in sheet1
    assert 't="n"><v>300</v>' in sheet1

    # 2) Single merged worksheet
    out_single = tmp_path / "merged_out"
    res_single = convert_pdf_to_excel(
        pdf,
        output_dir=out_single,
        sheet_mode=ExcelSheetMode.SINGLE_SHEET,
    )
    assert res_single.status == ConvertStatus.SUCCESS
    assert res_single.output_path is not None
    xmls_single = _validate_all_xml_in_zip(
        res_single.output_path,
        ("xl/worksheets/sheet1.xml",),
    )
    assert "xl/worksheets/sheet2.xml" not in xmls_single
    assert "Summary" in xmls_single["xl/worksheets/sheet1.xml"]


def test_convert_encrypted_pdf_to_excel_and_ppt(tmp_path: Path) -> None:
    pdf = _create_positioned_pdf(
        tmp_path / "locked_deck.pdf",
        pages_items=[
            [
                (60, 500, 24, "Quarterly Roadmap"),
                (60, 450, 14, "Milestone 1: Launch & Verify"),
                (60, 420, 14, "Milestone 2: Scale <Global>"),
            ]
        ],
        page_width=842,
        page_height=595,  # Landscape
        user_password="DeckPassword99",
        owner_password="Owner99",
    )

    # Excel password checks
    assert convert_pdf_to_excel(pdf, password="").status == ConvertStatus.NEEDS_PASSWORD
    assert convert_pdf_to_excel(pdf, password="wrong").status == ConvertStatus.WRONG_PASSWORD
    res_xlsx = convert_pdf_to_excel(pdf, password="DeckPassword99")
    assert res_xlsx.status == ConvertStatus.SUCCESS
    assert res_xlsx.output_path is not None
    _validate_all_xml_in_zip(res_xlsx.output_path, ("xl/worksheets/sheet1.xml",))

    # PPT password checks (both VISUAL_EXACT high-fidelity and EDITABLE_POSITIONED)
    assert convert_pdf_to_ppt(pdf, password="").status == ConvertStatus.NEEDS_PASSWORD
    assert convert_pdf_to_ppt(pdf, password="wrong").status == ConvertStatus.WRONG_PASSWORD

    # 1) VISUAL_EXACT mode (Windows native renderer produces full-bleed PNG per slide)
    res_visual = convert_pdf_to_ppt(
        pdf,
        password="DeckPassword99",
        aspect_ratio=SlideAspectRatio.AUTO,
        layout_mode=PptLayoutMode.VISUAL_EXACT,
    )
    assert res_visual.status == ConvertStatus.SUCCESS
    assert res_visual.engine_used == "winrt_visual_pptx"
    assert res_visual.pages_converted == 1
    assert res_visual.output_path is not None and res_visual.output_path.name == "locked_deck.pptx"
    visual_xmls = _validate_all_xml_in_zip(
        res_visual.output_path,
        (
            "[Content_Types].xml",
            "ppt/presentation.xml",
            "ppt/slides/slide1.xml",
            "ppt/media/page1.png",
        ),
    )
    assert "<p:pic>" in visual_xmls["ppt/slides/slide1.xml"]

    # 2) EDITABLE_POSITIONED mode (exact coordinate-mapped editable text boxes)
    res_edit = convert_pdf_to_ppt(
        pdf,
        password="DeckPassword99",
        output_dir=tmp_path / "editable_out",
        aspect_ratio=SlideAspectRatio.WIDESCREEN_16_9,
        layout_mode=PptLayoutMode.EDITABLE_POSITIONED,
    )
    assert res_edit.status == ConvertStatus.SUCCESS
    assert res_edit.engine_used == "positioned_editable_pptx"
    assert res_edit.output_path is not None
    pptx_xmls = _validate_all_xml_in_zip(
        res_edit.output_path,
        (
            "[Content_Types].xml",
            "_rels/.rels",
            "ppt/presentation.xml",
            "ppt/_rels/presentation.xml.rels",
            "ppt/slideMasters/slideMaster1.xml",
            "ppt/slideLayouts/slideLayout1.xml",
            "ppt/theme/theme1.xml",
            "ppt/slides/slide1.xml",
            "ppt/slides/_rels/slide1.xml.rels",
        ),
    )
    assert 'cx="12192000" cy="6858000"' in pptx_xmls["ppt/presentation.xml"]
    slide1 = pptx_xmls["ppt/slides/slide1.xml"]
    assert "Quarterly Roadmap" in slide1
    assert "Launch &amp; Verify" in slide1
    assert "Scale &lt;Global&gt;" in slide1


def test_ppt_aspect_ratios_and_multipage(tmp_path: Path) -> None:
    portrait_pdf = _create_positioned_pdf(
        tmp_path / "portrait.pdf",
        pages_items=[
            [(60, 760, 22, "Slide One Title"), (320, 710, 12, "Right column text")],
            [(60, 760, 22, "Slide Two Title"), (60, 710, 12, "Body line B")],
        ],
        page_width=595,
        page_height=842,
    )

    res_auto = convert_pdf_to_ppt(
        portrait_pdf,
        aspect_ratio=SlideAspectRatio.AUTO,
        layout_mode=PptLayoutMode.EDITABLE_POSITIONED,
    )
    assert res_auto.status == ConvertStatus.SUCCESS and res_auto.output_path is not None
    xmls_auto = _validate_all_xml_in_zip(
        res_auto.output_path,
        ("ppt/slides/slide1.xml", "ppt/slides/slide2.xml"),
    )
    # Portrait AUTO matches exact A4 aspect ratio (595/842 * 9144000 ≈ 6461556)
    assert 'cy="9144000"' in xmls_auto["ppt/presentation.xml"]
    # Two distinct positioned boxes on slide 1 (left title vs right column)
    assert xmls_auto["ppt/slides/slide1.xml"].count("<p:sp>") >= 2

    res_43 = convert_pdf_to_ppt(
        portrait_pdf,
        output_dir=tmp_path / "out_43",
        aspect_ratio=SlideAspectRatio.STANDARD_4_3,
        layout_mode=PptLayoutMode.EDITABLE_POSITIONED,
    )
    assert res_43.status == ConvertStatus.SUCCESS and res_43.output_path is not None
    xmls_43 = _validate_all_xml_in_zip(res_43.output_path, ("ppt/presentation.xml",))
    assert 'cx="9144000" cy="6858000"' in xmls_43["ppt/presentation.xml"]


def test_batch_cancellation_and_cli_excel_ppt(tmp_path: Path) -> None:
    f1 = _create_positioned_pdf(tmp_path / "a.pdf", pages_items=[[(50, 750, 12, "Row A")]])
    f2 = _create_positioned_pdf(tmp_path / "b.pdf", pages_items=[[(50, 750, 12, "Row B")]])

    cancel_ex = threading.Event()
    res_ex = convert_batch_to_excel(
        tasks=[ConvertTask(f1), ConvertTask(f2)],
        output_dir=tmp_path / "ex_cancel",
        on_progress=lambda idx, _t, _r: cancel_ex.set() if idx == 1 else None,
        cancel_event=cancel_ex,
    )
    assert [r.status for r in res_ex] == [ConvertStatus.SUCCESS, ConvertStatus.CANCELLED]

    cancel_pp = threading.Event()
    res_pp = convert_batch_to_ppt(
        tasks=[ConvertTask(f1), ConvertTask(f2)],
        output_dir=tmp_path / "pp_cancel",
        on_progress=lambda idx, _t, _r: cancel_pp.set() if idx == 1 else None,
        cancel_event=cancel_pp,
    )
    assert [r.status for r in res_pp] == [ConvertStatus.SUCCESS, ConvertStatus.CANCELLED]

    cli_excel_dir = tmp_path / "cli_excel"
    assert cli_main([str(f1), "--to-excel", "--merge-sheets", "-o", str(cli_excel_dir)]) == 0
    assert (cli_excel_dir / "a.xlsx").exists()

    cli_ppt_dir = tmp_path / "cli_ppt"
    assert cli_main([str(f1), "--to-ppt", "--slide-ratio", "16:9", "-o", str(cli_ppt_dir)]) == 0
    assert (cli_ppt_dir / "a.pptx").exists()
