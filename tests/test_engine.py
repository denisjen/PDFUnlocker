"""Automated test suite for the PDF Unlocker core engine and CLI."""

from __future__ import annotations

import threading
from pathlib import Path

import pytest
from pypdf import PdfReader, PdfWriter

from pdf_unlocker.cli import main as cli_main
from pdf_unlocker.engine import (
    PdfLockState,
    UnlockStatus,
    UnlockTask,
    build_output_path,
    discover_pdfs_in_folder,
    expand_input_paths,
    format_file_size,
    inspect_pdf,
    unlock_batch,
    unlock_pdf,
)


def _create_sample_pdf(
    path: Path,
    pages: int = 2,
    user_password: str | None = None,
    owner_password: str | None = None,
    algorithm: str = "AES-256",
    title: str = "Sample PDF",
) -> Path:
    writer = PdfWriter()
    for _ in range(pages):
        writer.add_blank_page(width=595, height=842)
    writer.add_metadata({"/Title": title, "/Author": "PDF Unlocker Test"})
    if user_password is not None or owner_password is not None:
        writer.encrypt(
            user_password=user_password or "",
            owner_password=owner_password,
            algorithm=algorithm,
        )
    with path.open("wb") as f:
        writer.write(f)
    return path


def test_format_file_size() -> None:
    assert format_file_size(512) == "512 B"
    assert format_file_size(1536) == "1.5 KB"
    assert format_file_size(2 * 1024 * 1024) == "2.0 MB"


def test_inspect_pdf_states(tmp_path: Path) -> None:
    plain = _create_sample_pdf(tmp_path / "plain.pdf", pages=3)
    owner_only = _create_sample_pdf(
        tmp_path / "owner.pdf",
        pages=2,
        user_password="",
        owner_password="owner_secret",
    )
    user_locked = _create_sample_pdf(
        tmp_path / "user.pdf",
        pages=1,
        user_password="open_secret",
        owner_password="owner_secret",
    )
    corrupt = tmp_path / "broken.pdf"
    corrupt.write_bytes(b"not a real pdf")

    plain_info = inspect_pdf(plain)
    assert plain_info.state == PdfLockState.UNLOCKED
    assert plain_info.page_count == 3

    owner_info = inspect_pdf(owner_only)
    assert owner_info.state == PdfLockState.OWNER_LOCKED
    assert owner_info.page_count == 2

    user_info = inspect_pdf(user_locked)
    assert user_info.state == PdfLockState.USER_LOCKED

    broken_info = inspect_pdf(corrupt)
    assert broken_info.state == PdfLockState.INVALID
    assert broken_info.error != ""

    missing_info = inspect_pdf(tmp_path / "missing.pdf")
    assert missing_info.state == PdfLockState.INVALID


@pytest.mark.parametrize("algorithm", ["RC4-128", "AES-128", "AES-256"])
def test_unlock_user_password_algorithms(tmp_path: Path, algorithm: str) -> None:
    src = _create_sample_pdf(
        tmp_path / f"locked_{algorithm}.pdf",
        pages=3,
        user_password="MySecret!123",
        owner_password="OwnerSecret!456",
        algorithm=algorithm,
        title=f"Doc {algorithm}",
    )

    result = unlock_pdf(src, password="MySecret!123")
    assert result.status == UnlockStatus.SUCCESS
    assert result.pages_written == 3
    assert result.output_path is not None
    assert result.output_path.exists()
    assert result.output_path.name == f"locked_{algorithm}_unlocked.pdf"

    unlocked_reader = PdfReader(str(result.output_path))
    assert not unlocked_reader.is_encrypted
    assert len(unlocked_reader.pages) == 3
    assert unlocked_reader.metadata.get("/Title") == f"Doc {algorithm}"


def test_unlock_owner_only_without_password(tmp_path: Path) -> None:
    src = _create_sample_pdf(
        tmp_path / "restricted.pdf",
        pages=2,
        user_password="",
        owner_password="cannot_print_or_copy",
        algorithm="AES-256",
    )

    result = unlock_pdf(src, password="")
    assert result.status == UnlockStatus.SUCCESS
    assert result.output_path is not None
    reader = PdfReader(str(result.output_path))
    assert not reader.is_encrypted
    assert len(reader.pages) == 2


def test_wrong_and_missing_password(tmp_path: Path) -> None:
    src = _create_sample_pdf(
        tmp_path / "secret.pdf",
        user_password="correct_password",
    )

    res_empty = unlock_pdf(src, password="")
    assert res_empty.status == UnlockStatus.NEEDS_PASSWORD
    assert res_empty.output_path is None

    res_wrong = unlock_pdf(src, password="wrong_password")
    assert res_wrong.status == UnlockStatus.WRONG_PASSWORD
    assert res_wrong.output_path is None


def test_skip_or_copy_already_unlocked(tmp_path: Path) -> None:
    src = _create_sample_pdf(tmp_path / "plain.pdf", pages=1)

    skipped = unlock_pdf(src, skip_already_unlocked=True)
    assert skipped.status == UnlockStatus.ALREADY_UNLOCKED
    assert skipped.output_path is None

    copied = unlock_pdf(src, skip_already_unlocked=False)
    assert copied.status == UnlockStatus.SUCCESS
    assert copied.output_path is not None
    assert copied.output_path.exists()


def test_overwrite_mode_and_collision_avoidance(tmp_path: Path) -> None:
    src = _create_sample_pdf(tmp_path / "doc.pdf", pages=2, user_password="pw")

    # Collision avoidance when saving twice
    res1 = unlock_pdf(src, password="pw", suffix="_unlocked")
    res2 = unlock_pdf(src, password="pw", suffix="_unlocked")
    assert res1.output_path is not None and res2.output_path is not None
    assert res1.output_path.name == "doc_unlocked.pdf"
    assert res2.output_path.name == "doc_unlocked (1).pdf"

    # Overwrite mode replaces source atomically
    res_overwrite = unlock_pdf(src, password="pw", overwrite=True)
    assert res_overwrite.status == UnlockStatus.SUCCESS
    assert res_overwrite.output_path == src
    assert not PdfReader(str(src)).is_encrypted


def test_build_output_path_prevents_accidental_overwrite(tmp_path: Path) -> None:
    src = tmp_path / "contract.pdf"
    src.write_bytes(b"dummy")
    # Empty suffix in same directory with overwrite=False must not return src
    out = build_output_path(src, output_dir=None, suffix="", overwrite=False)
    assert out != src
    assert out.name == "contract_unlocked.pdf"


def test_batch_mixed_files_and_per_file_passwords(tmp_path: Path) -> None:
    f_global = _create_sample_pdf(tmp_path / "a_global.pdf", user_password="shared_pw")
    f_custom = _create_sample_pdf(tmp_path / "b_custom.pdf", user_password="special_pw")
    f_owner = _create_sample_pdf(tmp_path / "c_owner.pdf", user_password="", owner_password="owner_only")
    f_plain = _create_sample_pdf(tmp_path / "d_plain.pdf")

    out_dir = tmp_path / "unlocked_out"
    tasks = [
        UnlockTask(source_path=f_global),
        UnlockTask(source_path=f_custom, password="special_pw"),
        UnlockTask(source_path=f_owner),
        UnlockTask(source_path=f_plain),
    ]

    progress_events: list[tuple[int, int, UnlockStatus]] = []
    results = unlock_batch(
        tasks=tasks,
        global_password="shared_pw",
        output_dir=out_dir,
        suffix="",
        skip_already_unlocked=True,
        on_progress=lambda i, t, r: progress_events.append((i, t, r.status)),
    )

    assert len(results) == 4
    assert len(progress_events) == 4
    assert results[0].status == UnlockStatus.SUCCESS
    assert results[1].status == UnlockStatus.SUCCESS
    assert results[2].status == UnlockStatus.SUCCESS
    assert results[3].status == UnlockStatus.ALREADY_UNLOCKED

    for res in results[:3]:
        assert res.output_path is not None
        assert res.output_path.parent == out_dir
        assert not PdfReader(str(res.output_path)).is_encrypted


def test_batch_cancellation(tmp_path: Path) -> None:
    files = [_create_sample_pdf(tmp_path / f"f{i}.pdf", user_password="pw") for i in range(3)]
    cancel_event = threading.Event()

    def on_progress(index: int, _total: int, _res) -> None:
        if index == 1:
            cancel_event.set()

    results = unlock_batch(
        tasks=[UnlockTask(f) for f in files],
        global_password="pw",
        on_progress=on_progress,
        cancel_event=cancel_event,
    )
    assert results[0].status == UnlockStatus.SUCCESS
    assert results[1].status == UnlockStatus.CANCELLED
    assert results[2].status == UnlockStatus.CANCELLED


def test_discover_pdfs_and_cli(tmp_path: Path) -> None:
    sub = tmp_path / "nested"
    sub.mkdir()
    _create_sample_pdf(tmp_path / "top.pdf", user_password="cli_pw")
    _create_sample_pdf(sub / "deep.pdf", user_password="cli_pw")
    (tmp_path / "ignore.txt").write_text("hello", encoding="utf-8")

    found_recursive = discover_pdfs_in_folder(tmp_path, recursive=True)
    found_flat = discover_pdfs_in_folder(tmp_path, recursive=False)
    assert len(found_recursive) == 2
    assert len(found_flat) == 1

    out_dir = tmp_path / "cli_out"
    code = cli_main([str(tmp_path), "-p", "cli_pw", "-o", str(out_dir)])
    assert code == 0
    assert (out_dir / "top.pdf").exists()
    assert (out_dir / "deep.pdf").exists()
    assert not PdfReader(str(out_dir / "top.pdf")).is_encrypted
    assert not PdfReader(str(out_dir / "deep.pdf")).is_encrypted


def test_expand_input_paths_handles_mixed_drops(tmp_path: Path) -> None:
    folder = tmp_path / "batch"
    nested = folder / "sub"
    nested.mkdir(parents=True)
    f1 = _create_sample_pdf(tmp_path / "single.pdf")
    f2 = _create_sample_pdf(folder / "in_folder.pdf")
    f3 = _create_sample_pdf(nested / "in_sub.pdf")
    txt = tmp_path / "notes.txt"
    txt.write_text("ignored", encoding="utf-8")

    # Drop mix of single PDF, duplicate PDF, folder, non-PDF, and missing path
    pdfs, ignored = expand_input_paths(
        [f1, f1, folder, txt, tmp_path / "nonexistent.pdf"],
        recursive=True,
    )
    assert ignored == 2
    assert {p.name for p in pdfs} == {"single.pdf", "in_folder.pdf", "in_sub.pdf"}

    pdfs_flat, ignored_flat = expand_input_paths([folder, txt], recursive=False)
    assert ignored_flat == 1
    assert [p.name for p in pdfs_flat] == ["in_folder.pdf"]

