"""Optional CLI entry point for batch PDF unlocking and Office format conversions."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from pdf_unlocker.engine import (
    UnlockStatus,
    UnlockTask,
    discover_pdfs_in_folder,
    unlock_batch,
)
from pdf_unlocker.office_converters import (
    ExcelSheetMode,
    PptLayoutMode,
    SlideAspectRatio,
    convert_batch_to_excel,
    convert_batch_to_ppt,
)
from pdf_unlocker.word_converter import (
    ConvertEngine,
    ConvertStatus,
    ConvertTask,
    convert_batch_to_word,
)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="pdf-unlocker",
        description="批次移除 PDF 密碼與權限鎖定，或批次轉換為 Word (.docx) / Excel (.xlsx) / PPT (.pptx)",
    )
    parser.add_argument("inputs", nargs="+", help="一或多個 PDF 檔案或資料夾路徑")
    parser.add_argument("-p", "--password", default="", help="共用開啟密碼（選填）")
    parser.add_argument("-o", "--output-dir", default=None, help="指定輸出資料夾")

    mode_group = parser.add_mutually_exclusive_group()
    mode_group.add_argument("--to-word", action="store_true", help="批次轉換為 Word (.docx)")
    mode_group.add_argument("--to-excel", action="store_true", help="批次轉換為 Excel (.xlsx)")
    mode_group.add_argument("--to-ppt", action="store_true", help="批次轉換為 PowerPoint (.pptx)")

    parser.add_argument(
        "--engine",
        choices=["auto", "msword", "builtin"],
        default="auto",
        help="搭配 --to-word 使用的轉換引擎（預設：auto）",
    )
    parser.add_argument(
        "--merge-sheets",
        action="store_true",
        help="搭配 --to-excel 使用：將所有頁合併為單一工作表",
    )
    parser.add_argument(
        "--slide-ratio",
        choices=["auto", "16:9", "4:3"],
        default="auto",
        help="搭配 --to-ppt 使用的投影片比例（預設：auto）",
    )
    parser.add_argument(
        "--ppt-mode",
        choices=["visual_exact", "editable_positioned"],
        default="visual_exact",
        help="搭配 --to-ppt 使用的排版模式（預設：visual_exact 高保真原排版）",
    )
    parser.add_argument("--suffix", default="_unlocked", help="解鎖另存新檔的檔名後綴")
    parser.add_argument("--overwrite", action="store_true", help="解鎖時直接覆寫原檔")
    parser.add_argument("--include-unlocked", action="store_true", help="未加密檔案也另存副本")

    args = parser.parse_args(argv)

    pdf_paths: list[Path] = []
    for raw in args.inputs:
        p = Path(raw)
        if p.is_dir():
            pdf_paths.extend(discover_pdfs_in_folder(p, recursive=True))
        elif p.is_file():
            pdf_paths.append(p)
        else:
            print(f"[略過] 找不到路徑：{p}", file=sys.stderr)

    if not pdf_paths:
        print("未找到任何 PDF 檔案。", file=sys.stderr)
        return 1

    output_dir = Path(args.output_dir) if args.output_dir else None

    def on_progress(idx: int, total: int, result) -> None:
        tag = result.status.value.upper()
        out = f" -> {result.output_path}" if result.output_path else ""
        print(f"[{idx}/{total}] [{tag}] {result.source_path.name}: {result.message}{out}")

    if args.to_word or args.to_excel or args.to_ppt:
        tasks = [ConvertTask(source_path=p) for p in pdf_paths]
        if args.to_word:
            results = convert_batch_to_word(
                tasks=tasks,
                global_password=args.password,
                output_dir=output_dir,
                engine=ConvertEngine(args.engine),
                on_progress=on_progress,
            )
        elif args.to_excel:
            sheet_mode = (
                ExcelSheetMode.SINGLE_SHEET if args.merge_sheets else ExcelSheetMode.PER_PAGE
            )
            results = convert_batch_to_excel(
                tasks=tasks,
                global_password=args.password,
                output_dir=output_dir,
                sheet_mode=sheet_mode,
                on_progress=on_progress,
            )
        else:
            results = convert_batch_to_ppt(
                tasks=tasks,
                global_password=args.password,
                output_dir=output_dir,
                aspect_ratio=SlideAspectRatio(args.slide_ratio),
                layout_mode=PptLayoutMode(args.ppt_mode),
                on_progress=on_progress,
            )
        failed = sum(
            1
            for r in results
            if r.status in (ConvertStatus.WRONG_PASSWORD, ConvertStatus.NEEDS_PASSWORD, ConvertStatus.ERROR)
        )
        return 1 if failed > 0 else 0

    tasks = [UnlockTask(source_path=p) for p in pdf_paths]
    suffix = "" if (output_dir and args.suffix == "_unlocked") else args.suffix
    results = unlock_batch(
        tasks=tasks,
        global_password=args.password,
        output_dir=output_dir,
        suffix=suffix,
        overwrite=args.overwrite,
        skip_already_unlocked=not args.include_unlocked,
        on_progress=on_progress,
    )
    failed = sum(
        1
        for r in results
        if r.status in (UnlockStatus.WRONG_PASSWORD, UnlockStatus.NEEDS_PASSWORD, UnlockStatus.ERROR)
    )
    return 1 if failed > 0 else 0


if __name__ == "__main__":
    raise SystemExit(main())
