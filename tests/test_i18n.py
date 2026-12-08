"""Unit tests for i18n translation catalogs and language preference persistence."""

from __future__ import annotations

import string
from pathlib import Path

from pdf_unlocker.i18n import (
    SUPPORTED_LANGUAGES,
    TRANSLATIONS,
    Translator,
    load_saved_language,
    save_language_preference,
)


def _extract_placeholders(template: str) -> set[str]:
    formatter = string.Formatter()
    return {
        field_name
        for _, field_name, _, _ in formatter.parse(template)
        if field_name is not None
    }


def test_all_languages_have_identical_keys_and_placeholders() -> None:
    assert set(SUPPORTED_LANGUAGES.keys()) == set(TRANSLATIONS.keys())
    assert {"zh_TW", "zh_CN", "en", "ja"}.issubset(TRANSLATIONS.keys())

    base_keys = set(TRANSLATIONS["zh_TW"].keys())
    for lang, catalog in TRANSLATIONS.items():
        assert set(catalog.keys()) == base_keys, f"Key mismatch in language '{lang}'"
        for key, value in catalog.items():
            assert isinstance(value, str) and value.strip() != "", f"Empty translation: {lang}.{key}"
            assert _extract_placeholders(value) == _extract_placeholders(
                TRANSLATIONS["zh_TW"][key]
            ), f"Placeholder mismatch for key '{key}' in '{lang}'"


def test_translator_switching_and_formatting() -> None:
    t = Translator(language="zh_TW")
    assert t.language == "zh_TW"
    assert "PDF 全能工具箱" in t.tr("header_title")
    assert t.tr("row_pages", count=5) == "5 頁"

    # Switch to Simplified Chinese by display label
    assert t.set_language("简体中文", persist=False) is True
    assert t.language == "zh_CN"
    assert t.tr("btn_add_files") == "＋ 添加 PDF 文件"
    assert t.tr("row_pages", count=5) == "5 页"

    # Switch to Japanese by display label
    assert t.set_language("日本語", persist=False) is True
    assert t.language == "ja"
    assert t.tr("header_title") == "🧰 PDF ツールボックス"
    assert t.tr("row_pages", count=5) == "5 ページ"

    # Switch to English by display label
    assert t.set_language("English", persist=False) is True
    assert t.language == "en"
    assert t.tr("header_title") == "🧰 PDF Toolbox"
    assert t.tr("row_pages", count=5) == "5 pages"

    # Switch back by code
    assert t.set_language("zh_TW", persist=False) is True
    assert t.language == "zh_TW"

    # Unknown language rejected gracefully
    assert t.set_language("klingon", persist=False) is False
    assert t.language == "zh_TW"


def test_language_preference_persistence(tmp_path: Path) -> None:
    cfg = tmp_path / "prefs.json"
    for lang in ("en", "zh_CN", "ja", "zh_TW"):
        save_language_preference(lang, config_path=cfg)
        assert load_saved_language(config_path=cfg) == lang
