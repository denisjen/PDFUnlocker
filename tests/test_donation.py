"""Unit tests for voluntary PayPal donation URL builder and config validation."""

from __future__ import annotations

import json
from pathlib import Path

from pdf_unlocker.donation import (
    DEFAULT_PAYPAL_URL,
    build_paypal_url,
    get_paypal_base_url,
    is_valid_paypal_url,
)


def test_is_valid_paypal_url() -> None:
    assert is_valid_paypal_url("https://www.paypal.com/paypalme/denisjen") is True
    assert is_valid_paypal_url("https://paypal.me/denisjen") is True
    assert is_valid_paypal_url("https://www.paypal.com/donate/?hosted_button_id=ABC123") is True
    assert is_valid_paypal_url("http://www.paypal.com/paypalme/denisjen") is False
    assert is_valid_paypal_url("https://evil.example.com/paypalme/denisjen") is False
    assert is_valid_paypal_url("javascript:alert(1)") is False


def test_build_paypal_url_for_paypalme_and_donate_button() -> None:
    # PayPal.Me appends /<amount>USD cleanly
    assert (
        build_paypal_url("https://www.paypal.com/paypalme/denisjen/", amount_usd=5)
        == "https://www.paypal.com/paypalme/denisjen/5USD"
    )
    assert (
        build_paypal_url("https://paypal.me/denisjen", amount_usd=10)
        == "https://paypal.me/denisjen/10USD"
    )
    assert (
        build_paypal_url("https://www.paypal.com/paypalme/denisjen", amount_usd=None)
        == "https://www.paypal.com/paypalme/denisjen"
    )

    # Hosted donate URL with query parameters is preserved untouched
    hosted = "https://www.paypal.com/donate/?hosted_button_id=XYZ987"
    assert build_paypal_url(hosted, amount_usd=5) == hosted

    # Invalid URL falls back safely to DEFAULT_PAYPAL_URL
    assert build_paypal_url("https://not-paypal.test/pay", amount_usd=3).startswith(DEFAULT_PAYPAL_URL)


def test_get_paypal_base_url_config_override(tmp_path: Path) -> None:
    cfg = tmp_path / "config.json"
    assert get_paypal_base_url(cfg) == DEFAULT_PAYPAL_URL

    cfg.write_text(
        json.dumps({"paypal_url": "https://paypal.me/customcreator"}),
        encoding="utf-8",
    )
    assert get_paypal_base_url(cfg) == "https://paypal.me/customcreator"

    # Untrusted domain in config is ignored
    cfg.write_text(
        json.dumps({"paypal_url": "https://phishing.example.com/pay"}),
        encoding="utf-8",
    )
    assert get_paypal_base_url(cfg) == DEFAULT_PAYPAL_URL
