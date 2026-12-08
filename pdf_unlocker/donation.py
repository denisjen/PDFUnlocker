"""Voluntary PayPal donation configuration and URL helpers for PDF Toolbox."""

from __future__ import annotations

import json
import webbrowser
from pathlib import Path
from urllib.parse import urlparse

# Replace with your own PayPal.Me link (e.g. "https://www.paypal.com/paypalme/YourHandle")
# or a PayPal Hosted Donate Button URL (e.g. "https://www.paypal.com/donate/?hosted_button_id=XXXX").
DEFAULT_PAYPAL_URL = "https://www.paypal.com/paypalme/denisjen"

# Suggested voluntary amounts in USD (None = let supporter type any amount on PayPal)
SUGGESTED_AMOUNTS_USD: tuple[int | None, ...] = (3, 5, 10, None)


def _default_config_path() -> Path:
    return Path.home() / ".pdf_toolbox_config.json"


def is_valid_paypal_url(url: str) -> bool:
    """Ensure donation URL is a valid HTTPS PayPal link."""
    try:
        parsed = urlparse(url.strip())
    except Exception:  # noqa: BLE001
        return False
    if parsed.scheme != "https":
        return False
    host = (parsed.hostname or "").lower()
    return host in ("paypal.me", "www.paypal.me", "paypal.com", "www.paypal.com")


def get_paypal_base_url(config_path: Path | None = None) -> str:
    """Return configured PayPal donation URL (allows optional override in user config)."""
    cfg = config_path or _default_config_path()
    try:
        if cfg.exists():
            data = json.loads(cfg.read_text(encoding="utf-8"))
            custom_url = data.get("paypal_url")
            if isinstance(custom_url, str) and is_valid_paypal_url(custom_url):
                return custom_url.strip()
    except Exception:  # noqa: BLE001
        pass
    return DEFAULT_PAYPAL_URL


def build_paypal_url(
    base_url: str | None = None,
    amount_usd: int | float | None = None,
    currency: str = "USD",
) -> str:
    """Build a PayPal payment URL, appending amount cleanly for PayPal.Me links."""
    raw = (base_url or get_paypal_base_url()).strip()
    if not is_valid_paypal_url(raw):
        raw = DEFAULT_PAYPAL_URL

    if amount_usd is None or amount_usd <= 0:
        return raw

    parsed = urlparse(raw)
    host = (parsed.hostname or "").lower()
    path_lower = (parsed.path or "").lower()

    # PayPal.Me supports appending /<amount><CURRENCY> directly (e.g. /5USD)
    is_paypal_me = host in ("paypal.me", "www.paypal.me") or "/paypalme/" in path_lower
    if is_paypal_me and not parsed.query:
        clean_base = raw.rstrip("/")
        amt_str = str(int(amount_usd)) if float(amount_usd).is_integer() else f"{amount_usd:.2f}"
        return f"{clean_base}/{amt_str}{currency.upper()}"

    # Hosted Donate Button or custom query links are opened as-is
    return raw


def open_paypal_donation(
    amount_usd: int | float | None = None,
    base_url: str | None = None,
) -> str:
    """Open the voluntary PayPal support page in the user's default browser."""
    url = build_paypal_url(base_url=base_url, amount_usd=amount_usd)
    webbrowser.open(url)
    return url
