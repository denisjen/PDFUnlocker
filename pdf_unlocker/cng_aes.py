"""Windows CNG (bcrypt.dll) AES provider for pypdf.

On Windows environments with Smart App Control / WDAC enabled, third-party
native wheels like ``cryptography`` may be blocked from loading unsigned DLLs.
This module provides a drop-in AES-128/AES-256 backend backed by Windows'
built-in, Microsoft-signed ``bcrypt.dll`` (CNG) so ``pypdf`` can decrypt and
encrypt AES-128 and AES-256 PDFs with full hardware acceleration.
"""

from __future__ import annotations

import ctypes
import secrets
import sys
from ctypes import wintypes

from pypdf._crypt_providers._base import CryptBase
from pypdf._utils import logger_warning
from pypdf.errors import PdfStreamError

BCRYPT_AES_ALGORITHM = "AES"
BCRYPT_CHAINING_MODE = "ChainingMode"
BCRYPT_CHAIN_MODE_CBC = "ChainingModeCBC"
BCRYPT_CHAIN_MODE_ECB = "ChainingModeECB"

STATUS_SUCCESS = 0


def _pkcs7_pad(data: bytes, block_size: int = 16) -> bytes:
    pad_len = block_size - (len(data) % block_size)
    return data + bytes([pad_len]) * pad_len


def _pkcs7_unpad(data: bytes, block_size: int = 16) -> bytes:
    if not data or len(data) % block_size != 0:
        raise ValueError("Invalid padded data length")
    pad_len = data[-1]
    if pad_len < 1 or pad_len > block_size:
        raise ValueError(f"Invalid PKCS7 padding byte: {pad_len}")
    if data[-pad_len:] != bytes([pad_len]) * pad_len:
        raise ValueError("Corrupted PKCS7 padding bytes")
    return data[:-pad_len]


class _WindowsCNGAes:
    """Thin ctypes wrapper around Windows CNG bcrypt.dll for AES-ECB and AES-CBC."""

    def __init__(self) -> None:
        self._bcrypt = ctypes.WinDLL("bcrypt")
        self._configure_signatures()

    def _configure_signatures(self) -> None:
        b = self._bcrypt
        c_void_p = ctypes.c_void_p
        c_ulong = wintypes.ULONG
        c_wchar_p = wintypes.LPCWSTR
        c_long = ctypes.c_long

        b.BCryptOpenAlgorithmProvider.argtypes = [
            ctypes.POINTER(c_void_p),
            c_wchar_p,
            c_wchar_p,
            c_ulong,
        ]
        b.BCryptOpenAlgorithmProvider.restype = c_long

        b.BCryptCloseAlgorithmProvider.argtypes = [c_void_p, c_ulong]
        b.BCryptCloseAlgorithmProvider.restype = c_long

        b.BCryptSetProperty.argtypes = [
            c_void_p,
            c_wchar_p,
            ctypes.c_char_p,
            c_ulong,
            c_ulong,
        ]
        b.BCryptSetProperty.restype = c_long

        b.BCryptGenerateSymmetricKey.argtypes = [
            c_void_p,
            ctypes.POINTER(c_void_p),
            c_void_p,
            c_ulong,
            ctypes.c_char_p,
            c_ulong,
            c_ulong,
        ]
        b.BCryptGenerateSymmetricKey.restype = c_long

        b.BCryptDestroyKey.argtypes = [c_void_p]
        b.BCryptDestroyKey.restype = c_long

        b.BCryptEncrypt.argtypes = [
            c_void_p,
            ctypes.c_char_p,
            c_ulong,
            c_void_p,
            ctypes.c_char_p,
            c_ulong,
            ctypes.c_char_p,
            c_ulong,
            ctypes.POINTER(c_ulong),
            c_ulong,
        ]
        b.BCryptEncrypt.restype = c_long

        b.BCryptDecrypt.argtypes = [
            c_void_p,
            ctypes.c_char_p,
            c_ulong,
            c_void_p,
            ctypes.c_char_p,
            c_ulong,
            ctypes.c_char_p,
            c_ulong,
            ctypes.POINTER(c_ulong),
            c_ulong,
        ]
        b.BCryptDecrypt.restype = c_long

    def _check_status(self, status: int, op: str) -> None:
        if status != STATUS_SUCCESS:
            raise OSError(f"Windows CNG {op} failed with NTSTATUS 0x{status & 0xFFFFFFFF:08X}")

    def _run_cipher(
        self,
        *,
        mode: str,
        key: bytes,
        data: bytes,
        iv: bytes | None,
        encrypt: bool,
    ) -> bytes:
        if not data:
            return b""
        if len(data) % 16 != 0:
            raise ValueError(f"AES block data length must be a multiple of 16, got {len(data)}")

        alg_handle = ctypes.c_void_p()
        key_handle = ctypes.c_void_p()
        try:
            self._check_status(
                self._bcrypt.BCryptOpenAlgorithmProvider(
                    ctypes.byref(alg_handle),
                    BCRYPT_AES_ALGORITHM,
                    None,
                    0,
                ),
                "BCryptOpenAlgorithmProvider",
            )

            mode_utf16 = (mode + "\x00").encode("utf-16-le")
            self._check_status(
                self._bcrypt.BCryptSetProperty(
                    alg_handle,
                    BCRYPT_CHAINING_MODE,
                    mode_utf16,
                    len(mode_utf16),
                    0,
                ),
                "BCryptSetProperty",
            )

            self._check_status(
                self._bcrypt.BCryptGenerateSymmetricKey(
                    alg_handle,
                    ctypes.byref(key_handle),
                    None,
                    0,
                    key,
                    len(key),
                    0,
                ),
                "BCryptGenerateSymmetricKey",
            )

            # BCryptEncrypt/Decrypt mutates the IV buffer in-place, so pass a fresh copy
            iv_buf = ctypes.create_string_buffer(iv, len(iv)) if iv is not None else None
            iv_len = len(iv) if iv is not None else 0
            out_buf = ctypes.create_string_buffer(len(data))
            out_len = wintypes.ULONG(0)

            fn = self._bcrypt.BCryptEncrypt if encrypt else self._bcrypt.BCryptDecrypt
            self._check_status(
                fn(
                    key_handle,
                    data,
                    len(data),
                    None,
                    iv_buf,
                    iv_len,
                    out_buf,
                    len(data),
                    ctypes.byref(out_len),
                    0,  # No padding; pypdf/CryptAES handles padding explicitly
                ),
                "BCryptEncrypt" if encrypt else "BCryptDecrypt",
            )
            return out_buf.raw[: out_len.value]
        finally:
            if key_handle.value:
                self._bcrypt.BCryptDestroyKey(key_handle)
            if alg_handle.value:
                self._bcrypt.BCryptCloseAlgorithmProvider(alg_handle, 0)

    def aes_ecb_encrypt(self, key: bytes, data: bytes) -> bytes:
        return self._run_cipher(mode=BCRYPT_CHAIN_MODE_ECB, key=key, data=data, iv=None, encrypt=True)

    def aes_ecb_decrypt(self, key: bytes, data: bytes) -> bytes:
        return self._run_cipher(mode=BCRYPT_CHAIN_MODE_ECB, key=key, data=data, iv=None, encrypt=False)

    def aes_cbc_encrypt(self, key: bytes, iv: bytes, data: bytes) -> bytes:
        return self._run_cipher(mode=BCRYPT_CHAIN_MODE_CBC, key=key, data=data, iv=iv, encrypt=True)

    def aes_cbc_decrypt(self, key: bytes, iv: bytes, data: bytes) -> bytes:
        return self._run_cipher(mode=BCRYPT_CHAIN_MODE_CBC, key=key, data=data, iv=iv, encrypt=False)


_cng_backend: _WindowsCNGAes | None = None


def _get_backend() -> _WindowsCNGAes:
    global _cng_backend
    if _cng_backend is None:
        _cng_backend = _WindowsCNGAes()
    return _cng_backend


def aes_ecb_encrypt(key: bytes, data: bytes) -> bytes:
    return _get_backend().aes_ecb_encrypt(key, data)


def aes_ecb_decrypt(key: bytes, data: bytes) -> bytes:
    return _get_backend().aes_ecb_decrypt(key, data)


def aes_cbc_encrypt(key: bytes, iv: bytes, data: bytes) -> bytes:
    return _get_backend().aes_cbc_encrypt(key, iv, data)


def aes_cbc_decrypt(key: bytes, iv: bytes, data: bytes) -> bytes:
    return _get_backend().aes_cbc_decrypt(key, iv, data)


class CryptAES(CryptBase):
    """pypdf-compatible CryptAES implementation backed by Windows CNG."""

    def __init__(self, key: bytes) -> None:
        self._key = key

    def encrypt(self, data: bytes) -> bytes:
        iv = secrets.token_bytes(16)
        padded = _pkcs7_pad(data, 16)
        return iv + aes_cbc_encrypt(self._key, iv, padded)

    def decrypt(self, data: bytes, *, strict: bool = True) -> bytes:
        iv = data[:16]
        ciphertext = data[16:]
        if not ciphertext:
            return ciphertext

        if not strict and len(ciphertext) % 16 != 0:
            logger_warning("Adding missing padding.", source=__name__)
            ciphertext = _pkcs7_pad(ciphertext, 16)

        try:
            padded_data = aes_cbc_decrypt(self._key, iv, ciphertext)
        except ValueError as exc:
            raise PdfStreamError(exc) from exc

        try:
            return _pkcs7_unpad(padded_data, 16)
        except ValueError as exc:
            if strict:
                raise PdfStreamError(exc) from exc
            logger_warning(
                "Ignoring padding error: %(exception)s",
                source=__name__,
                exception=exc,
            )
            pad_byte = padded_data[-1]
            return padded_data[:-pad_byte] if 0 < pad_byte <= len(padded_data) else padded_data


_installed = False


def ensure_aes_provider() -> str:
    """Ensure pypdf has a working AES provider; falls back to Windows CNG if needed."""
    global _installed
    import pypdf._crypt_providers as providers

    if providers.crypt_provider[0] != "local_crypt_fallback":
        return providers.crypt_provider[0]

    if _installed:
        return "windows_cng"

    if sys.platform != "win32":
        return providers.crypt_provider[0]

    # Verify bcrypt.dll is usable before patching pypdf
    _get_backend()

    patch_map = {
        "CryptAES": CryptAES,
        "aes_ecb_encrypt": aes_ecb_encrypt,
        "aes_ecb_decrypt": aes_ecb_decrypt,
        "aes_cbc_encrypt": aes_cbc_encrypt,
        "aes_cbc_decrypt": aes_cbc_decrypt,
        "crypt_provider": ("windows_cng", "bcrypt.dll"),
    }

    for name, value in patch_map.items():
        setattr(providers, name, value)

    # Also update pypdf._encryption if it was already imported before us
    enc_mod = sys.modules.get("pypdf._encryption")
    if enc_mod is not None:
        for name in ("CryptAES", "aes_ecb_encrypt", "aes_ecb_decrypt", "aes_cbc_encrypt", "aes_cbc_decrypt"):
            setattr(enc_mod, name, patch_map[name])

    _installed = True
    return "windows_cng"
