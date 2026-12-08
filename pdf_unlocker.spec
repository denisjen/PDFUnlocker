# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for building standalone PDFUnlocker.exe."""

from PyInstaller.utils.hooks import collect_data_files

ctk_datas = collect_data_files("customtkinter")

a = Analysis(
    ["main.py"],
    pathex=[],
    binaries=[],
    datas=[
        *ctk_datas,
        ("assets/app.ico", "assets"),
    ],
    hiddenimports=[
        "pdf_unlocker.cng_aes",
        "pdf_unlocker.donation",
        "pdf_unlocker.engine",
        "pdf_unlocker.gui",
        "pdf_unlocker.i18n",
        "pdf_unlocker.office_converters",
        "pdf_unlocker.win_dnd",
        "pdf_unlocker.word_converter",
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "cryptography",
        "cffi",
        "pycparser",
        "pytest",
        "_pytest",
        "pygments",
    ],
    noarchive=False,
    optimize=1,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="PDFUnlocker",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon="assets/app.ico",
)
