# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller Spec file for Card Scanner.
Bundles CustomTkinter, RapidOCR ONNX models, and app assets into a standalone distribution.
Works on Windows 10/11 and macOS (Intel & Apple Silicon).
"""

import sys
import os
from pathlib import Path
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

block_cipher = None

# Base repository directory
project_root = Path(os.path.abspath(SPEC)).parent.parent
card_scanner_dir = project_root / "card_scanner"
assets_dir = card_scanner_dir / "assets"

# Collect data files for RapidOCR (bundled ONNX models, config.yaml) and CustomTkinter (themes, json)
datas = []
datas += collect_data_files("rapidocr_onnxruntime")
datas += collect_data_files("customtkinter")

# Add application icons and assets
if assets_dir.is_dir():
    datas.append((str(assets_dir), "card_scanner/assets"))

# Collect submodules to prevent missing import errors
hiddenimports = [
    "PIL._tkinter_finder",
    "openpyxl",
    "platformdirs",
    "darkdetect",
]
hiddenimports += collect_submodules("rapidocr_onnxruntime")
hiddenimports += collect_submodules("customtkinter")

# Select platform-specific icon
if sys.platform.startswith("win"):
    icon_file = str(assets_dir / "icon.ico")
elif sys.platform.startswith("darwin"):
    icon_file = str(assets_dir / "icon.icns")
else:
    icon_file = str(assets_dir / "icon.png")

if not os.path.isfile(icon_file):
    icon_file = None

a = Analysis(
    [str(project_root / "run.py")],
    pathex=[str(project_root)],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["tesseract", "pytesseract", "matplotlib", "scipy", "notebook"],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(
    a.pure,
    a.zipped_data,
    cipher=block_cipher
)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="Card Scanner",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,  # No terminal console window
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=icon_file,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name="Card Scanner",
)

# macOS Application Bundle (.app)
if sys.platform.startswith("darwin"):
    app = BUNDLE(
        coll,
        name="Card Scanner.app",
        icon=icon_file,
        bundle_identifier="com.cardscanner.app",
        info_plist={
            "CFBundleShortVersionString": "1.0.0",
            "CFBundleVersion": "1.0.0",
            "CFBundleName": "Card Scanner",
            "CFBundleDisplayName": "Card Scanner",
            "NSHighResolutionCapable": "True",
            "LSMinimumSystemVersion": "10.15.0",
        },
    )
