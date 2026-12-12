# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for Crate Designer Studio (--onedir desktop app)."""
from pathlib import Path
from PyInstaller.utils.hooks import collect_all, collect_submodules

ROOT = Path(SPECPATH).resolve().parent

hiddenimports = (
    collect_submodules("uvicorn")
    + collect_submodules("fastapi")
    + collect_submodules("starlette")
    + collect_submodules("webview")
    + ["openpyxl", "win32com.client", "pythoncom", "pywintypes"]
)

extra_binaries = []
extra_datas = []
try:
    r_datas, r_bins, r_hidden = collect_all("rhino3dm")
    extra_datas += list(r_datas)
    extra_binaries += list(r_bins)
    hiddenimports += list(r_hidden)
except Exception:
    pass

a = Analysis(
    [str(ROOT / "crate_app" / "__main__.py")],
    pathex=[str(ROOT)],
    binaries=extra_binaries,
    datas=[
        (str(ROOT / "crate_engine" / "data"), "crate_engine/data"),
        (str(ROOT / "crate_engine" / "cad" / "_freecad_worker.py"), "crate_engine/cad"),
        (str(ROOT / "crate_app" / "static"), "crate_app/static"),
    ] + extra_datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "tkinter.test",
        "pygame",
        "matplotlib",
        "scipy",
        "pytest",
        "numpy",
        "PIL",
        "Pillow",
        "cryptography",
        "pandas",
        "IPython",
        "pydoc",
        "unittest",
    ],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="CrateDesigner",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    icon=str(ROOT / "crate_app" / "static" / "icon.ico"),
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="CrateDesigner",
)
