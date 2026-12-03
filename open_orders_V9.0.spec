# -*- mode: python ; coding: utf-8 -*-

from pathlib import Path

project_folder = Path(SPECPATH)

a = Analysis(
    [str(project_folder / "open_orders_V9.0.py")],
    pathex=[str(project_folder)],
    binaries=[],
    datas=[
        (
            str(project_folder / "Masterdata" / "artikelen segway.xlsx"),
            "Masterdata",
        )
    ],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="open_orders_V9.0",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=[str(project_folder / "open_orders.ico")],
)
