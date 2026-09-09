# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec for the Walmart listing automation GUI app.
#
# Build:  py -m PyInstaller packaging/walmart_app.spec --noconfirm
# The frozen app keeps config/, templates/, scripts/ external, next to the exe
# (the CLI chdirs to the exe directory at startup when frozen).
import os

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

SRC = os.path.normpath(os.path.join(SPECPATH, "..", "src"))
datas = collect_data_files("gooey") + collect_data_files("openpyxl")
hiddenimports = (
    collect_submodules("openpyxl")
    + collect_submodules("gooey")
    + collect_submodules("walmart_xlsx_automation")
    + collect_submodules("PIL")
    + ["xlrd", "six"]
)

a = Analysis(
    [os.path.join(SRC, "walmart_xlsx_automation", "app_gui.py")],
    pathex=[SRC],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    runtime_hooks=[],
    excludes=["tkinter.test", "lib2to3", "pydoc_data"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="沃尔玛上架助手",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="沃尔玛上架助手",
)
