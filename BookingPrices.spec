# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

# Selenium loads its browser modules on demand (e.g. webdriver.FirefoxOptions),
# so PyInstaller can't see them. Bundle the whole package, including the
# selenium-manager tool that downloads geckodriver.
sel_datas, sel_binaries, sel_hiddenimports = collect_all('selenium')


a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=sel_binaries,
    datas=sel_datas,
    # pandas imports openpyxl only when writing .xlsx
    hiddenimports=sel_hiddenimports + ['openpyxl'],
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
    name='BookingPrices',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['fish.ico'],
)
