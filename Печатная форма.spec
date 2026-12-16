# -*- mode: python ; coding: utf-8 -*-
import re

from PyInstaller.utils.hooks import collect_all

# Версия — единая точка в app/main.py (APP_VERSION); отсюда попадает в имя exe
_m = re.search(r'^APP_VERSION\s*=\s*"([^"]+)"', open('app/main.py', encoding='utf-8').read(), re.M)
APP_VERSION = _m.group(1) if _m else '0.0'

datas = [('app/assets', 'assets')]
binaries = []
hiddenimports = []
tmp_ret = collect_all('pypdfium2')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('pypdfium2_raw')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]


a = Analysis(
    ['app\\main.py'],
    pathex=['app'],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['numpy', 'lxml', 'ssl', 'pandas', 'pdfplumber', 'pdfminer', 'cryptography', 'customtkinter', 'tkinterdnd2', 'tkdnd'],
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
    name=f'Печатная форма v.{APP_VERSION}',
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
    icon=['_build\\icon.ico'],
)
