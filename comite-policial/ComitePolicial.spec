# -*- mode: python ; coding: utf-8 -*-
# Compilacion: pyinstaller --noconfirm --clean ComitePolicial.spec   (o build.bat)
# La plantilla .pptx y el .env quedan FUERA del .exe (build.bat los copia a dist\).
import glob
import os

_raiz = os.path.abspath(SPECPATH)
_assets = os.path.join(_raiz, 'assets')
_icos = sorted(glob.glob(os.path.join(_assets, '*.ico')))
_logo_std = os.path.join(_assets, 'logo.ico')
_ico = _logo_std if os.path.isfile(_logo_std) else (_icos[0] if _icos else None)
_datas = [(_ico, 'assets')] if _ico else []

a = Analysis(
    ['run.py'],
    pathex=[],
    binaries=[],
    datas=_datas,
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pandas', 'numpy', 'customtkinter', 'matplotlib', 'scipy'],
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
    name='ComitePolicial',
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
    icon=_ico,
)
