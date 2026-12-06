# -*- mode: python ; coding: utf-8 -*-

import os
from glob import glob

template_files = [
    path
    for pattern in ("*.xlsx", "*.xlsm")
    for path in glob(os.path.join(SPECPATH, pattern))
    if "TEMPLATE" in os.path.basename(path).upper()
]

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=[],
    datas=[(path, '.') for path in template_files],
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
    [],
    exclude_binaries=True,
    name='sf10_app',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='sf10_app',
)
