# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['generacion_constancia.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=['config', 'utils', 'excel_ops', 'docx_gen', 'google_sync', 'ui_widgets', 'dialogs', 'tab_generador', 'tab_registro'],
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
    name='Generador de Constancias con QR',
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
    icon=['logo.ico'],
)
