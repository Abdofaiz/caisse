# -*- mode: python ; coding: utf-8 -*-


block_cipher = None


a = Analysis(
    ['caisse_gui.py'],
    pathex=[],
    binaries=[],
    datas=[('images', 'images'), ('categories.json', '.'), ('users.json', '.'), ('settings.json', '.')],
    hiddenimports=['PIL._tkinter_finder', 'openpyxl', 'tkcalendar', 'telegram', 'telegram.ext', 'telegram.error', 'telegram.constants', 'telegram.utils', 'telegram.utils.helpers', 'telegram.utils.request', 'telegram.utils.types'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)
pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='CafeZaid',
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
)
app = BUNDLE(
    exe,
    name='CafeZaid.app',
    icon=None,
    bundle_identifier=None,
)
