# -*- mode: python ; coding: utf-8 -*-
# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

a = Analysis(
    ['Nhap02.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('VTLotusAIO.ui', '.'),  # File UI
        ('nhaplieuapihienportal.json', '.'),  # File JSON credentials
        ('LayDulieubandau.py', '.'),  # Các module Python liên quan
        ('Kiemtrangay.py', '.'),
        ('XulybangGemini.py', '.'),
    ],
    hiddenimports=[
        'PyQt6',
        'PyQt6.QtCore',
        'PyQt6.QtGui',
        'PyQt6.QtWidgets',
        'pandas',
        'openpyxl',
        'lxml',
        'pillow',
        'google.generativeai',
        'mailmerge',
        'requests',
        'gspread',
        'oauth2client',
    ],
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
    name='VTLotusAIO',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,  # Đổi thành False nếu không muốn hiện console
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,  # Thêm đường dẫn icon nếu có: icon='icon.ico'
)

a = Analysis(
    ['Nhap02.py'],
    pathex=[],
    binaries=[],
    datas=[],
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
    name='Nhap02',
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
)
