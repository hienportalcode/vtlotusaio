# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

a = Analysis(
    ['Nhap02.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('nhaplieuapihienportal.json', '.'),
        ('VTLotusAIO.ui', '.'),
    ],
    hiddenimports=[
        'gspread',
        'google.oauth2.service_account',
        'google.auth',
        'google.auth.transport.requests',
        'google.generativeai',
        'PIL',
        'PIL.Image',
        'docx',
        'mailmerge',
        'lxml',
        'lxml.etree',
        'openpyxl',
        'pandas',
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
    console=True,  # Đặt False nếu muốn ẩn console
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,  # Thêm icon nếu muốn: icon='app.ico'
)
