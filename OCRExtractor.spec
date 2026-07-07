# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=[],
    datas=[('pictures', 'pictures'), ('C:\\Users\\Aaryan Saxena\\.paddlex\\official_models', 'official_models'), ('C:\\Users\\Aaryan Saxena\\AppData\\Local\\Programs\\Python\\Python310\\lib\\site-packages\\paddlex\\configs', 'paddlex\\configs'), ('C:\\Users\\Aaryan Saxena\\AppData\\Local\\Programs\\Python\\Python310\\lib\\site-packages\\paddle\\libs', 'paddle\\libs')],
    hiddenimports=['paddlex', 'paddleocr', 'fitz', 'cv2', 'numpy', 'pandas', 'PIL', 'openpyxl', 'openpyxl.styles', 'customtkinter'],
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
    name='OCRExtractor',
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
