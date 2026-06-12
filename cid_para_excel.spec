# -*- mode: python ; coding: utf-8 -*-
# Arquivo de configuracao PyInstaller
# Para gerar o .exe no Windows:
#   1. Abrir CMD na pasta onde estao este .spec e o cid_to_excel_final.py
#   2. Executar: pip install pyinstaller openpyxl
#   3. Executar: pyinstaller cid_para_excel.spec

a = Analysis(
    ['cid_to_excel_final.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=['openpyxl', 'openpyxl.styles', 'openpyxl.utils',
                   'openpyxl.worksheet', 'openpyxl.workbook',
                   'xml.etree.ElementTree', 'zipfile', 'collections'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='cid_para_excel',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,   # mostra o CMD com o progresso
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,
)
