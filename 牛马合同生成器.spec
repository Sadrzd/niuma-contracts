# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files
from PyInstaller.utils.hooks import collect_all

datas = [('templates', 'templates')]
binaries = []
hiddenimports = ['ui', 'ai_dialog', 'github_dialog', 'core', 'core.generator', 'core.library', 'core.models', 'core.docxfiller', 'core.xlsxfiller', 'core.importers', 'core.paths', 'core.money', 'core.reader', 'core.ocr', 'core.recycle', 'core.printing', 'core.rebuild', 'core.ai', 'core.gitsync', 'xlrd', 'openpyxl', 'docx', 'pdfplumber', 'pdfminer', 'pypdf']
datas += collect_data_files('pdfminer')
datas += collect_data_files('pdfplumber')
tmp_ret = collect_all('tkinterdnd2')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]


a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pandas', 'numpy', 'matplotlib', 'scipy'],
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
    name='牛马合同生成器',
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
    icon=['build/app.ico'],
)
