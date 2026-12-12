# -*- mode: python ; coding: utf-8 -*-
# 单文件版本 - 所有内容打包成一个exe
import os
from PyInstaller.utils.hooks import collect_all
pdf_data, pdf_bins, pdf_imports = collect_all("pypdfium2_raw")

from PyInstaller.utils.hooks import collect_data_files
pdf_data.extend(collect_data_files("pypdfium2"))
import sys
expat = os.path.join(sys.prefix,'Library','bin','libexpat.dll')
if os.path.isfile(expat):
    pdf_bins.append((expat,'.'))
block_cipher = None

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=pdf_bins.copy(),
    datas=[
        *pdf_data,
        ('assets', 'assets'),  # 包含资源文件
    ],
    hiddenimports=[
        *pdf_imports,
        'PyQt5',
        'PyQt5.QtCore',
        'PyQt5.QtGui',
        'PyQt5.QtWidgets',
        'qfluentwidgets',
        'click',
        'docx',
        'win32com',
        'win32com.client',
        'pythoncom',
        'pywintypes',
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
    name='CCD',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,  # 不显示控制台窗口
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='assets/logo.ico' if os.path.exists('assets/logo.ico') else None,
)
