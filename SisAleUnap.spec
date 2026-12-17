# -*- mode: python ; coding: utf-8 -*-

import sys
import customtkinter

sys.path.insert(0, '.')
from modules.constantes import VERSION

NOMBRE_EXE = f'SisAleUnap-v{VERSION}'

a = Analysis(
    ['sistema_examenes.py'],
    pathex=[],
    binaries=[],
    datas=[
        (customtkinter.__path__[0], 'customtkinter/'),
    ],
    hiddenimports=[
        'pythoncom',
        'pywintypes',
        'win32com',
        'win32com.client',
        'win32com.client.dynamic',
        'win32com.client.gencache',
        'win32com.server',
        'win32com.server.util',
        'win32api',
        'win32con',
        'openpyxl',
        'openpyxl.styles',
        'tkinter',
        'tkinter.filedialog',
        'tkinter.messagebox',
    ],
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
    name=NOMBRE_EXE,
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
