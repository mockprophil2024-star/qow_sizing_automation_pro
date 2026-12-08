# -*- mode: python ; coding: utf-8 -*-
# Folder ("onedir") build: starts in a fraction of a second. The old single-file build had to unpack itself
# into %TEMP% on every launch (slow, and often flagged by antivirus). UPX is off for the same reason.
from PyInstaller.utils.hooks import collect_all

datas = []
binaries = []
hiddenimports = ['win32com.client', 'pythoncom', 'socket', 'ssl', 'urllib.request', 'urllib.error']  # last four = online roster import
tmp_ret = collect_all('tkinterdnd2')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]

a = Analysis(
    ['qow_sizing_automation_pro.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # never needed by this app - keeps the folder small and loading quick
    excludes=['numpy', 'scipy', 'pandas', 'matplotlib', 'PyQt5', 'PyQt6', 'PySide2', 'PySide6', 'IPython', 'pytest'],
    noarchive=False,
    optimize=1,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='QOWSizingAutomationPro',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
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
    upx=False,
    upx_exclude=[],
    name='QOWSizingAutomationPro',
)
