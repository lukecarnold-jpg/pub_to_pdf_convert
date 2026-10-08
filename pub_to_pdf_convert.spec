# -*- mode: python ; coding: utf-8 -*-
#
# The single source of truth for the PyInstaller build. build_exe.bat and
# the CI workflow both build from this file; change build options here.
import os

from PyInstaller.utils.hooks import collect_data_files
from PyInstaller.utils.hooks import collect_submodules

datas = []
hiddenimports = ['pythoncom', 'pywintypes', 'win32com.client', 'win32com.client.dynamic']
datas += collect_data_files('sv_ttk')
datas += collect_data_files('ttkbootstrap')
hiddenimports += collect_submodules('win32com')

# gui.py loads these optional packages with importlib.import_module(), which
# PyInstaller can't see, so they must be listed or the EXE silently falls
# back to plain Tk styling / no drag and drop. Listing tkinterdnd2 also
# triggers its PyInstaller hook, which bundles the native tkdnd library.
hiddenimports += collect_submodules('ttkbootstrap')
hiddenimports += ['sv_ttk', 'tkinterdnd2']

# Optional app icon: used for the EXE and bundled for the window icon.
icon_path = os.path.join(SPECPATH, 'icon.ico')
icon = icon_path if os.path.exists(icon_path) else None
if icon:
    datas.append((icon_path, '.'))


a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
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
    name='pub_to_pdf_convert',
    icon=icon,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    # UPX-packed executables are a common trigger for antivirus false
    # positives, and the size saving is small for this app.
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
