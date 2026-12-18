# -*- mode: python ; coding: utf-8 -*-
import os
from PyInstaller.utils.win32.versioninfo import (
    VSVersionInfo, FixedFileInfo, StringFileInfo, StringTable, StringStruct,
    VarFileInfo, VarStruct,
)

_here = os.path.dirname(os.path.abspath(SPEC))
VERSION = open(os.path.join(_here, "VERSION"), encoding="utf-8").read().strip()
# VERSION → 4-part tuple for Windows FixedFileInfo (major, minor, patch, build)
_parts = [int(p) for p in VERSION.split(".")] + [0, 0, 0, 0]
_ver4 = tuple(_parts[:4])

version_info = VSVersionInfo(
    ffi=FixedFileInfo(filevers=_ver4, prodvers=_ver4, mask=0x3f, flags=0x0,
                      OS=0x40004, fileType=0x1, subtype=0x0, date=(0, 0)),
    kids=[
        StringFileInfo([
            StringTable("040904B0", [
                StringStruct("CompanyName",      "TJ825"),
                StringStruct("FileDescription",  "IQC RPA (EHLLAPI)"),
                StringStruct("FileVersion",      VERSION),
                StringStruct("InternalName",     "rpa_iqc"),
                StringStruct("OriginalFilename", f"rpa_iqc_{VERSION}.exe"),
                StringStruct("ProductName",      "IQC RPA"),
                StringStruct("ProductVersion",   VERSION),
            ]),
        ]),
        VarFileInfo([VarStruct("Translation", [0x0409, 1200])]),
    ],
)


a = Analysis(
    ['rpa_iqc.py'],
    pathex=[],
    binaries=[],
    datas=[('VERSION', '.'), ('iqc.ico', '.')],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pystray', 'PIL', 'PIL.Image', 'PIL.ImageTk', 'six'],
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
    name=f'rpa_iqc_{VERSION}',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=['vcruntime140.dll', 'python311.dll'],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['iqc.ico'],
    version=version_info,
)
