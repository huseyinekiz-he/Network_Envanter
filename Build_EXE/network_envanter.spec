# -*- mode: python ; coding: utf-8 -*-
# PyInstaller derleme tanimi. Kullanim: build_exe.bat  (tek dosya)  veya  build_exe.bat onedir
import os
from PyInstaller.utils.hooks import collect_submodules

ONEDIR = os.environ.get("EXE_MODU", "onefile") == "onedir"

# netmiko / paramiko modullerinin tamami pakete girsin (suruculer dinamik secildigi icin guvenlik agi)
hiddenimports = (collect_submodules("netmiko") + collect_submodules("paramiko")
                 + ["openpyxl", "et_xmlfile", "serial", "scp"])
excludes = ["tkinter", "matplotlib", "numpy", "pandas", "scipy", "IPython", "pytest"]

a = Analysis(
    ["network_envanter.py"],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=hiddenimports,
    hookspath=[],
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
)
pyz = PYZ(a.pure)

if ONEDIR:
    exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name="network_envanter",
              debug=False, bootloader_ignore_signals=False, strip=False, upx=False, console=True)
    coll = COLLECT(exe, a.binaries, a.datas, strip=False, upx=False, name="network_envanter")
else:
    exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name="network_envanter",
              debug=False, bootloader_ignore_signals=False, strip=False, upx=False,
              runtime_tmpdir=None, console=True)
