# -*- mode: python ; coding: utf-8 -*-
# Build a single-file, zero-install executable:
#   Linux:   pyinstaller ppt2pptx.spec
#   Windows: pyinstaller ppt2pptx.spec

import os
import sys

# The bare `pyinstaller` command does not put the spec directory on sys.path,
# but the spec imports the ppt2pptx package below.
sys.path.insert(0, os.path.abspath(SPECPATH))

from PyInstaller.utils.hooks import collect_submodules

hidden = collect_submodules("ppt2pptx")

a = Analysis(
    ["run.py"],
    pathex=["."],
    binaries=[],
    datas=[],
    hiddenimports=hidden,
    hookspath=[],
    runtime_hooks=[],
    excludes=["numpy", "pandas", "matplotlib", "PIL"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="ppt2pptx",
    console=False,          # GUI app; CLI messages go through a windowless run too
    upx=True,
    upx_exclude=[],
)
