# -*- mode: python ; coding: utf-8 -*-
# Build a single-file, zero-install executable:
#   Linux:   pyinstaller ppt2pptx.spec
#   Windows: pyinstaller ppt2pptx.spec

from PyInstaller.utils.hooks import collect_submodules

import ppt2pptx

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
