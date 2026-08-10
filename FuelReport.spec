# -*- mode: python ; coding: utf-8 -*-

import os
import sys

from PyInstaller.utils.hooks import collect_submodules

python_root = sys.base_prefix
tcl_root = os.path.join(python_root, "tcl")


def collect_tree(source, destination):
    collected = []
    for current_root, _, filenames in os.walk(source):
        relative = os.path.relpath(current_root, source)
        target = destination if relative == "." else os.path.join(destination, relative)
        for filename in filenames:
            collected.append((os.path.join(current_root, filename), target))
    return collected


hidden_imports = collect_submodules("openpyxl") + collect_submodules("xlrd") + collect_submodules("tkinter") + ["_tkinter"]
tk_datas = collect_tree(os.path.join(tcl_root, "tcl8.6"), "_tcl_data")
tk_datas += collect_tree(os.path.join(tcl_root, "tk8.6"), "_tk_data")
tk_binaries = [
    (os.path.join(python_root, "DLLs", "_tkinter.pyd"), "."),
    (os.path.join(python_root, "DLLs", "tcl86t.dll"), "."),
    (os.path.join(python_root, "DLLs", "tk86t.dll"), "."),
]

a = Analysis(
    ["src/main.py"],
    pathex=["src"],
    binaries=tk_binaries,
    datas=tk_datas,
    hiddenimports=hidden_imports,
    hookspath=["pyinstaller_hooks"],
    hooksconfig={},
    runtime_hooks=["pyinstaller_hooks/runtime_tk.py"],
    excludes=[
        "requests", "aiohttp", "urllib3", "httpx", "boto3",
        "socket", "_socket", "ssl", "_ssl", "ftplib", "smtplib",
        "pytest", "unittest", "tests",
    ],
    noarchive=False,
    optimize=1,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="FuelReport",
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
    version="version_info.txt",
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="FuelReport",
)
