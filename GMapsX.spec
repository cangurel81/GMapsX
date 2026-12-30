# -*- mode: python ; coding: utf-8 -*-
# PyInstaller ile derleme: python -m PyInstaller GMapsX.spec
# Selenium 4.x alt modülleri (özellikle selenium.webdriver.chrome.options)
# statik analizde kaçabildiği için collect_submodules ile açıkça toplanır.

from PyInstaller.utils.hooks import collect_submodules, collect_data_files

_hidden = sorted(set(
    collect_submodules("selenium")
    + collect_submodules("webdriver_manager")
    + [
        "selenium.webdriver.chrome",
        "selenium.webdriver.chrome.options",
        "selenium.webdriver.chrome.service",
        "selenium.webdriver.chrome.webdriver",
    ]
))

_datas = [
    ("maps.ico", "."),
    ("maps.png", "."),
] + collect_data_files("selenium") + collect_data_files("webdriver_manager")

a = Analysis(
    ["main.py"],
    pathex=[],
    binaries=[],
    datas=_datas,
    hiddenimports=_hidden,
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
    name="GMapsX",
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
    icon=["maps.ico"],
)
