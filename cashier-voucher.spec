# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller 打包設定：產出單檔 cashier-voucher.exe（無黑視窗）。
本機打包：雙擊 build.bat；雲端打包：GitHub Actions build-exe.yml。
"""
import base64
import os

from PyInstaller.utils.hooks import collect_all

# GitHub 上範本以 base64 文字保存，雲端打包前先還原 template.docx
if not os.path.isfile("templates/template.docx") and os.path.isfile("templates/template.docx.b64"):
    with open("templates/template.docx.b64", "r", encoding="ascii") as fh:
        data = base64.b64decode(fh.read())
    os.makedirs("templates", exist_ok=True)
    with open("templates/template.docx", "wb") as fh:
        fh.write(data)

# customtkinter 需一併打包主題與字型等資料檔
ctk_datas, ctk_binaries, ctk_hiddenimports = collect_all("customtkinter")

a = Analysis(
    ["app.py"],
    pathex=[],
    binaries=ctk_binaries,
    datas=[("templates/template.docx", "templates")] + ctk_datas,
    hiddenimports=ctk_hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="cashier-voucher",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,  # 視窗程式，不跳黑視窗
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
