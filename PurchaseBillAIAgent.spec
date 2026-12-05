# -*- mode: python ; coding: utf-8 -*-
# Build on Windows only:
#   pyinstaller --noconfirm PurchaseBillAIAgent.spec

from PyInstaller.utils.hooks import collect_all, collect_data_files

block_cipher = None

streamlit_datas, streamlit_binaries, streamlit_hiddenimports = collect_all("streamlit")
openai_datas, openai_binaries, openai_hiddenimports = collect_all("openai")
pandas_datas, pandas_binaries, pandas_hiddenimports = collect_all("pandas")
openpyxl_datas, openpyxl_binaries, openpyxl_hiddenimports = collect_all("openpyxl")

datas = [
    ("app.py", "."),
    ("config_store.py", "."),
]
datas += streamlit_datas
datas += openai_datas
datas += pandas_datas
datas += openpyxl_datas
datas += collect_data_files("xlrd")

binaries = []
binaries += streamlit_binaries
binaries += openai_binaries
binaries += pandas_binaries
binaries += openpyxl_binaries

hiddenimports = [
    "streamlit",
    "streamlit.web.cli",
    "streamlit.runtime.scriptrunner.magic_funcs",
    "pandas",
    "openpyxl",
    "xlrd",
    "openai",
    "requests",
    "config_store",
]
hiddenimports += streamlit_hiddenimports
hiddenimports += openai_hiddenimports
hiddenimports += pandas_hiddenimports
hiddenimports += openpyxl_hiddenimports

a = Analysis(
    ["launcher.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="PurchaseBillAIAgent",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=True,  # Keep console for testing; set False later to hide it
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon="PurchaseBillAIAgent.ico",
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name="PurchaseBillAIAgent",
)
