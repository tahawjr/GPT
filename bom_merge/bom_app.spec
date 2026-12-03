# -*- mode: python ; coding: utf-8 -*-
# PyInstaller 打包設定:  pyinstaller --noconfirm bom_app.spec
#   產出 dist/BOM整併分析/BOM整併分析.exe (資料夾版, 啟動快)
#   設定 ONEFILE=1 環境變數則產出單一 exe (dist/BOM整併分析.exe, 首次啟動需解壓較慢)
import os
from PyInstaller.utils.hooks import collect_all, copy_metadata

NAME = "BOM整併分析"
ONEFILE = os.environ.get("ONEFILE") == "1"

datas = [("app.py", "."), ("bom_merge.py", "."), ("cost_report.py", ".")]
binaries = []
hiddenimports = ["bom_merge", "cost_report"]
for pkg in ("streamlit", "plotly"):
    d, b, h = collect_all(pkg)
    datas += d
    binaries += b
    hiddenimports += h
for pkg in ("streamlit", "plotly", "pandas", "numpy", "openpyxl", "xlrd", "altair", "pyarrow"):
    try:
        datas += copy_metadata(pkg)
    except Exception:
        pass

a = Analysis(
    ["run_app.py"],
    pathex=["."],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=["tkinter", "matplotlib", "IPython", "pytest"],
    noarchive=False,
)
pyz = PYZ(a.pure)

if ONEFILE:
    exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name=NAME, console=True, upx=False)
else:
    exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name=NAME, console=True, upx=False)
    coll = COLLECT(exe, a.binaries, a.datas, name=NAME, upx=False)
