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
    # 未使用的大型套件 (lxml 為 openpyxl 選用加速, 沒有時自動改用內建 XML 解析)
    excludes=["tkinter", "matplotlib", "IPython", "pytest", "cryptography", "lxml", "altair", "pydeck",
              "pyarrow.flight", "pyarrow._flight", "pyarrow._s3fs", "pyarrow._gcsfs", "pyarrow._azurefs",
              "pyarrow._hdfs", "pyarrow.cuda", "pyarrow._cuda", "pyarrow.tests", "tzdata"],
    noarchive=False,
)
# ---- 瘦身: 移除未使用的檔案 (Arrow Flight / S3 / CUDA, C++ 標頭檔, plotly 的 JS 與範例資料) ----
DROP = ("arrow_flight", "arrow_python_flight", "arrow_s3", "gandiva", "arrow_cuda")
DROP_DIRS = ("pyarrow/include", "pyarrow/tests", "pyarrow/src", "plotly/labextension",
             "plotly/package_data/datasets", "plotly/package_data/plotly.min.js",
             "plotly/package_data/widgetbundle.js")


DROP_DIRS += ("streamlit/.agents",)
# collect_all 會把 .py 原始碼也當成資料檔複製一份 (程式本身已編譯進 PYZ 封存檔),
# 這些重複的小檔案約 2000 個, 是解壓縮變慢的主因 → 移除
SRC_EXT = (".py", ".pyi", ".pyx", ".pxd", ".md")


def _keep(dest):
    d = dest.replace("\\", "/")
    name = d.rsplit("/", 1)[-1].lower()
    if any(k in name for k in DROP) or any(d.startswith(x) for x in DROP_DIRS):
        return False
    if d.startswith(("streamlit/", "plotly/", "pyarrow/", "_plotly_utils/")) and name.endswith(SRC_EXT):
        return False
    return True


a.binaries = [x for x in a.binaries if _keep(x[0])]
a.datas = [x for x in a.datas if _keep(x[0])]
pyz = PYZ(a.pure)

if ONEFILE:
    exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name=NAME, console=True, upx=False)
else:
    exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name=NAME, console=True, upx=False)
    coll = COLLECT(exe, a.binaries, a.datas, name=NAME, upx=False)
