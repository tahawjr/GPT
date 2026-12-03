# -*- coding: utf-8 -*-
"""
EXE 啟動器: 在本機啟動 Streamlit 儀表板並自動開啟瀏覽器。

PyInstaller 打包時以此檔為進入點 (見 bom_app.spec)。
環境變數 BOM_APP_HEADLESS=1 時不開瀏覽器 (CI 自動測試用)。
"""
import os
import socket
import sys
import threading
import time
import urllib.request
import webbrowser

# Windows 主控台 / 管線輸出可能是 cp1252 等編碼, 印中文會出錯 → 一律改為 UTF-8 並容錯
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass

# 讓 PyInstaller 分析到 app.py 用到的套件 (app.py 是以資料檔形式打包, 不會被自動分析)
import numpy  # noqa: F401
import openpyxl  # noqa: F401
import pandas  # noqa: F401
import plotly.express  # noqa: F401
import plotly.graph_objects  # noqa: F401
import xlrd  # noqa: F401

import bom_merge  # noqa: F401
import cost_report  # noqa: F401


def make_sample_boms(folder: str, n: int = 3):
    """產生測試用假 BOM (假料號, 不含任何公司資料), 各 BOM 表頭寫法不同、部分單價不同"""
    import random
    random.seed(1)
    os.makedirs(folder, exist_ok=True)
    kinds = ["TF-CAP;MLCC,0.1 uF", "TF-RES;10 kohm", "TF-IC;MCU", "TF-PCB;MAIN", "TF-LABEL;Rating",
             "TF-TOP HOUSING;GRAY", "TF-SOLDER WIRE;SAC305", "TF-DIODE;ZENER"]
    parts = [(f"9990000{i:05d}", f"{kinds[i % len(kinds)]},SAMPLE {i}", round(random.uniform(0.001, 3), 4),
              random.choice([1, 2, 4, 0.035]), random.choice([14, 21, 63, 140]), random.choice([1000, 3000, 5000]))
             for i in range(40)]
    headers = [["P/N", "12 NC", "description", "LT", "MOQ", "Unit Price", "QTY", "AMT", "Maker"],
               ["MiTAC PN", "12NC", "Description", "QTY", "MOQ", "L/T", "Unit Price USD", "Amount USD", "Maker"],
               ["MiTAC PN", "12NC", "Description", "MOQ", "LT", "QTY", "Unit Ptice", "Amount", "Maker"]]
    for k in range(n):
        wb = openpyxl.Workbook()
        ws = wb.active
        hdr = headers[k % len(headers)]
        ws.append([f"5413N000000{k}", f"TF-Lamp Driver;SAMPLE,LLC90{k:02d}", None, None, None, None, None, 0])
        ws.append(hdr)
        total = 0
        for i, (pn, desc, price, qty, lt, moq) in enumerate(parts):
            if (i + k) % 7 == 0:
                continue  # 每個 BOM 少幾個料
            if i % 5 == 0 and k == 1:
                price = round(price * 1.3, 4)  # 製造同料號不同價
            amt = price * qty
            total += amt
            val = {"pn": pn, "nc12": "", "desc": desc, "lt": lt, "moq": moq, "price": price, "qty": qty,
                   "amt": amt, "maker": ""}
            ws.append([val[bom_merge.match_field(h) or "maker"] for h in hdr])
        ws.cell(1, 8, total)
        wb.save(os.path.join(folder, f"5413N000000{k} LLC90{k:02d} SAMPLE BOM.xlsx"))


def selftest(app: str) -> int:
    """在打包後的 exe 內完整執行儀表板 (所有分頁) 與報表產出, 用來驗證打包結果"""
    import io
    import tempfile

    from streamlit.testing.v1 import AppTest

    tmp = tempfile.mkdtemp(prefix="bom_selftest_")
    make_sample_boms(tmp)
    at = AppTest.from_file(app, default_timeout=300).run()
    at.sidebar.radio[0].set_value("本機資料夾").run()
    at.sidebar.text_input[0].set_value(tmp).run()
    excs = [e.value for e in at.exception]
    metrics = {m.label: m.value for m in at.metric}
    print("metrics:", metrics)
    boms = bom_merge.load_boms(bom_merge.collect_bom_files([tmp]), 7)
    models, merged, diffs = bom_merge.merge(boms)
    buf = io.BytesIO()
    bom_merge.write_report(buf, boms, models, merged, diffs, [], {}, {}, "")
    variants, _ = cost_report.write_cost_report(io.BytesIO(), boms, merged, [], {}, {}, "")
    ok = not excs and metrics.get("BOM 數") == "3" and len(variants) > 0 and buf.tell() > 0
    print("exceptions:", excs)
    print(f"variants: {len(variants)}")
    print("SELFTEST", "PASSED" if ok else "FAILED")
    return 0 if ok else 1


def documents_dir() -> str:
    """Windows「文件」資料夾 (含 OneDrive 重新導向); 其他系統用家目錄"""
    if os.name == "nt":
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(260)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf) == 0:  # CSIDL_PERSONAL
                return buf.value
        except Exception:  # noqa: BLE001
            pass
    return os.path.expanduser("~")


def work_dir() -> str:
    """建立並回傳「文件/BOM整併分析」(內含 BOM 子資料夾)"""
    d = os.path.join(documents_dir(), "BOM整併分析")
    bom = os.path.join(d, "BOM")
    try:
        os.makedirs(bom, exist_ok=True)
        note = os.path.join(bom, "請將BOM檔放在這個資料夾.txt")
        if not os.path.exists(note):
            with open(note, "w", encoding="utf-8-sig") as f:
                f.write("將 BOM 檔 (xlsx / xls) 放在此資料夾, 在程式左側選「本機資料夾」即可讀取。\r\n")
        return d
    except OSError:
        return os.path.dirname(sys.executable)


def free_port(start: int) -> int:
    """從 start 開始找第一個可用的本機連接埠 (程式已開著或被佔用時自動換下一個)"""
    for p in range(start, start + 50):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sk:
            try:
                sk.bind(("127.0.0.1", p))
                return p
            except OSError:
                continue
    return start


def open_when_ready(port: int, timeout: int = 180):
    """等伺服器可回應後再開瀏覽器"""
    url = f"http://localhost:{port}"
    for _ in range(timeout * 2):
        try:
            with urllib.request.urlopen(f"{url}/_stcore/health", timeout=1) as r:
                if r.status == 200:
                    webbrowser.open(url)
                    return
        except Exception:  # noqa: BLE001
            time.sleep(0.5)


def main():
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    app = os.path.join(base, "app.py")
    if getattr(sys, "frozen", False):
        # 工作資料夾 = 文件\BOM整併分析; app 中「本機資料夾」預設為其中的 BOM 子資料夾
        os.chdir(work_dir())
    if "--selftest" in sys.argv:
        sys.exit(selftest(app))
    open_browser = os.environ.get("BOM_APP_HEADLESS") != "1"
    port = int(os.environ.get("BOM_APP_PORT") or free_port(8501))

    print("=" * 60)
    print(" BOM 整併分析 啟動中, 稍後會自動開啟瀏覽器…")
    print(f" 若未自動開啟, 請在瀏覽器輸入 http://localhost:{port}")
    print(" 使用完畢關閉此視窗即可結束程式")
    print("=" * 60)
    if open_browser:
        threading.Thread(target=open_when_ready, args=(port,), daemon=True).start()

    from streamlit.web import cli as stcli

    sys.argv = [
        "streamlit", "run", app,
        "--global.developmentMode=false",
        # headless: 不出現 Streamlit 首次執行的 Email 詢問 (改由本程式自行開瀏覽器)
        "--server.headless=true",
        f"--server.port={port}",
        "--server.address=localhost",  # 只接受本機連線, 同網段其他人無法看到資料
        "--server.fileWatcherType=none",
        "--browser.gatherUsageStats=false",  # 不回傳任何使用統計
        "--client.toolbarMode=minimal",  # 隱藏 Deploy 等開發者按鈕
        "--server.maxUploadSize=1024",
    ]
    sys.exit(stcli.main())


if __name__ == "__main__":
    main()
