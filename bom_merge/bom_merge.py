#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOM 資料整併報表產生器
======================

將多個機種 BOM (xlsx / xls) 整併成一份報表, 並可合併:
  * 成本資料 (同一料號多期成本: M1, M2, M3... 或 S1~S4)
  * 物料主檔 (Vendor code / Stock 良品庫存 / Status: EOL, Uncertain, MP)

輸出報表欄位:
  P/N | 12NC | Description | LT(周) | MOQ(pcs) | Cost M1..Mn / S1..S4 | Unit Price |
  QTY(各機種) | Vendor code | Stock | Status | Whereused | Maker

用法 (詳見 README.md):
  python bom_merge.py BOM資料夾或檔案... -o 報表.xlsx [--cost 成本.xlsx] [--master 主檔.xlsx]
  python bom_merge.py BOM資料夾 --make-templates 範本資料夾
"""
from __future__ import annotations

import argparse
import datetime as dt
import glob
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter, OrderedDict, defaultdict

try:
    import openpyxl
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:  # pragma: no cover
    sys.exit("缺少 openpyxl, 請先執行: pip install openpyxl")

# --------------------------------------------------------------------------
# 欄位名稱對照 (表頭正規化後比對: 小寫、去除空白與 / _ . - ( ) 等符號)
# --------------------------------------------------------------------------
FIELD_ALIASES = {
    "pn": ["pn", "mitacpn", "partno", "partnumber", "料號", "物料料號", "mitac料號"],
    "nc12": ["12nc", "nc12"],
    "desc": ["description", "desc", "品名", "規格", "品名規格"],
    "lt": ["lt", "leadtime", "交期"],
    "moq": ["moq", "最小訂購量"],
    "price": ["unitprice", "unitpriceusd", "unitptice", "price", "單價", "報價"],
    "qty": ["qty", "usage", "用量", "數量"],
    "amt": ["amt", "amount", "amountusd", "金額"],
    "maker": ["maker", "廠牌", "製造商"],
    "vendor": ["vendorcode", "vendor", "vendorid", "廠商代號", "供應商代號"],
    "stock": ["stock", "庫存", "良品庫存", "在庫庫存"],
    "status": ["status", "狀態"],
    "period": ["period", "期間", "月份", "季別", "date", "日期"],
    "cost": ["cost", "成本", "成本價"],
}
VALID_STATUS = {"EOL", "UNCERTAIN", "MP"}


class BomError(ValueError):
    """BOM / 輔助資料讀取錯誤 (由 CLI 或 GUI 顯示給使用者)"""


def norm_header(v) -> str:
    if v is None:
        return ""
    return re.sub(r"[\s/_.\-()（）:：]+", "", str(v)).lower()


def match_field(header) -> str | None:
    h = norm_header(header)
    if not h:
        return None
    for field, aliases in FIELD_ALIASES.items():
        if h in aliases:
            return field
    if h.startswith("unitp"):  # Unit Price / Unit Ptice(打錯) / Unit Price USD
        return "price"
    return None


def norm_pn(v) -> str:
    """料號正規化: 數字料號 291020000659 與文字 '291020000659' 視為同一料號"""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip().upper()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return s


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
    else:
        s = str(v).strip().replace(",", "")
        if not s:
            return None
        try:
            f = float(s)
        except ValueError:
            return None
    # 取 10 位有效數字, 避免 0.028656716417910448 與 0.0286567164179104 被誤判為不同
    f = float(f"{f:.10g}")
    return int(f) if f.is_integer() else f


def clean_text(v) -> str:
    if v is None:
        return ""
    return re.sub(r"\s+", " ", str(v)).strip()


# --------------------------------------------------------------------------
# 讀取 Excel (xlsx 用 openpyxl; xls 用 xlrd, 若無則用 LibreOffice 轉檔)
# --------------------------------------------------------------------------
def read_sheet_rows(path: str) -> list[tuple[str, list[list]]]:
    """回傳 [(sheet_name, rows)], rows 為二維 list"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        try:
            import xlrd  # type: ignore

            book = xlrd.open_workbook(path)
            return [(sh.name, [sh.row_values(r) for r in range(sh.nrows)]) for sh in book.sheets()]
        except ImportError:
            return _read_xls_via_soffice(path)
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out = [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
    wb.close()
    return out


def _read_xls_via_soffice(path: str):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                     r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
            if os.path.exists(cand):
                exe = cand
    if not exe:
        raise BomError(f"無法讀取 .xls 檔: {os.path.basename(path)} — 請執行 pip install xlrd, 或在 Excel 中另存為 .xlsx")
    tmp = tempfile.mkdtemp(prefix="bom_xls_")
    try:
        subprocess.run([exe, "--headless", "--convert-to", "xlsx", "--outdir", tmp, path],
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
        conv = os.path.join(tmp, os.path.splitext(os.path.basename(path))[0] + ".xlsx")
        return read_sheet_rows(conv)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def find_header(rows, required=("pn",), min_fields=3, scan=20):
    """在前 scan 列中找表頭列, 回傳 (列index, {field: col_index})"""
    for i, row in enumerate(rows[:scan]):
        cols = {}
        for j, v in enumerate(row):
            f = match_field(v)
            if f and f not in cols:
                cols[f] = j
        if all(r in cols for r in required) and len(cols) >= min_fields:
            return i, cols
    return None, None


# --------------------------------------------------------------------------
# 讀取 BOM
# --------------------------------------------------------------------------
class BomLine:
    __slots__ = ("model", "pn", "nc12", "desc", "lt", "moq", "price", "qty", "amt", "maker", "src_row")

    def __init__(self, **kw):
        for k in self.__slots__:
            setattr(self, k, kw.get(k))


class Bom:
    def __init__(self, path, model, bom_pn, bom_desc, header_total, lines):
        self.path, self.model, self.bom_pn = path, model, bom_pn
        self.bom_desc, self.header_total, self.lines = bom_desc, header_total, lines


def load_bom(path: str, lt_divisor: float) -> Bom:
    for sheet, rows in read_sheet_rows(path):
        hi, cols = find_header(rows, required=("pn", "qty"))
        if hi is None:
            continue
        # 表頭上方的成品資訊列: 成品料號 / 描述 / 總成本
        bom_pn, bom_desc, header_total = "", "", None
        for r in rows[:hi][::-1]:
            vals = [v for v in r if v not in (None, "")]
            if vals:
                bom_pn = norm_pn(vals[0])
                texts = [v for v in vals[1:] if isinstance(v, str)]
                nums = [v for v in vals[1:] if isinstance(v, (int, float))]
                bom_desc = clean_text(texts[0]) if texts else ""
                header_total = nums[-1] if nums else None
                break
        m = re.search(r"LLC\d{3,}", os.path.basename(path), re.I) or re.search(r"LLC\d{3,}", bom_desc, re.I)
        model = m.group(0).upper() if m else os.path.splitext(os.path.basename(path))[0]

        def get(row, f):
            j = cols.get(f)
            return row[j] if j is not None and j < len(row) else None

        lines = []
        for k, row in enumerate(rows[hi + 1:], start=hi + 2):
            pn = norm_pn(get(row, "pn"))
            if not pn or match_field(pn):
                continue
            nc12 = norm_pn(get(row, "nc12"))
            if nc12 == pn:  # 部分 BOM 的 12NC 欄誤填為 MiTAC 料號
                nc12 = ""
            lt = to_num(get(row, "lt"))
            if lt is not None and lt_divisor != 1:
                lt = round(lt / lt_divisor, 1)
                lt = int(lt) if float(lt).is_integer() else lt
            qty, price, amt = to_num(get(row, "qty")), to_num(get(row, "price")), to_num(get(row, "amt"))
            if amt is None and qty is not None and price is not None:  # 無 AMT 欄 / 公式無快取值
                amt = qty * price
            lines.append(BomLine(
                model=model, pn=pn, nc12=nc12, desc=clean_text(get(row, "desc")),
                lt=lt, moq=to_num(get(row, "moq")), price=price,
                qty=qty, amt=amt,
                maker=clean_text(get(row, "maker")), src_row=f"{sheet}!{k}",
            ))
        return Bom(path, model, bom_pn, bom_desc, header_total, lines)
    raise BomError(f"找不到 BOM 表頭 (需含 P/N 與 QTY 欄): {os.path.basename(path)}")


def load_boms(files, lt_divisor: float, on_progress=None, on_error=None) -> list[Bom]:
    """
    讀取多個 BOM。機種名稱重複時 (例如同機種不同版本) 自動加上成品料號或序號區分,
    確保每個 BOM 在報表中各自一欄。讀取失敗的檔案交給 on_error(path, err) 處理 (未提供則拋出)。
    """
    boms: list[Bom] = []
    used: set[str] = set()
    for i, f in enumerate(files):
        try:
            b = load_bom(f, lt_divisor)
        except Exception as e:  # noqa: BLE001
            if on_error is None:
                raise
            on_error(f, e)
            continue
        name = b.model
        if name in used:
            # 同機種多版本: 優先用檔名中的版本 (v2 / R01) 或日期 (260813) 區分
            stem = os.path.splitext(os.path.basename(f))[0]
            tag = re.findall(r"(?<![A-Za-z0-9])(v\d+|r\d+|rev\d+|\d{6,8})(?![A-Za-z0-9])", stem, re.I)
            name = f"{b.model} ({tag[-1]})" if tag else f"{b.model} ({b.bom_pn})"
            n = 2
            while name in used:
                name = f"{b.model}#{n}"
                n += 1
            b.model = name
            for ln in b.lines:
                ln.model = name
        used.add(b.model)
        boms.append(b)
        if on_progress:
            on_progress(i + 1, len(files), b)
    boms.sort(key=lambda b: natural_key(b.model))
    return boms


def category(desc: str) -> str:
    """由描述取物料類別: 'TF-CAP;MLCC,...' → 'CAP'"""
    head = (desc or "").split(";")[0].strip().upper()
    head = re.sub(r"^(TF|HF)-", "", head)
    return head or "OTHER"


# 物料大類 (圖表用, 最多 7 類 + 其他)。依序比對描述類別中的關鍵字, 先符合者優先; 可自行增修。
GROUP_RULES = [
    ("機構件", {"LASTGASP"}),
    ("製程耗材", {"SOLDER", "FLUX", "GLUE", "THINNER", "CLEANNER", "CLEANER", "PROGRAM", "SHRINKABLE"}),
    ("PCB", {"PCB", "PCBA"}),
    ("IC", {"IC"}),
    ("被動元件", {"CAP", "CAPACITOR", "RES", "INDUCTOR", "FERRITE", "CHOKE", "XSFORMER", "TRANSFORMER", "EC",
              "FUSE", "THERMISTOR", "VARISTOR", "SAW", "FILTER", "BEAD"}),
    ("主動/連接元件", {"DIODE", "TRANS", "LED", "OSC", "XTAL", "RELAY", "CON", "ANTENNA", "SWITCH", "MOSFET",
                  "BUZZER", "SENSOR", "CABLE", "WIRE"}),
    ("包材/標籤", {"LABEL", "BOX", "CARTON", "PARTITION", "LAYER", "PALLET", "BINDER", "PE", "MANUAL", "RIBBON",
               "PAPER", "TAPE", "BAG", "TRAY"}),
    ("機構件", {"HOUSING", "COVER", "BRACKET", "SHIELD", "SEALING", "HOLDER", "SOCKET", "FINGER", "PUSHER",
             "SCREW", "FILM", "FOAM", "GASKET", "SPRING", "NUT", "WASHER", "PLATE", "CASE"}),
]
GROUP_ORDER = ["IC", "被動元件", "主動/連接元件", "PCB", "機構件", "包材/標籤", "製程耗材", "其他"]


def group(cat: str) -> str:
    """細類 → 大類, 例如 'CAP' → '被動元件'"""
    tokens = set(re.split(r"[^A-Z0-9]+", (cat or "").upper()))
    for name, keys in GROUP_RULES:
        if tokens & keys:
            return name
    return "其他"


def check_missing(rec, mrec, crec, has_cost: bool, has_master: bool) -> list[str]:
    """回傳料號缺漏 / 異常欄位清單"""
    st = (mrec.get("status") or "").upper()
    miss = []
    if mrec.get("lt", rec["lt"]) is None:
        miss.append("LT")
    if mrec.get("moq", rec["moq"]) in (None, 0):
        miss.append("MOQ")
    if has_cost and not crec:
        miss.append("Cost")
    if rec["price"] in (None, 0):
        miss.append("Unit Price")
    if has_master and not mrec.get("vendor"):
        miss.append("Vendor code")
    if has_master and mrec.get("stock") is None:
        miss.append("Stock")
    if has_master and not st:
        miss.append("Status")
    elif st and st not in VALID_STATUS:
        miss.append(f"Status 非 EOL/Uncertain/MP ({mrec.get('status')})")
    return miss


# --------------------------------------------------------------------------
# 成本資料 / 物料主檔
# --------------------------------------------------------------------------
def period_label(v, period_mode: str) -> str:
    if isinstance(v, (dt.datetime, dt.date)):
        if period_mode == "S":
            return f"{v.year}-S{(v.month - 1) // 3 + 1}"
        return f"{v.year}-M{v.month:02d}"
    return clean_text(v).upper() if re.fullmatch(r"[msMS]\d+", clean_text(v)) else clean_text(v)


def natural_key(s: str):
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", s)]


def load_cost(path: str, period_mode: str):
    """
    支援兩種格式:
      寬表: P/N | M1 | M2 | M3 ...   (P/N 以外的欄位皆視為成本期別)
      長表: P/N | Period | Cost      (同料號同期別多筆時取平均)
    回傳 (期別清單, {pn: {期別: 成本}})
    """
    data: dict[str, dict[str, list]] = defaultdict(lambda: defaultdict(list))
    periods: list[str] = []
    for _, rows in read_sheet_rows(path):
        hi, cols = find_header(rows, required=("pn",), min_fields=1)
        if hi is None:
            continue
        header = rows[hi]
        long_fmt = "period" in cols and "cost" in cols
        if long_fmt:
            for row in rows[hi + 1:]:
                pn = norm_pn(row[cols["pn"]] if cols["pn"] < len(row) else None)
                p = period_label(row[cols["period"]], period_mode) if cols["period"] < len(row) else ""
                c = to_num(row[cols["cost"]]) if cols["cost"] < len(row) else None
                if pn and p and c is not None:
                    data[pn][p].append(c)
                    if p not in periods:
                        periods.append(p)
        else:
            skip = {cols.get(f) for f in ("pn", "nc12", "desc", "maker", "vendor", "stock", "status")}
            pcols = [(j, period_label(h, period_mode)) for j, h in enumerate(header)
                     if j not in skip and h not in (None, "")]
            for _, p in pcols:
                if p not in periods:
                    periods.append(p)
            for row in rows[hi + 1:]:
                pn = norm_pn(row[cols["pn"]] if cols["pn"] < len(row) else None)
                if not pn:
                    continue
                for j, p in pcols:
                    c = to_num(row[j]) if j < len(row) else None
                    if c is not None:
                        data[pn][p].append(c)
    periods.sort(key=natural_key)
    result = {pn: {p: sum(v) / len(v) for p, v in d.items()} for pn, d in data.items()}
    return periods, result


def load_master(path: str):
    """物料主檔: P/N | Vendor code | Stock | Status (可多加 LT / MOQ 欄覆蓋 BOM 值)"""
    master = {}
    for _, rows in read_sheet_rows(path):
        hi, cols = find_header(rows, required=("pn",), min_fields=2)
        if hi is None:
            continue
        for row in rows[hi + 1:]:
            g = lambda f: row[cols[f]] if f in cols and cols[f] < len(row) else None  # noqa: E731
            pn = norm_pn(g("pn"))
            if not pn:
                continue
            rec = master.setdefault(pn, {})
            if clean_text(g("vendor")):
                rec["vendor"] = clean_text(g("vendor"))
            if to_num(g("stock")) is not None:
                rec["stock"] = to_num(g("stock"))
            if clean_text(g("status")):
                st = clean_text(g("status"))
                rec["status"] = {"EOL": "EOL", "UNCERTAIN": "Uncertain", "MP": "MP"}.get(st.upper(), st)
            for f in ("lt", "moq"):
                if to_num(g(f)) is not None:
                    rec[f] = to_num(g(f))
    return master


# --------------------------------------------------------------------------
# 整併
# --------------------------------------------------------------------------
def pick(values):
    """
    多個 BOM 值不同時: 取出現最多次者, 同票取較大值 (保守)。回傳 (值, 是否有差異)
    0 視為未填 (例如 MOQ=0), 只要有其他非 0 值就不採用 0。
    """
    vals = [v for v in values if v not in (None, "")]
    if not vals:
        return None, False
    nonzero = [v for v in vals if v != 0]
    if nonzero and len(nonzero) < len(vals):
        return pick(nonzero)[0], True
    distinct = set(vals)
    if len(distinct) == 1:
        return vals[0], False
    cnt = Counter(vals)
    top = max(cnt.values())
    cands = [v for v, c in cnt.items() if c == top]
    try:
        return max(cands), True
    except TypeError:
        return cands[0], True


def merge(boms: list[Bom]):
    models = list(OrderedDict.fromkeys(b.model for b in boms))
    parts: "OrderedDict[str, dict]" = OrderedDict()
    for b in boms:
        for ln in b.lines:
            p = parts.setdefault(ln.pn, {"lines": [], "qty": defaultdict(float)})
            p["lines"].append(ln)
            if ln.qty is not None:
                p["qty"][ln.model] += ln.qty  # 同一 BOM 內重複料號 → 用量加總
    merged = []
    diffs = []
    for pn, p in parts.items():
        ls = p["lines"]
        rec = {"pn": pn, "models": [m for m in models if any(l.model == m for l in ls)],
               "qty": dict(p["qty"]), "diff": {}}
        rec["nc12"] = next((l.nc12 for l in ls if l.nc12), "")
        rec["desc"] = next((l.desc for l in ls if l.desc), "")
        rec["maker"] = next((l.maker for l in ls if l.maker), "")
        for f in ("lt", "moq", "price"):
            per_model = OrderedDict()
            for l in ls:
                v = getattr(l, f)
                if v is not None:
                    per_model.setdefault(l.model, [])
                    if v not in per_model[l.model]:
                        per_model[l.model].append(v)
            val, differs = pick([getattr(l, f) for l in ls])
            rec[f] = val
            if differs:
                rec["diff"][f] = per_model
                diffs.append((pn, rec["desc"], f, per_model, val))
        merged.append(rec)
    merged.sort(key=lambda r: natural_key(r["pn"]))
    return models, merged, diffs


def round_qty(v):
    if v is None:
        return None
    r = round(v, 6)
    return int(r) if float(r).is_integer() else r


# --------------------------------------------------------------------------
# 輸出 Excel
# --------------------------------------------------------------------------
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="DDEBF7")
DIFF_FILL = PatternFill("solid", fgColor="FFF2CC")
MISS_FILL = PatternFill("solid", fgColor="FCE4D6")
BAD_FILL = PatternFill("solid", fgColor="F8CBAD")
STATUS_FILL = {"EOL": PatternFill("solid", fgColor="FF9999"),
               "UNCERTAIN": PatternFill("solid", fgColor="FFE699"),
               "MP": PatternFill("solid", fgColor="C6EFCE")}
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FIELD_NAME = {"lt": "LT(周)", "moq": "MOQ(pcs)", "price": "Unit Price"}


def style_header(ws, row=1):
    for c in ws[row]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.freeze_panes = ws.cell(row=row + 1, column=2)
    ws.auto_filter.ref = f"A{row}:{get_column_letter(ws.max_column)}{ws.max_row}"


def set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_report(out_path, boms, models, merged, diffs, periods, costs, master, lt_note):
    wb = openpyxl.Workbook()

    # ---------- Sheet 1: 彙整報表 (一料號一列) ----------
    ws = wb.active
    ws.title = "彙整報表"
    cost_hdr = [f"Cost {p}" for p in periods] or ["Cost M1", "Cost M2", "Cost M3"]
    hdr = (["P/N", "12NC", "Description", "LT(周)", "MOQ(pcs)"] + cost_hdr + ["Unit Price"]
           + [f"QTY {m}" for m in models]
           + ["Vendor code", "Stock", "Status", "Whereused", "使用機種數", "Maker"])
    ws.append(hdr)
    c_lt, c_moq = 4, 5
    c_price = 6 + len(cost_hdr)
    c_qty0 = c_price + 1
    c_vendor = c_qty0 + len(models)
    c_stock, c_status, c_where = c_vendor + 1, c_vendor + 2, c_vendor + 3
    missing_rows = []
    for rec in merged:
        mrec = master.get(rec["pn"], {})
        lt = mrec.get("lt", rec["lt"])
        moq = mrec.get("moq", rec["moq"])
        crec = costs.get(rec["pn"], {})
        row = ([rec["pn"], rec["nc12"], rec["desc"], lt, moq]
               + [crec.get(p) for p in periods] + ([None] * 3 if not periods else [])
               + [rec["price"]]
               + [round_qty(rec["qty"].get(m)) for m in models]
               + [mrec.get("vendor"), mrec.get("stock"), mrec.get("status"),
                  ",".join(rec["models"]), len(rec["models"]), rec["maker"]])
        ws.append(row)
        r = ws.max_row
        for f, col in (("lt", c_lt), ("moq", c_moq), ("price", c_price)):
            if f in rec["diff"] and not (f in mrec):
                cell = ws.cell(r, col)
                cell.fill = DIFF_FILL
                txt = "\n".join(f"{m}: {', '.join(map(str, v))}" for m, v in rec["diff"][f].items())
                cell.comment = Comment(f"各 BOM 值不同:\n{txt}", "bom_merge")
        st = (mrec.get("status") or "").upper()
        if st:
            ws.cell(r, c_status).fill = STATUS_FILL.get(st, BAD_FILL)
        miss = check_missing(rec, mrec, crec, bool(costs), bool(master))
        for name, col in (("LT", c_lt), ("MOQ", c_moq), ("Unit Price", c_price),
                          ("Vendor code", c_vendor), ("Stock", c_stock), ("Status", c_status)):
            if name in miss:
                ws.cell(r, col).fill = MISS_FILL
        if miss:
            missing_rows.append((rec["pn"], rec["desc"], ",".join(rec["models"]), "、".join(miss)))
    style_header(ws)
    ws.freeze_panes = "D2"
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.border = BORDER
        row[2].alignment = Alignment(wrap_text=False)
    for col in range(6, c_price + 1):
        for (c,) in ws.iter_rows(min_row=2, min_col=col, max_col=col):
            c.number_format = "0.0000####"
    set_widths(ws, [15, 14, 55, 8, 10] + [11] * len(cost_hdr) + [11] + [11] * len(models)
               + [13, 10, 11, 32, 10, 28])
    ws.row_dimensions[1].height = 32

    # ---------- Sheet 2: 明細 (每機種每料號一列, 同範例格式) ----------
    wd = wb.create_sheet("明細")
    wd.append(["Model", "BOM P/N", "P/N", "description", "LT(周)", "MOQ(pcs)"] + cost_hdr
              + ["Unit Price", "QTY", "AMT", "Vendor code", "Stock", "Status", "Whereused", "Maker"])
    where = {r["pn"]: ",".join(r["models"]) for r in merged}
    for b in boms:
        agg: "OrderedDict[str, list[BomLine]]" = OrderedDict()
        for ln in b.lines:
            agg.setdefault(ln.pn, []).append(ln)
        for pn, ls in agg.items():
            l0 = ls[0]
            mrec = master.get(pn, {})
            crec = costs.get(pn, {})
            qty = sum(l.qty or 0 for l in ls)
            amt = sum(l.amt or 0 for l in ls) if any(l.amt is not None for l in ls) else None
            wd.append([b.model, b.bom_pn, pn, l0.desc, mrec.get("lt", l0.lt), mrec.get("moq", l0.moq)]
                      + ([crec.get(p) for p in periods] if periods else [None] * 3)
                      + [l0.price, round_qty(qty), amt, mrec.get("vendor"), mrec.get("stock"),
                         mrec.get("status"), where[pn], l0.maker])
    style_header(wd)
    wd.freeze_panes = "D2"
    set_widths(wd, [10, 15, 15, 55, 8, 10] + [11] * len(cost_hdr) + [11, 10, 11, 13, 10, 11, 32, 28])

    # ---------- Sheet 3: 差異檢查 ----------
    wf = wb.create_sheet("差異檢查")
    wf.append(["P/N", "Description", "欄位", "報表採用值"] + models + ["說明"])
    for pn, desc, f, per_model, val in diffs:
        wf.append([pn, desc, FIELD_NAME[f], val]
                  + [", ".join(map(str, per_model.get(m, []))) for m in models]
                  + ["各 BOM 不一致: 取出現最多次之值, 同票取較大值; 請確認正確值"])
    style_header(wf)
    set_widths(wf, [15, 50, 11, 12] + [14] * len(models) + [50])

    # ---------- Sheet 4: 資料缺漏 ----------
    wm = wb.create_sheet("資料缺漏")
    wm.append(["P/N", "Description", "Whereused", "缺漏 / 異常欄位"])
    for r in missing_rows:
        wm.append(list(r))
    style_header(wm)
    set_widths(wm, [15, 55, 32, 50])

    # ---------- Sheet 5: BOM 摘要 ----------
    wsum = wb.create_sheet("BOM摘要")
    wsum.append(["Model", "BOM P/N", "BOM Description", "來源檔案", "料號筆數(去重)", "BOM 列數",
                 "表頭總成本", "明細 AMT 合計", "差額"])
    for b in boms:
        total = sum(l.amt or 0 for l in b.lines)
        wsum.append([b.model, b.bom_pn, b.bom_desc, os.path.basename(b.path),
                     len({l.pn for l in b.lines}), len(b.lines), b.header_total, total,
                     (b.header_total - total) if isinstance(b.header_total, (int, float)) else None])
    wsum.append([])
    common = [r for r in merged if len(r["models"]) == len(models)]
    wsum.append(["共用料 (全部機種皆使用)", len(common)])
    wsum.append(["料號總數 (去重)", len(merged)])
    wsum.append(["LT 單位", lt_note])
    wsum.append(["產出時間", dt.datetime.now().strftime("%Y-%m-%d %H:%M")])
    style_header(wsum)
    wsum.freeze_panes = None
    set_widths(wsum, [24, 15, 50, 48, 14, 10, 12, 14, 12])

    # ---------- Sheet 6: 說明 ----------
    wn = wb.create_sheet("說明")
    notes = [
        "欄位說明",
        "LT: 交期, 單位為周。" + lt_note,
        "MOQ: 最小訂購量, 單位 pcs。",
        "Cost Mx / Sx: 同一料號不同期別的成本價 (來源: --cost 成本資料檔); 未提供時保留空白欄位。",
        "Unit Price: 客戶報價 (來源: BOM)。",
        "QTY <機種>: 該機種用量 (= Usage); 同一 BOM 內重複出現的料號已加總。",
        "Vendor code / Stock / Status: 來源 --master 物料主檔; Stock 為在庫良品庫存; Status 應為 EOL / Uncertain / MP。",
        "Whereused: 使用此料號的機種。",
        "",
        "顏色標示",
        "黃底 (含註解): 各 BOM 的 LT / MOQ / Unit Price 不一致, 詳見『差異檢查』。",
        "橘底: 資料缺漏 (空白或 0), 詳見『資料缺漏』。",
        "Status: 紅=EOL, 黃=Uncertain, 綠=MP, 深橘=非預期值。",
        "",
        "多 BOM 值不一致時的取值規則: 取出現次數最多的值, 同票時取較大值 (LT 較長 / MOQ 較大 / 價格較高, 偏保守)。",
        "若物料主檔有提供 LT / MOQ 欄位, 以物料主檔為準。",
    ]
    for n in notes:
        wn.append([n])
    wn["A1"].font = Font(bold=True, size=12)
    wn["A10"].font = Font(bold=True, size=12)
    wn.column_dimensions["A"].width = 120

    wb.save(out_path)
    return missing_rows


def write_templates(out_dir, merged, period_mode):
    os.makedirs(out_dir, exist_ok=True)
    labels = ["S1", "S2", "S3", "S4"] if period_mode == "S" else ["M1", "M2", "M3"]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "成本資料"
    ws.append(["P/N", "Description"] + labels)
    for r in merged:
        ws.append([r["pn"], r["desc"]])
    style_header(ws)
    set_widths(ws, [15, 55] + [11] * len(labels))
    p1 = os.path.join(out_dir, "成本資料_範本.xlsx")
    wb.save(p1)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "物料主檔"
    ws.append(["P/N", "Description", "Vendor code", "Stock", "Status"])
    for r in merged:
        ws.append([r["pn"], r["desc"]])
    style_header(ws)
    set_widths(ws, [15, 55, 14, 10, 12])
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type="list", formula1='"EOL,Uncertain,MP"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"E2:E{max(ws.max_row, 2) + 500}")
    p2 = os.path.join(out_dir, "物料主檔_範本.xlsx")
    wb.save(p2)
    return p1, p2


# --------------------------------------------------------------------------
def collect_bom_files(inputs):
    files = []
    for p in inputs:
        if os.path.isdir(p):
            for ext in ("*.xlsx", "*.xlsm", "*.xls"):
                files += glob.glob(os.path.join(p, ext))
        else:
            files += glob.glob(p) or [p]
    files = [f for f in files if not os.path.basename(f).startswith("~$")]
    seen, out = set(), []
    for f in sorted(files, key=lambda s: natural_key(os.path.basename(s))):
        k = os.path.abspath(f)
        if k not in seen:
            seen.add(k)
            out.append(f)
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description="多機種 BOM 資料整併報表")
    ap.add_argument("bom", nargs="*", default=["BOM"], help="BOM 檔案或資料夾 (預設 ./BOM)")
    ap.add_argument("-o", "--output", default=None, help="輸出報表 (預設 BOM整併報表_YYYYMMDD.xlsx)")
    ap.add_argument("--cost", help="成本資料檔 (寬表 P/N|M1|M2.. 或長表 P/N|Period|Cost)")
    ap.add_argument("--master", help="物料主檔 (P/N|Vendor code|Stock|Status)")
    ap.add_argument("--period", choices=["M", "S"], default="M",
                    help="成本期別: M=月 (M1,M2..), S=季 (S1~S4); 影響範本與日期型期別")
    ap.add_argument("--lt-unit", choices=["day", "week"], default="day",
                    help="BOM 中 LT 的單位 (預設 day, 會換算成周)")
    ap.add_argument("--cost-report", metavar="FILE",
                    help="同料號不同成本報告檔名 (預設 BOM同料號不同成本報告_YYYYMMDD.xlsx)")
    ap.add_argument("--make-templates", metavar="DIR",
                    help="依 BOM 料號產生『成本資料』與『物料主檔』空白範本到 DIR")
    a = ap.parse_args(argv)

    files = collect_bom_files(a.bom)
    if not files:
        sys.exit(f"找不到 BOM 檔案: {a.bom}")
    lt_div = 7 if a.lt_unit == "day" else 1
    errors = []
    boms = load_boms(
        files, lt_div,
        on_progress=lambda i, n, b: print(f"  [{i}/{n}] {os.path.basename(b.path)} → 機種 {b.model}, {len(b.lines)} 列"),
        on_error=lambda f, e: errors.append(f"{os.path.basename(f)}: {e}"))
    for e in errors:
        print(f"  ✗ 略過 {e}", file=sys.stderr)
    if not boms:
        sys.exit("沒有可用的 BOM")
    models, merged, diffs = merge(boms)

    if a.make_templates:
        p1, p2 = write_templates(a.make_templates, merged, a.period)
        print(f"已產生範本:\n  {p1}\n  {p2}")
        return

    periods, costs = load_cost(a.cost, a.period) if a.cost else ([], {})
    master = load_master(a.master) if a.master else {}
    lt_note = ("BOM 原始 LT 為天數, 已除以 7 換算為周。" if lt_div == 7
               else "BOM 原始 LT 即為周, 未換算。")
    out = a.output or f"BOM整併報表_{dt.date.today():%Y%m%d}.xlsx"
    missing = write_report(out, boms, models, merged, diffs, periods, costs, master, lt_note)
    print(f"\n機種: {', '.join(models)}")
    print(f"料號總數(去重): {len(merged)}, 各 BOM 不一致: {len(diffs)} 項, 資料缺漏: {len(missing)} 料號")
    print(f"已輸出: {out}")

    import cost_report  # noqa: E402  (延後載入, 避免循環匯入)
    out2 = a.cost_report or f"BOM同料號不同成本報告_{dt.date.today():%Y%m%d}.xlsx"
    variants, impacts = cost_report.write_cost_report(out2, boms, merged, periods, costs, master, lt_note)
    print(f"同料號多成本: {len(variants)} 個料號; 若統一最低價各機種每台合計可降 "
          f"{sum(r['saving'] for r in impacts):.4f} USD")
    print(f"已輸出: {out2}")


if __name__ == "__main__":
    main()
